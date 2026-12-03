// ==UserScript==
// @name         ERP - Copiar NF / Colar no Refaturamento
// @namespace    github.com/AngeloBonetti
// @version      1.1
// @description  Copia Quantidade (caixas), Peso e Preco dos itens da NF e cola na tela de Refaturamento
// @match        http://SEU-ERP/*
// @grant        none
// ==/UserScript==

(function () {
  'use strict';

  if (document.getElementById('rf-painel')) return;

  // ---------- Configuracao ----------
  const ESPERA_MS = 800;        // tempo entre um campo e outro (aumente se a tela for lenta)
  const COR_OK = '#d9f7e3';     // cor dos campos preenchidos
  const COR_ERRO = '#ffd6d6';   // cor dos campos que ficaram diferentes da NF
  // Se o "Ver campos" mostrar nomes diferentes, coloque aqui o inicio do id (sem o numero da linha).
  // Ex.: quant: 'vite-quant'  -> campos vite-quant1, vite-quant2...
  const CAMPOS = { quant: '', peso: '', preco: '' };

  const CHAVE_DADOS = 'rf-dados-nf';

  // ---------- Utilitarios ----------
  const dormir = (ms) => new Promise((r) => setTimeout(r, ms));
  const norm = (s) => (s || '').normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().replace(/\s+/g, '');
  const soNum = (s) => String(parseInt(String(s || '').replace(/\D/g, ''), 10) || '');
  const numBR = (s) => {
    const v = parseFloat(String(s || '').trim().replace(/\./g, '').replace(',', '.'));
    return isNaN(v) ? null : v;
  };
  const semMilhar = (s) => String(s || '').trim().replace(/\./g, '');   // "1.234,560" -> "1234,560"
  const esc = (s) => String(s).replace(/[&<>"]/g, (c) =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const ler = (k) => { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } };
  const gravar = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };
  const apagar = (k) => { try { localStorage.removeItem(k); } catch (e) {} };
  const txt = (el) => (el ? (el.innerText || el.textContent || '') : '').replace(/\s+/g, ' ').trim();

  // =====================================================================
  // TELA DA NOTA FISCAL: achar os itens
  // =====================================================================
  function acharCabecalhoItens() {
    const trs = [...document.querySelectorAll('tr')];
    for (let i = 0; i < trs.length; i++) {
      const t = [...trs[i].cells].map((c) => norm(txt(c)));
      if (t.includes('seq.') && t.includes('cod.prod.') && t.some((x) => x.startsWith('peso')) &&
          t.includes('quantidade')) return { trs, i, t };
    }
    return null;
  }

  function lerItensNF() {
    const cab = acharCabecalhoItens();
    if (!cab) return null;
    const { trs, i, t } = cab;
    const col = (nome) => t.findIndex((x) => x.startsWith(norm(nome)));
    const iSeq = col('Seq.'), iCod = col('Cod. Prod.'), iDesc = col('Descricao'),
      iQtd = col('Quantidade'), iPeso = col('Peso'), iPreco = col('Pr.Unit');

    const itens = [];
    for (let k = i + 1; k < trs.length; k++) {
      const c = trs[k].cells;
      if (!c.length || !/^\d+$/.test(txt(c[iSeq]))) {
        if (itens.length) break;     // acabou a lista de itens
        continue;
      }
      itens.push({
        seq: txt(c[iSeq]),
        cod: txt(c[iCod]),
        desc: iDesc >= 0 ? txt(c[iDesc]) : '',
        quant: txt(c[iQtd]),
        peso: txt(c[iPeso]),
        preco: txt(c[iPreco]),
      });
    }

    // Dados do cabecalho da NF (so para mostrar)
    const campo = (rotulo) => {
      const td = [...document.querySelectorAll('td, th')].find((x) => norm(txt(x)) === norm(rotulo));
      return td && td.nextElementSibling ? txt(td.nextElementSibling) : '';
    };
    return { itens, numero: campo('Número:'), cliente: campo('Cliente:'), quando: Date.now() };
  }

  function copiarNF() {
    const d = lerItensNF();
    if (!d || !d.itens.length) return msg('Nao achei os itens da nota nesta tela.', true);
    gravar(CHAVE_DADOS, d);

    // Copia tambem para a area de transferencia (para colar no Excel, se quiser)
    try {
      const linhas = ['Seq\tCod\tDescricao\tQuantidade\tPeso\tPreco']
        .concat(d.itens.map((x) => [x.seq, x.cod, x.desc, x.quant, x.peso, x.preco].join('\t')));
      const ta = document.createElement('textarea');
      ta.value = linhas.join('\n');
      ta.style.cssText = 'position:fixed;left:-9999px';
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      ta.remove();
    } catch (e) {}

    const bt = painel.querySelector('button');
    if (bt) {
      bt.textContent = 'Copiado \u2713 (' + d.itens.length + ' itens)';
      setTimeout(() => { bt.textContent = 'Copiar itens da NF'; }, 2500);
    }
  }

  // =====================================================================
  // TELA DE REFATURAMENTO: achar os campos de cada linha
  // =====================================================================
  function linhasRefat() {
    return [...document.querySelectorAll('input[id^="vite-codigo"]')]
      .map((inp) => ({ n: inp.id.slice('vite-codigo'.length), cod: soNum(inp.value), inp }))
      .filter((l) => /^\d+$/.test(l.n) && l.cod);
  }

  const editavel = (inp) => inp && !inp.disabled && !inp.readOnly &&
    !/disable/i.test(inp.className) && (inp.type === 'text' || inp.type === '' || inp.type === 'number');

  // Descobre os ids de Quant., Peso e Preco da linha N
  function camposDaLinha(n) {
    const res = { quant: null, peso: null, preco: null };

    // 1) Configuracao manual
    Object.keys(CAMPOS).forEach((k) => {
      if (CAMPOS[k]) { const el = document.getElementById(CAMPOS[k] + n); if (el) res[k] = el; }
    });

    // 2) Pelo nome do id: vite-XXXX + numero da linha
    const re = new RegExp('^vite-([a-z_-]+?)-?' + n + '$', 'i');
    const daLinha = [...document.querySelectorAll('input[id^="vite-"]')].filter((i) => re.test(i.id));
    daLinha.forEach((inp) => {
      const nome = inp.id.match(re)[1].toLowerCase();
      if (/codigo|desc|cfop|base|total|disp|del|um$|unid/.test(nome)) return;
      if (!res.quant && /quant|qtd/.test(nome)) res.quant = inp;
      else if (!res.peso && /pes|ps/.test(nome) && !/unit|uni|un$|bru/.test(nome)) res.peso = inp;
      else if (!res.preco && /prec|prc|pre$|preco/.test(nome)) res.preco = inp;
    });

    // 3) Plano B: campos editaveis da mesma linha da tabela, na ordem Quant., Peso, Preco
    if (!res.quant || !res.peso || !res.preco) {
      const cod = document.getElementById('vite-codigo' + n);
      const tr = cod && cod.closest('tr');
      if (tr) {
        const ed = [...tr.querySelectorAll('input')].filter(editavel)
          .filter((i) => !/cfop/i.test(i.id) && !/^\d-\d\d$/.test(i.value.trim()));
        if (ed.length >= 3) {
          res.quant = res.quant || ed[0];
          res.peso = res.peso || ed[1];
          res.preco = res.preco || ed[2];
        }
      }
    }
    return res;
  }

  // Monta a lista de passos: NF -> linha do refaturamento (pelo codigo do produto)
  function montarPassos(dados) {
    const linhas = linhasRefat();
    const usadas = new Set();
    const passos = [];
    const avisos = [];

    dados.itens.forEach((it, idx) => {
      const cod = soNum(it.cod);
      let l = linhas.find((x) => x.cod === cod && !usadas.has(x.n));
      if (!l && linhas.length === dados.itens.length && linhas[idx] && !usadas.has(linhas[idx].n)) {
        l = linhas[idx];
        avisos.push('Produto ' + cod + ' nao esta na tela; usei a linha ' + (idx + 1) +
          ' (produto ' + l.cod + ') pela sequencia.');
      }
      if (!l) { avisos.push('Produto ' + cod + ' (' + it.desc + ') nao esta na tela.'); return; }
      usadas.add(l.n);

      const c = camposDaLinha(l.n);
      [['quant', 'Quant.'], ['peso', 'Peso'], ['preco', 'Preco']].forEach(([k, rotulo]) => {
        if (!c[k]) { avisos.push('Linha ' + l.n + ': nao achei o campo ' + rotulo + '.'); return; }
        if (!c[k].id) { avisos.push('Linha ' + l.n + ': campo ' + rotulo + ' sem id.'); return; }
        passos.push({ id: c[k].id, valor: semMilhar(it[k]), rotulo, cod, linha: l.n });
      });
    });

    linhas.filter((l) => !usadas.has(l.n)).forEach((l) =>
      avisos.push('Produto ' + l.cod + ' da tela nao esta na NF copiada (ficou como estava).'));
    return { passos, avisos };
  }

  // ---------- Preenchimento (um campo por vez, aguentando a tela recarregar) ----------
  function preencher(el, valor) {
    try { el.focus(); } catch (e) {}
    el.value = valor;
    ['input', 'keyup', 'change'].forEach((ev) => el.dispatchEvent(new Event(ev, { bubbles: true })));
    try { el.blur(); } catch (e) {}
    el.style.backgroundColor = COR_OK;
  }

  // Roda somente quando clica no botao; nada fica guardado para "continuar depois"
  let rodando = false;
  let parar = false;

  async function executar(passos, avisos) {
    rodando = true;
    parar = false;
    atualizarBotaoColar();
    const erros = [];
    try {
      for (let i = 0; i < passos.length; i++) {
        if (parar) break;
        const p = passos[i];
        msg('Preenchendo ' + (i + 1) + ' de ' + passos.length + ': ' + p.rotulo +
          ' do produto ' + p.cod + '...');
        const el = document.getElementById(p.id);
        if (!el || el.disabled) { erros.push('Campo ' + p.id + ' nao encontrado.'); continue; }
        preencher(el, p.valor);
        await dormir(ESPERA_MS);
      }
    } finally {
      rodando = false;
      atualizarBotaoColar();
    }
    await dormir(ESPERA_MS);
    conferir(passos, avisos.concat(erros), parar);
  }

  // Compara a tela com a NF; pinta de vermelho o que estiver diferente
  function compararTela(passos) {
    const dif = [];
    passos.forEach((p) => {
      const el = document.getElementById(p.id);
      if (!el) return;
      const a = numBR(el.value), b = numBR(p.valor);
      if (a === null || b === null || Math.abs(a - b) > 0.0005) {
        el.style.backgroundColor = COR_ERRO;
        dif.push({ p, tela: el.value });
      } else {
        el.style.backgroundColor = COR_OK;
      }
    });
    return dif;
  }

  function conferir(passos, avisos, cancelado) {
    const dif = compararTela(passos);
    let h = cancelado ? '<b style="color:#b42318">Colagem interrompida.</b>'
      : '<b>Pronto: ' + passos.length + ' campo(s) preenchido(s).</b>';
    if (dif.length) {
      h += '<br><b style="color:#b42318">Ficaram diferentes da NF (em vermelho):</b>';
      dif.forEach((d) => { h += '<br>&bull; Produto ' + esc(d.p.cod) + ' ' + esc(d.p.rotulo) +
        ': tela ' + esc(d.tela) + ' / NF ' + esc(d.p.valor); });
    }
    avisos.forEach((a) => { h += '<br>&bull; ' + esc(a); });
    h += '<br>Agora corrija o que for preciso e clique em <b>Verificar</b>.';
    msgHTML(h, dif.length > 0);
  }

  // Botao Verificar: mostra o que voce alterou em relacao a NF copiada
  function verificar() {
    const dados = ler(CHAVE_DADOS);
    if (!dados || !dados.itens || !dados.itens.length)
      return msg('Nenhuma NF copiada para comparar.', true);
    const { passos, avisos } = montarPassos(dados);
    if (!passos.length) return msg('Nao achei os campos para comparar.', true);
    const dif = compararTela(passos);
    let h;
    if (!dif.length) {
      h = '<b style="color:#18734b">Tudo igual a NF ' + esc(dados.numero) + '.</b> Nenhum valor foi alterado.';
    } else {
      h = '<b style="color:#b42318">' + dif.length + ' campo(s) diferente(s) da NF ' +
        esc(dados.numero) + ' (em vermelho):</b>';
      dif.forEach((d) => { h += '<br>&bull; Produto ' + esc(d.p.cod) + ' ' + esc(d.p.rotulo) +
        ': tela <b>' + esc(d.tela) + '</b> / NF ' + esc(d.p.valor); });
      h += '<br>Confira se sao exatamente os valores que voce queria mudar.';
    }
    avisos.forEach((a) => { h += '<br>&bull; ' + esc(a); });
    msgHTML(h, false);
  }

  function colar() {
    if (rodando) { parar = true; return; }
    const dados = ler(CHAVE_DADOS);
    if (!dados || !dados.itens || !dados.itens.length)
      return msg('Nenhuma NF copiada. Abra a nota e clique em "Copiar itens da NF".', true);
    if (!linhasRefat().length) return msg('Nao achei os produtos na tela de refaturamento.', true);

    const { passos, avisos } = montarPassos(dados);
    if (!passos.length) {
      let h = '<b style="color:#b42318">Nada para preencher.</b>';
      avisos.forEach((a) => { h += '<br>&bull; ' + esc(a); });
      return msgHTML(h, true);
    }

    let resumo = 'Colar a NF ' + dados.numero + ' (' + dados.cliente + ')?\n\n';
    dados.itens.forEach((x) => {
      resumo += soNum(x.cod) + ' ' + x.desc + '  |  Cx ' + x.quant + '  |  Peso ' + x.peso +
        '  |  Preco ' + x.preco + '\n';
    });
    if (avisos.length) resumo += '\nAtencao:\n- ' + avisos.join('\n- ');
    if (!confirm(resumo)) return;
    executar(passos, avisos);
  }

  function atualizarBotaoColar() {
    const bt = painel.querySelector('#rf-colar');
    if (bt) bt.textContent = rodando ? 'Parar' : 'Colar itens da NF';
  }

  // =====================================================================
  // Interface
  // =====================================================================
  const estilo = document.createElement('style');
  estilo.textContent = `
    #rf-painel { position: fixed; left: 8px; bottom: 8px; z-index: 2147483646; display: none;
      font: 12px Arial, sans-serif; background: #fff; border: 1px solid #2b4184; border-radius: 4px;
      padding: 4px 6px; box-shadow: 0 1px 4px rgba(0,0,0,.25); gap: 6px; align-items: center; }
    #rf-painel button { cursor: pointer; font: 12px Arial, sans-serif; padding: 3px 8px; margin: 0;
      border: 1px solid #82b5dc; background: #eaf3fb; color: #2b4184; border-radius: 3px; }
    #rf-painel button:hover { background: #d4e7f7; }
    #rf-painel .rf-info { color: #555; }
    #rf-msg { position: fixed; left: 8px; bottom: 44px; z-index: 2147483646; display: none;
      max-width: 560px; max-height: 60vh; overflow: auto; font: 12px Arial, sans-serif; line-height: 1.5;
      background: #fff; border: 2px solid #18734b; border-radius: 6px; padding: 8px 10px;
      box-shadow: 0 2px 8px rgba(0,0,0,.3); cursor: pointer; }
  `;
  document.head.appendChild(estilo);

  const painel = document.createElement('div');
  painel.id = 'rf-painel';
  const caixa = document.createElement('div');
  caixa.id = 'rf-msg';
  caixa.title = 'Clique para fechar';
  caixa.onclick = () => { caixa.style.display = 'none'; };
  document.body.appendChild(painel);
  document.body.appendChild(caixa);

  let timer = null;
  function msgHTML(h, erro) {
    caixa.innerHTML = h;
    caixa.style.borderColor = erro ? '#b42318' : '#18734b';
    caixa.style.color = '#222';
    caixa.style.display = 'block';
    clearTimeout(timer);
  }
  function msg(t, erro) {
    msgHTML(esc(t), erro);
    timer = setTimeout(() => { caixa.style.display = 'none'; }, erro ? 15000 : 10000);
  }

  let modoAtual = '';
  function montarPainel(modo) {
    if (modo === modoAtual) return;
    modoAtual = modo;
    painel.innerHTML = '';
    if (!modo) { painel.style.display = 'none'; caixa.style.display = 'none'; return; }

    const b = (id, texto, titulo, fn) => {
      const x = document.createElement('button');
      x.type = 'button'; x.id = id; x.textContent = texto; x.title = titulo; x.onclick = fn;
      painel.appendChild(x);
    };
    if (modo === 'nf') {
      b('rf-copiar', 'Copiar itens da NF', 'Guarda Quantidade, Peso e Preco de cada item para o refaturamento', copiarNF);
    } else {
      b('rf-colar', 'Colar itens da NF', 'Preenche Quant., Peso e Preco com os dados da NF copiada', colar);
      b('rf-verificar', 'Verificar', 'Pinta de vermelho os campos diferentes da NF copiada', verificar);
      const info = document.createElement('span');
      info.className = 'rf-info';
      painel.appendChild(info);
    }
    painel.style.display = 'flex';
  }

  const visivel = (el) => !!(el && el.offsetParent !== null);

  // Tela de refaturamento: tem o titulo "Refaturamento" e as linhas de produto visiveis
  function ehRefaturamento() {
    const cod = document.querySelector('input[id^="vite-codigo"]');
    if (!visivel(cod)) return false;
    return [...document.querySelectorAll('td, th, div, span, b')]
      .some((e) => e.childElementCount === 0 && norm(txt(e)) === 'refaturamento');
  }

  // Tela da nota aberta: tem a lista "Itens da Nota Fiscal" visivel
  function ehNotaAberta() {
    const cab = acharCabecalhoItens();
    return !!(cab && visivel(cab.trs[cab.i]));
  }

  function atualizar() {
    let modo = '';
    if (ehRefaturamento()) modo = 'refat';
    else if (ehNotaAberta()) modo = 'nf';
    montarPainel(modo);

    if (modo === 'refat') {
      const d = ler(CHAVE_DADOS);
      const info = painel.querySelector('.rf-info');
      if (info) info.textContent = d && d.itens ? 'NF na memoria: ' + d.numero + ' (' + d.itens.length + ' itens)' : 'Nenhuma NF copiada';
    }
  }

  atualizar();
  setInterval(atualizar, 1000);
})();
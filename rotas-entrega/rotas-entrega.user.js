// ==UserScript==
// @name         ERP - Rotas e Sequencia de Entrega
// @namespace    github.com/AngeloBonetti
// @version      3.0
// @description  Preenche Nova Rota e Nova Seq a partir de uma lista de pedidos ou de nomes de clientes (com tolerancia a erros de digitacao) e exporta para Excel
// @match        http://SEU-ERP/*
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// @grant        none
// ==/UserScript==

(function () {
  'use strict';

  if (document.getElementById('am-barra')) return;

  const ROTA_PADRAO = '100';          // rota sugerida ao abrir a tela
  const LAYOUT_ANTIGO = true;          // true = layout da planilha de entregas usada no setor
  const MARGEM_DIREITA = 380;          // maior = barra mais curta (libera Inverter / Retornar / Salvar)
  const BASE_INFERIOR = 12;            // maior = barra mais para cima
  const COR_PREENCHIDO = '#d9f7e3';    // cor dos campos preenchidos pelo script
  const COR_DUVIDA = '#ff9f43';        // cor dos nomes da lista que o script nao tem certeza
  const NOTA_MINIMA = 0.55;            // abaixo disso o nome e dado como "nao encontrado"
  const NOTA_SEGURA = 0.80;            // abaixo disso o nome e pintado de laranja para conferir

  // ---------- Utilitarios ----------
  const guardar = (k, v) => { try { localStorage.setItem('am-' + k, v); } catch (e) {} };
  const ler = (k, d) => {
    try { const v = localStorage.getItem('am-' + k); return v === null ? d : v; }
    catch (e) { return d; }
  };
  const esc = (s) => String(s).replace(/[&<>"]/g, (c) =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  const getTabela = () => document.querySelector('table#vtabela');
  const getCamposRota = () =>
    getTabela() ? [...getTabela().querySelectorAll('input[id^="vped-ordcarr-"]')] : [];

  const selecionada = (tr) => {
    const chk = tr && tr.querySelector('input[type="checkbox"]');
    return !chk || chk.checked;
  };

  function setar(inp, valor) {
    inp.value = valor;
    ['input', 'change', 'blur'].forEach((ev) =>
      inp.dispatchEvent(new Event(ev, { bubbles: true }))
    );
    inp.style.backgroundColor = COR_PREENCHIDO;
  }

  // ---------- 1) Aplicar Nova Rota em todos ----------
  function aplicarTodos(rota) {
    let n = 0;
    getCamposRota().forEach((inp) => {
      if (!selecionada(inp.closest('tr'))) return;
      setar(inp, rota);
      n++;
    });
    return n;
  }

  // ---------- 2) Aplicar Nova Rota somente onde Nova Seq esta preenchida ----------
  function aplicarPorSeq(rota) {
    let preenchidos = 0;
    let ignorados = 0;
    getCamposRota().forEach((inp) => {
      const tr = inp.closest('tr');
      if (!selecionada(tr)) return;
      const seq = tr.querySelector('input[id^="vped-seqcarr-"]');
      if (!seq || seq.value.trim() === '') { ignorados++; return; }
      setar(inp, rota);
      preenchidos++;
    });
    return { preenchidos, ignorados };
  }

  // ---------- 3a) Nova Seq pela lista de pedidos (numero do pedido) ----------
  function linhasTela() {
    const tab = getTabela();
    if (!tab) return [];
    const out = [];
    tab.querySelectorAll('tr.cor1, tr.cor2').forEach((tr) => {
      const seq = tr.querySelector('input[id^="vped-seqcarr-"]');
      if (!seq) return;
      const pedido = [...tr.querySelectorAll('a')]
        .map((a) => a.textContent.trim())
        .find((t) => /^\d{6,}$/.test(t));
      if (!pedido) return;
      out.push({ pedido, seq });
    });
    return out;
  }

  function lerLista(texto) {
    const pedidos = [];
    const vistos = new Set();
    const avisos = [];
    texto.split(/\r?\n/).forEach((linha, i) => {
      if (!linha.trim()) return;
      const pedido = linha.trim().split(/\s+/)[0];
      if (!/^\d{6,}$/.test(pedido)) { avisos.push('linha ' + (i + 1) + ' ignorada'); return; }
      if (vistos.has(pedido)) { avisos.push('pedido ' + pedido + ' repetido'); return; }
      vistos.add(pedido);
      pedidos.push(pedido);
    });
    return { pedidos, avisos };
  }

  function preencherPedidos(texto, passo, inverter) {
    const { pedidos, avisos } = lerLista(texto);
    if (!pedidos.length) return mostrar('Cole a lista de pedidos primeiro.', true);

    const tela = linhasTela();
    if (!tela.length) return mostrar('Nao achei os pedidos na tela.', true);

    const porPedido = new Map();
    tela.forEach((l) => { if (!porPedido.has(l.pedido)) porPedido.set(l.pedido, l.seq); });

    const n = pedidos.length;
    let preenchidos = 0;
    const faltando = [];

    pedidos.forEach((pedido, i) => {
      const campo = porPedido.get(pedido);
      if (!campo) { faltando.push(pedido); return; }
      // De baixo para cima: ultimo da lista = 10, primeiro = maior
      setar(campo, String((inverter ? n - i : i + 1) * passo));
      preenchidos++;
    });

    const naLista = new Set(pedidos);
    const sobrando = tela.filter((l) => !naLista.has(l.pedido)).length;

    let r = preenchidos + ' pedido(s) preenchido(s).';
    if (faltando.length)
      r += ' Nao estao na tela (' + faltando.length + '): ' + faltando.join(', ') + '.';
    if (sobrando)
      r += ' ' + sobrando + ' pedido(s) da tela nao estao na lista (ficaram sem Nova Seq).';
    if (avisos.length) r += ' Avisos: ' + avisos.join('; ') + '.';
    r += ' Confira antes de salvar.';
    mostrar(r, faltando.length > 0 || sobrando > 0 || avisos.length > 0);
  }

  // ---------- 3b) Nova Seq pela lista de nomes (nome do cliente) ----------
  // ==MATCH-START==
  const STOP = new Set([
    'de', 'da', 'do', 'dos', 'das', 'e', 'em', 'a', 'o', 's', 'sa', 'ltda', 'me', 'epp',
    'eireli', 'cia', 'loja', 'lj', 'mercado', 'mercados', 'supermercado', 'supermercados',
  ]);

  // "Hoffmann" -> "hofman": tira letras repetidas para ignorar digitacao duplicada
  const colapsar = (s) => s.replace(/(.)\1+/g, '$1');

  function lev(a, b) {
    const m = a.length, n = b.length;
    if (!m) return n;
    if (!n) return m;
    let prev = Array.from({ length: n + 1 }, (_, j) => j);
    for (let i = 1; i <= m; i++) {
      const cur = [i];
      for (let j = 1; j <= n; j++) {
        cur[j] = Math.min(
          prev[j] + 1,
          cur[j - 1] + 1,
          prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)
        );
      }
      prev = cur;
    }
    return prev[n];
  }

  // Separa em palavras (sem acento/pontuacao) e em numeros (loja 05, "ll" = 2, etc.)
  // Letras soltas viram uma palavra so: "a b c", "a.b.c" e "abc" ficam todos "abc"
  function tokens(txt, usarStop) {
    if (usarStop === undefined) usarStop = true;
    const base = (txt || '')
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
      .replace(/([a-z])(\d)/g, '$1 $2').replace(/(\d)([a-z])/g, '$1 $2')
      .replace(/[^a-z0-9]+/g, ' ').trim();

    const pecas = [];
    let g = [];
    const fechar = () => { if (g.length) { pecas.push(g.join('')); g = []; } };
    (base ? base.split(' ') : []).forEach((t) => {
      if (/^[a-z]$/.test(t)) g.push(t);
      else { fechar(); pecas.push(t); }
    });
    fechar();

    const pal = [];      // palavras sem as "bobagens" (de, ltda, loja...)
    const todos = [];    // todas as palavras, na ordem
    const nums = [];
    pecas.forEach((t) => {
      if (/^\d+$/.test(t)) { if (t.length <= 4) nums.push(parseInt(t, 10)); return; }
      if (/^[il]{1,3}$/.test(t)) { nums.push(t.length); return; }   // I, II, III (ou "ll")
      todos.push(t);
      if (usarStop && STOP.has(t)) return;
      pal.push(t);
    });
    return { pal, nums, todos };
  }

  function prepararLinha(textos) {
    const t = tokens(textos.join(' '));
    t.ordPal = t.pal.slice();
    t.pal = [...new Set(t.pal)];
    t.compacto = colapsar(t.pal.join(''));
    t.bigramas = new Set();
    for (let i = 0; i < t.compacto.length - 1; i++) t.bigramas.add(t.compacto.substr(i, 2));
    return t;
  }

  function simToken(q, r) {
    if (q === r) return 1;
    const qc = colapsar(q), rc = colapsar(r);
    if (qc === rc) return 0.95;
    const menor = Math.min(qc.length, rc.length);
    if (menor >= 3 && (rc.startsWith(qc) || qc.startsWith(rc))) return 0.9;
    const maior = Math.max(qc.length, rc.length);
    if (maior >= 4) {
      const s = 1 - lev(qc, rc) / maior;
      if (s >= 0.7) return s * 0.95;
    }
    return 0;
  }

  // Compara o texto digitado (tudo junto, sem espacos) com sequencias de palavras vizinhas
  // da tela: "abccomercio" casa com "A B C COMERCIO", "casadecarnes" com "CASA DE CARNES"
  function runMatch(Q, seq) {
    let melhor = { s: 0, n: 0 };
    if (Q.length < 3) return melhor;
    for (let i = 0; i < seq.length; i++) {
      let acc = '';
      for (let j = i; j < seq.length && j < i + 8; j++) {
        acc += seq[j];
        const c = colapsar(acc);
        if (c.length > Q.length + 2) break;
        let s = 0;
        if (c === Q) s = 0.97;
        else if (Q.length >= 6 && Math.abs(c.length - Q.length) <= 2) {
          const sim = 1 - lev(c, Q) / Math.max(c.length, Q.length);
          if (sim >= 0.85) s = sim * 0.95;
        }
        if (s > melhor.s) melhor = { s, n: j - i + 1 };
      }
    }
    return melhor;
  }

  // Nota de 0 a 1: quanto do que foi digitado aparece na linha da tela
  function pontuar(q, L) {
    if (!q.pal.length && !q.nums.length) return 0;
    let soma = 0;
    let peso = 0;
    let erroNumero = false;
    const cobertos = new Set();

    q.pal.forEach((t) => {
      const w = t.length <= 2 ? 0.5 : Math.min(t.length, 8);
      let melhor = 0;
      let mi = -1;
      L.pal.forEach((r, i) => {
        const s = simToken(t, r);
        if (s > melhor) { melhor = s; mi = i; }
      });
      if (melhor < 0.6 && t.length >= 5) {
        // nomes grudados ("joselang") ou com letras trocadas dentro de outra palavra
        const qc = colapsar(t);
        if (L.compacto.includes(qc)) {
          melhor = 0.9;
        } else if (qc.length >= 4) {
          let achou = 0;
          for (let i = 0; i < qc.length - 1; i++) if (L.bigramas.has(qc.substr(i, 2))) achou++;
          const cont = achou / (qc.length - 1);
          if (cont >= 0.85) melhor = 0.7 * cont;
        }
      }
      if (melhor >= 0.6 && mi >= 0) cobertos.add(mi);
      soma += w * melhor;
      peso += w;
    });

    // Plano B para espacos/pontos diferentes: compara tudo junto, sem separadores
    if (q.pal.length && peso > 0) {
      const a = runMatch(colapsar(q.pal.join('')), L.ordPal);
      const b = runMatch(colapsar(q.todos.join('')), L.todos);
      const rm = a.s >= b.s ? a : b;
      if (rm.s * peso > soma) {
        soma = rm.s * peso;
        while (cobertos.size < rm.n) cobertos.add('run' + cobertos.size);
      }
    }

    q.nums.forEach((n) => {
      peso += 2.5;
      if (L.nums.includes(n)) soma += 2.5;
      else if (!L.nums.length) soma += 2.5 * 0.2;
      else erroNumero = true;
    });

    let nota = soma / peso;
    if (erroNumero) nota *= 0.6;
    const bonus = L.pal.length ? 0.04 * (cobertos.size / L.pal.length) : 0;
    return Math.min(1, nota * 0.96 + bonus);
  }

  // Cada nome da lista recebe no maximo uma linha da tela (e vice-versa).
  // As melhores notas escolhem primeiro, para um nome nao "roubar" a linha do outro.
  function casar(itens, tela) {
    const cand = [];
    const porItem = itens.map(() => []);
    itens.forEach((it, i) => {
      tela.forEach((r, j) => {
        const s = pontuar(it.q, r.prep);
        if (s >= NOTA_MINIMA) { const c = { i, j, s }; cand.push(c); porItem[i].push(c); }
      });
    });
    cand.sort((a, b) => b.s - a.s || a.i - b.i || a.j - b.j);

    const res = itens.map(() => null);
    const donoLinha = new Map();
    cand.forEach((c) => {
      if (res[c.i] || donoLinha.has(c.j)) return;
      res[c.i] = { j: c.j, s: c.s, duvida: false };
      donoLinha.set(c.j, c.i);
    });

    res.forEach((r, i) => {
      if (!r) return;
      let segundo = 0;
      porItem[i].forEach((o) => {
        if (o.j === r.j) return;
        if (tela[o.j].chave === tela[r.j].chave) return;          // mesmo cliente
        if (donoLinha.has(o.j) && donoLinha.get(o.j) !== i) return; // ja explicada por outro nome
        if (o.s > segundo) segundo = o.s;
      });
      r.duvida = r.s < NOTA_SEGURA || r.s - segundo < 0.08;
    });
    return res;
  }

  // Uma linha por cliente, de cima para baixo; linhas em branco sao ignoradas
  function lerLinhasNomes(texto) {
    return texto.split(/\r?\n/).map((l) => l.replace(/\s+/g, ' ').trim()).filter(Boolean);
  }
  // ==MATCH-END==

  const norm = (s) =>
    (s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, '');

  // Captura texto visivel e textos de tooltips ocultos (Obs)
  function textoCelula(td, nome) {
    const inp = td.querySelector('input[type="text"]');
    if (inp) return inp.value.trim();

    if (nome === 'Obs') {
      const partes = [];
      td.querySelectorAll('span.SpanTooltip, .tooltip span, [role="tooltip"]').forEach((el) => {
        const t = (el.innerText || el.textContent || '').trim();
        if (t && !partes.includes(t)) partes.push(t);
      });
      td.querySelectorAll('[title]').forEach((el) => {
        const t = (el.getAttribute('title') || '').trim();
        if (t && !partes.includes(t)) partes.push(t);
      });
      td.querySelectorAll('a.tooltip, a[title]').forEach((el) => {
        const t = (el.getAttribute('title') || el.textContent || '').trim();
        if (t && !partes.includes(t)) partes.push(t);
      });
      if (partes.length) return partes.join(' ').replace(/\s+/g, ' ');
    }
    return (td.innerText || td.textContent || '').trim().replace(/\s+/g, ' ');
  }

  // Linhas da tela com o texto usado na comparacao: Razao Social + Obs + Bairro
  function linhasTelaNomes() {
    const tab = getTabela();
    if (!tab) return [];
    const cab = tab.querySelector('tr.header');
    const tit = cab ? [...cab.cells].map((c) => norm(c.innerText || c.textContent)) : [];
    const col = (n) => tit.indexOf(norm(n));
    const iRz = col('Razão Social'), iObs = col('Obs'), iBai = col('Bairro');

    const out = [];
    tab.querySelectorAll('tr.cor1, tr.cor2').forEach((tr) => {
      const seq = tr.querySelector('input[id^="vped-seqcarr-"]');
      if (!seq) return;
      const link = [...tr.querySelectorAll('a')].find((a) => /^\d{6,}$/.test(a.textContent.trim()));
      const celula = (i, nome) => (i >= 0 && tr.cells[i] ? textoCelula(tr.cells[i], nome) : '');

      let razao = celula(iRz, 'Razão Social');
      const obs = celula(iObs, 'Obs');
      const bairro = celula(iBai, 'Bairro');
      if (!razao) razao = (tr.innerText || '').replace(/\s+/g, ' ').trim();

      out.push({
        tr,
        seq,
        razao,
        pedidoTd: link ? link.closest('td') : null,
        chave: (function () { const t = tokens(razao); return t.pal.join(' ') + '|' + t.nums.join(','); })(),
        prep: prepararLinha([razao, obs, bairro]),
      });
    });
    return out;
  }

  // ---------- Pintura das linhas da lista de nomes ----------
  function limparPintura(tr) {
    tr.querySelectorAll('td').forEach((td) => { td.style.backgroundColor = ''; });
    const seq = tr.querySelector('input[id^="vped-seqcarr-"]');
    if (seq) { seq.style.border = ''; seq.title = ''; }
  }

  function pintar(linha, duvida, titulo) {
    limparPintura(linha.tr);
    linha.seq.title = titulo;
    if (duvida) {
      linha.tr.querySelectorAll('td').forEach((td) => { td.style.backgroundColor = '#ffe3b3'; });
      linha.seq.style.backgroundColor = COR_DUVIDA;
      linha.seq.style.border = '2px solid #d9480f';
    }
  }

  function preencherNomes(texto, passo, inverter) {
    const nomes = lerLinhasNomes(texto);
    const total = nomes.length;
    if (!total) return mostrar('Cole a lista de nomes primeiro.', true);

    const tela = linhasTelaNomes();
    if (!tela.length) return mostrar('Nao achei os pedidos na tela.', true);

    const itens = nomes.map((txt, pos) => {
      let q = tokens(txt);
      if (!q.pal.length && !q.nums.length) q = tokens(txt, false);
      return { pos, txt, q };
    });

    const res = casar(itens, tela);
    const duvidas = [];
    const sem = [];
    let preenchidos = 0;

    const donos = new Set();
    const primeiroPorCliente = new Map();   // cliente -> {valor, duvida, txt}
    const valorDe = (it) => String((inverter ? total - it.pos : it.pos + 1) * passo);
    let extras = 0;

    itens.forEach((it, i) => {
      const r = res[i];
      if (!r) return;
      donos.add(r.j);
      const ch = tela[r.j].chave;
      if (!primeiroPorCliente.has(ch))
        primeiroPorCliente.set(ch, { valor: valorDe(it), duvida: r.duvida, txt: it.txt, s: r.s });
    });

    // Outros pedidos do MESMO cliente (que nao tem linha propria na lista) repetem a sequencia
    tela.forEach((linha, idx) => {
      if (donos.has(idx)) return;
      const g = primeiroPorCliente.get(linha.chave);
      if (!g) return;
      setar(linha.seq, g.valor);
      pintar(linha, g.duvida, 'Mesmo cliente de "' + g.txt + '" (mesma sequencia): ' + linha.razao);
      extras++;
    });

    itens.forEach((it, i) => {
      const r = res[i];
      if (!r) { sem.push(it); return; }
      const linha = tela[r.j];
      // De baixo para cima: ultimo da lista = 10, primeiro = maior
      setar(linha.seq, valorDe(it));
      const pct = Math.round(r.s * 100);
      pintar(linha, r.duvida, 'Lista: "' + it.txt + '" -> ' + linha.razao + ' (' + pct + '%)');
      preenchidos++;
      if (r.duvida) duvidas.push({ txt: it.txt, razao: linha.razao, pct });
    });

    const sobrando = tela.length - preenchidos - extras;
    let h = '<b>' + preenchidos + ' de ' + total + ' nome(s) da lista preenchido(s).</b>';
    if (extras) h += '<br>' + extras + ' pedido(s) a mais do mesmo cliente receberam a mesma sequencia.';
    if (duvidas.length) {
      h += '<br><b style="color:#d9480f">Conferir (pintado de laranja): ' + duvidas.length + '</b>';
      duvidas.forEach((d) => {
        h += '<br>&bull; ' + esc(d.txt) + ' &rarr; ' + esc(d.razao) + ' (' + d.pct + '%)';
      });
    }
    if (sem.length) {
      h += '<br><b style="color:#b42318">Nao encontrados: ' + sem.length + '</b>';
      sem.forEach((x) => { h += '<br>&bull; ' + esc(x.txt); });
    }
    if (sobrando > 0) h += '<br>' + sobrando + ' pedido(s) da tela ficaram sem Nova Seq.';
    h += '<br>Confira antes de salvar.';
    mostrarHTML(h, duvidas.length > 0 || sem.length > 0);
  }

  // ---------- 3) Botao do popup: decide pedidos x nomes ----------
  function preencherSeq() {
    const texto = popup.querySelector('#am-lista-texto').value;
    const passo = parseInt(popup.querySelector('#am-passo').value, 10) || 10;
    const inverter = popup.querySelector('#am-inverter').checked;
    let modo = popup.querySelector('#am-modo').value;

    if (modo === 'auto') {
      const linhas = texto.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
      const comPedido = linhas.filter((l) => /^\d{6,}(\s|$)/.test(l)).length;
      modo = linhas.length && comPedido >= linhas.length / 2 ? 'pedido' : 'nome';
    }
    if (modo === 'pedido') preencherPedidos(texto, passo, inverter);
    else preencherNomes(texto, passo, inverter);
  }

  // ---------- 4) Excel ----------
  function converter(txt) {
    txt = (txt || '').trim();
    if (/^\d{1,3}(\.\d{3})*,\d+$/.test(txt) || /^\d+,\d+$/.test(txt)) {
      return parseFloat(txt.replace(/\./g, '').replace(',', '.'));
    }
    // Mantem CNPJ, codigos e pedidos como texto (preserva zeros a esquerda)
    return txt;
  }

  function gerarExcel() {
    const tab = getTabela();
    if (!tab) throw new Error('Tabela de pedidos nao encontrada.');
    const cab = tab.querySelector('tr.header');
    if (!cab) throw new Error('Cabecalho da tabela nao encontrado.');

    const titulos = [...cab.cells].map((c) => norm(c.innerText || c.textContent));
    const col = (nome) => titulos.indexOf(norm(nome));

    const nomes = [
      'Pedido', 'Tipo Op.', 'Rota Atual', 'Seq.Rota Atual', 'Obs',
      'Vendedor', 'Cliente', 'Razão Social', 'Cidade', 'Bairro',
      'Volume', 'Peso', 'Peso Bruto',
    ];
    const idx = {};
    const faltando = [];
    nomes.forEach((nome) => {
      idx[nome] = col(nome);
      if (idx[nome] < 0) faltando.push(nome);
    });

    const valor = (tr, nome) => {
      const i = idx[nome];
      if (i < 0 || !tr.cells[i]) return '';
      return converter(textoCelula(tr.cells[i], nome));
    };

    const linhas = [...tab.querySelectorAll('tr.cor1, tr.cor2')].map((tr) => {
      const v = (nome) => valor(tr, nome);
      if (LAYOUT_ANTIGO) {
        return [
          '', v('Pedido'), v('Tipo Op.'), v('Rota Atual'), v('Seq.Rota Atual'), 'X', '',
          v('Obs'), v('Vendedor'), v('Cliente'), v('Razão Social'), v('Cidade'), v('Bairro'),
          v('Volume'), v('Peso'), v('Peso Bruto'),
        ];
      }
      return nomes.map((nome) => v(nome));
    });

    const ws = XLSX.utils.aoa_to_sheet(linhas);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Planilha1');

    const d = new Date();
    const data =
      d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' +
      String(d.getDate()).padStart(2, '0');
    XLSX.writeFile(wb, 'ENTREGAS_' + data + '.xlsx');

    return { n: linhas.length, faltando };
  }

  // ---------- 5) Limpar campos (so na tela, nao salva nada) ----------
  function limparCampos() {
    const tab = getTabela();
    if (!tab) return 0;
    let n = 0;
    tab.querySelectorAll('input[id^="vped-ordcarr-"], input[id^="vped-seqcarr-"]').forEach((inp) => {
      if (inp.value !== '') n++;
      inp.value = '';
      inp.style.backgroundColor = '';
      ['input', 'change', 'blur'].forEach((ev) =>
        inp.dispatchEvent(new Event(ev, { bubbles: true }))
      );
    });
    tab.querySelectorAll('tr.cor1, tr.cor2').forEach(limparPintura);
    return n;
  }

  // ---------- Interface ----------
  const estilo = document.createElement('style');
  estilo.textContent = `
    #am-barra, #am-popup, #am-mini, #am-msgbox { font: 12px Arial, sans-serif; box-sizing: border-box; }
    #am-barra {
      position: fixed; left: 8px; bottom: ${BASE_INFERIOR}px; right: ${MARGEM_DIREITA}px;
      z-index: 2147483647; display: none; align-items: center; flex-wrap: wrap;
      gap: 4px 10px; background: #fff; border: 1px solid #2b4184; border-radius: 4px;
      padding: 4px 8px; box-shadow: 0 1px 4px rgba(0,0,0,.25);
    }
    #am-barra .am-grupo {
      display: flex; align-items: center; gap: 5px; white-space: nowrap;
      padding-left: 10px; border-left: 2px solid #c5d6ea;
    }
    #am-barra .am-grupo:first-of-type { border-left: 0; padding-left: 0; }
    #am-barra .am-nome { font-weight: bold; color: #2b4184; }
    #am-barra button, #am-popup button, #am-mini {
      cursor: pointer; font: 12px Arial, sans-serif; padding: 3px 8px; margin: 0;
      border: 1px solid #82b5dc; background: #eaf3fb; color: #2b4184; border-radius: 3px;
      white-space: nowrap;
    }
    #am-barra button:hover, #am-popup button:hover, #am-mini:hover { background: #d4e7f7; }
    #am-barra input[type="text"] { width: 44px; height: 20px; margin: 0; padding: 0 3px; }
    #am-popup {
      position: fixed; left: 8px; bottom: 50px; width: 440px; max-width: calc(100vw - 20px);
      z-index: 2147483647; display: none; background: #fff; border: 2px solid #18734b;
      border-radius: 6px; padding: 10px; box-shadow: 0 2px 8px rgba(0,0,0,.3);
    }
    #am-popup textarea { width: 100%; height: 130px; margin: 6px 0 0; font: 12px monospace; box-sizing: border-box; }
    #am-popup input[type="text"] { width: 36px; margin: 0; }
    #am-popup select { font: 12px Arial, sans-serif; margin: 0; }
    #am-msg2 { max-height: 200px; overflow: auto; }
    #am-msgbox {
      position: fixed; left: 8px; bottom: 50px; max-width: 520px; z-index: 2147483647;
      display: none; background: #fff; border: 2px solid #18734b; border-radius: 6px;
      padding: 8px 10px; line-height: 1.5; box-shadow: 0 2px 8px rgba(0,0,0,.3); cursor: pointer;
    }
    #am-mini { position: fixed; left: 8px; bottom: ${BASE_INFERIOR}px; z-index: 2147483647; display: none; }
  `;
  document.head.appendChild(estilo);

  const barra = document.createElement('div');
  barra.id = 'am-barra';
  barra.innerHTML =
    '<b>Rotas</b>' +
    '<div class="am-grupo"><span class="am-nome">1. NOVA ROTA:</span>' +
    '<span>Rota destino</span><input type="text" id="am-rota" maxlength="5" value="' + ler('rota', ROTA_PADRAO) + '">' +
    '<button id="am-todos" title="Preenche Nova Rota em todos os pedidos marcados">Aplicar em todos</button>' +
    '<button id="am-porseq" title="Preenche Nova Rota somente nas linhas que tem Nova Seq">So onde tem Nova Seq</button></div>' +
    '<div class="am-grupo"><span class="am-nome">2. NOVA SEQ:</span>' +
    '<button id="am-lista" title="Colar a lista de pedidos ou de nomes de clientes e preencher Nova Seq">Colar lista (pedidos / nomes) &#9650;</button></div>' +
    '<div class="am-grupo"><span class="am-nome">3. EXCEL:</span>' +
    '<button id="am-excel" title="Baixa o Excel com os pedidos da tela">Gerar Excel</button></div>' +
    '<div class="am-grupo"><span class="am-nome">4. DESFAZER:</span>' +
    '<button id="am-limpar" title="Limpa Nova Rota e Nova Seq na tela (nao salva)">Limpar campos</button></div>' +
    '<button id="am-min" title="Minimizar a barra" style="margin-left:auto">Minimizar &ndash;</button>';

  const popup = document.createElement('div');
  popup.id = 'am-popup';
  popup.innerHTML =
    '<div style="display:flex;justify-content:space-between;align-items:center">' +
    '<b>2. NOVA SEQ - colar lista</b><button id="am-fechar" title="Fechar">X</button></div>' +
    '<div style="margin-top:6px">Lista de: ' +
    '<select id="am-modo">' +
    '<option value="auto">Automatico</option>' +
    '<option value="pedido">Pedidos (numero do pedido)</option>' +
    '<option value="nome">Nomes (nome do cliente)</option>' +
    '</select></div>' +
    '<textarea id="am-lista-texto" spellcheck="false" placeholder="Cole aqui a lista de pedidos (um numero por linha) ou de nomes de clientes (um por linha)..."></textarea>' +
    '<div style="margin-top:6px">' +
    '<label><input type="checkbox" id="am-inverter" checked> De baixo para cima</label> ' +
    '&nbsp; Passo: <input type="text" id="am-passo" value="10"></div>' +
    '<div style="margin-top:8px"><button id="am-seq">Preencher Nova Seq</button> ' +
    '<button id="am-limpar-lista">Limpar lista</button></div>' +
    '<div id="am-msg2" style="margin-top:8px;line-height:1.5;overflow-wrap:anywhere"></div>';

  const msgbox = document.createElement('div');
  msgbox.id = 'am-msgbox';
  msgbox.title = 'Clique para fechar';

  const mini = document.createElement('button');
  mini.id = 'am-mini';
  mini.type = 'button';
  mini.textContent = 'Rotas \u25B8';

  document.body.appendChild(barra);
  document.body.appendChild(popup);
  document.body.appendChild(msgbox);
  document.body.appendChild(mini);

  const msg2 = popup.querySelector('#am-msg2');
  let timerMsg = null;

  // Posiciona popup e mensagem logo acima da barra, mesmo se ela quebrar em 2 linhas
  function posicionar() {
    const h = barra.style.display === 'none' ? 30 : barra.offsetHeight;
    const y = (h + BASE_INFERIOR + 6) + 'px';
    popup.style.bottom = y;
    msgbox.style.bottom = y;
  }

  function mostrar(texto, erro) {
    const cor = erro ? '#b42318' : '#18734b';
    if (popup.style.display === 'block') {
      msg2.textContent = texto;
      msg2.style.color = cor;
      return;
    }
    posicionar();
    msgbox.textContent = texto;
    msgbox.style.color = cor;
    msgbox.style.borderColor = cor;
    msgbox.style.display = 'block';
    clearTimeout(timerMsg);
    timerMsg = setTimeout(() => { msgbox.style.display = 'none'; }, erro ? 20000 : 12000);
  }
  msgbox.onclick = () => { msgbox.style.display = 'none'; };

  // Resultado detalhado (lista de nomes) sempre aparece dentro do popup
  function mostrarHTML(html, aviso) {
    msg2.innerHTML = html;
    msg2.style.color = aviso ? '#333' : '#18734b';
  }

  const campoRota = () => {
    const r = barra.querySelector('#am-rota').value.trim();
    if (!/^\d+$/.test(r)) { mostrar('Rota invalida.', true); return null; }
    guardar('rota', r);
    return r;
  };

  // ---------- Eventos ----------
  barra.querySelector('#am-todos').onclick = () => {
    const rota = campoRota();
    if (!rota) return;
    mostrar(aplicarTodos(rota) + ' pedidos preenchidos com a rota ' + rota + '. Confira antes de salvar.');
  };

  barra.querySelector('#am-porseq').onclick = () => {
    const rota = campoRota();
    if (!rota) return;
    const r = aplicarPorSeq(rota);
    if (!r.preenchidos && !r.ignorados) return mostrar('Nenhum campo encontrado.', true);
    mostrar(
      r.preenchidos + ' preenchido(s); ' + r.ignorados +
      ' ignorado(s) por Nova Seq vazia. Confira antes de salvar.'
    );
  };

  barra.querySelector('#am-lista').onclick = () => {
    const abrir = popup.style.display !== 'block';
    msgbox.style.display = 'none';
    posicionar();
    popup.style.display = abrir ? 'block' : 'none';
  };

  barra.querySelector('#am-excel').onclick = () => {
    try {
      const r = gerarExcel();
      if (!r.n) return mostrar('Nenhum pedido encontrado.', true);
      let t = r.n + ' pedidos exportados.';
      if (r.faltando.length) t += ' Cabecalhos nao encontrados: ' + r.faltando.join(', ');
      mostrar(t, r.faltando.length > 0);
    } catch (e) {
      mostrar('Erro: ' + e.message, true);
    }
  };

  barra.querySelector('#am-limpar').onclick = () => {
    if (!confirm('Limpar Nova Rota e Nova Seq de todas as linhas da tela? (nada e salvo)')) return;
    mostrar(limparCampos() + ' campo(s) limpo(s).');
  };

  barra.querySelector('#am-min').onclick = () => {
    guardar('min', '1');
    popup.style.display = 'none';
    msgbox.style.display = 'none';
    atualizar();
  };
  mini.onclick = () => { guardar('min', '0'); atualizar(); };

  popup.querySelector('#am-fechar').onclick = () => { popup.style.display = 'none'; };
  popup.querySelector('#am-seq').onclick = preencherSeq;
  popup.querySelector('#am-limpar-lista').onclick = () => {
    popup.querySelector('#am-lista-texto').value = '';
    mostrar('Lista limpa.');
  };

  // ---------- Visibilidade ----------
  function atualizar() {
    const temTabela = getCamposRota().length > 0;
    const minimizado = ler('min', '0') === '1';
    barra.style.display = temTabela && !minimizado ? 'flex' : 'none';
    mini.style.display = temTabela && minimizado ? 'block' : 'none';
    if (!temTabela || minimizado) {
      popup.style.display = 'none';
      msgbox.style.display = 'none';
    }
    posicionar();
  }

  atualizar();
  setInterval(atualizar, 1000);
  window.addEventListener('resize', posicionar);
})();
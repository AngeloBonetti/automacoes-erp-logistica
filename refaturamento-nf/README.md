# Copiar NF / Colar no Refaturamento

Userscript que copia os itens de uma nota fiscal e preenche a tela de refaturamento do ERP.

## O problema

Ao refaturar uma nota, a quantidade (caixas), o peso e o preço de **cada item** precisavam ser digitados de novo à mão, olhando a nota original. Além de demorado, é fácil errar um número. Em notas com mais de 10 itens, entre preencher e conferir, isso levava até 5 minutos, num setor em que tempo é justamente o que falta.

## Resultado

- Até **5 minutos a menos** por nota refaturada.
- Menos risco de erro: o botão **Verificar** mostra na hora qualquer valor diferente da nota original.

## O que o script faz

1. **Na tela da nota fiscal**: aparece o botão **Copiar itens da NF**. Ele lê a tabela de itens e guarda os dados (também copia para a área de transferência, no formato do Excel).
2. **Na tela de refaturamento**: aparecem os botões **Colar itens da NF** e **Verificar**.
   - Antes de colar, mostra um resumo da nota e pede confirmação.
   - Casa cada item pelo **código do produto** e preenche quantidade, peso e preço, um campo por vez (com uma pausa entre eles, para a tela do sistema acompanhar).
   - Dá para **parar** no meio.
3. **Verificar**: compara a tela com a nota copiada e pinta de vermelho o que ficou diferente. Serve para conferir se as alterações feitas à mão são exatamente as que se queria.

## Destaques técnicos

- O script reconhece sozinho em qual tela está (nota aberta ou refaturamento) e mostra só os botões daquela tela.
- Descobre os campos de cada linha em três etapas: configuração manual, padrão do id do campo e, como plano B, ordem dos campos editáveis na linha.
- Preenchimento assíncrono (`async/await`) para não atropelar o sistema.
- Tratamento de números no formato brasileiro (`1.234,56`).

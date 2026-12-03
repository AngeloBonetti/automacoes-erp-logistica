# Automações para ERP de logística

Scripts que criei para automatizar tarefas manuais e repetitivas do meu dia a dia no setor de logística e faturamento. Eles rodam direto no navegador, por cima do sistema web (ERP) da empresa, sem mexer no servidor nem no código do sistema.

| Script | O que resolve | Resultado |
|---|---|---|
| [Rotas e Sequência de Entrega](rotas-entrega/) | Montar a rota e a ordem de entrega dos pedidos digitando campo por campo | Pelo menos **20 minutos por dia** economizados, e a própria logística passou a fazer sozinha |
| [Copiar NF / Colar no Refaturamento](refaturamento-nf/) | Redigitar quantidade, peso e preço de cada item da nota ao refaturar | Até **5 minutos** a menos por nota, sem erro de digitação |

## Como funcionam

São **userscripts**: arquivos JavaScript carregados pela extensão [Tampermonkey](https://www.tampermonkey.net/), que insere botões na própria tela do sistema. O script lê a tabela da página (DOM), preenche os campos e dispara os mesmos eventos que o sistema espera de uma digitação normal (`input`, `change`, `blur`).

Nos dois scripts, **nada é salvo sozinho**: eles preenchem a tela, mostram um resumo do que fizeram e destacam o que precisa ser conferido. Quem clica em Salvar no sistema é sempre a pessoa.

## Tecnologias

- JavaScript (ES6+), manipulação de DOM e eventos
- Tampermonkey (userscripts)
- [SheetJS](https://sheetjs.com/) para gerar arquivos Excel no navegador
- `localStorage` para guardar preferências e dados entre telas
- Algoritmo de similaridade de texto (distância de Levenshtein + bigramas) para casar nomes digitados com erro

## Como usar

1. Instale a extensão Tampermonkey no navegador.
2. Abra o arquivo `.user.js` da pasta do script e clique em **Raw**. O Tampermonkey oferece a instalação.
3. No cabeçalho do script, troque `@match http://SEU-ERP/*` pelo endereço do seu sistema.
4. Os ids dos campos (`vped-...`, `vite-...`) são os do sistema que eu uso. Em outro ERP, eles precisam ser ajustados.

## Observação

Os nomes da empresa, do sistema, de pessoas e o endereço interno foram removidos. O código foi desenvolvido por mim com apoio de IA (Claude) para acelerar a escrita e a revisão.

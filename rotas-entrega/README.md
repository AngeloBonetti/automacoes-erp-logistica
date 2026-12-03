# Rotas e Sequência de Entrega

Userscript que adiciona uma barra de ferramentas na tela de montagem de carga do ERP.

## O problema

Para montar uma carga, cada pedido precisa receber uma **Nova Rota** e uma **Nova Seq** (a ordem de entrega). As listas com a ordem chegam de fora: às vezes com o número do pedido, às vezes só com o nome do cliente, digitado à mão e com erros ("Hofman" em vez de "Hoffmann", "abc comercio" em vez de "A.B.C. COMÉRCIO LTDA"). Antes do script, era preciso achar cada pedido na tela e digitar os dois campos, linha por linha. Era tão trabalhoso que a pessoa da logística precisava pedir para outra pessoa ajustar as rotas.

## Resultado

- Pelo menos **20 minutos economizados por dia**.
- A **própria pessoa da logística** passou a montar as rotas, sem depender de outra pessoa.

## O que o script faz

1. **Nova Rota em lote**: aplica a rota em todos os pedidos marcados, ou só nos que já têm sequência.
2. **Nova Seq por lista**: cola-se a lista e o script preenche a sequência sozinho.
   - **Por número do pedido**: casa direto com o pedido da tela.
   - **Por nome do cliente**: compara o nome digitado com Razão Social, Obs e Bairro, tolerando erros de digitação, acentos, abreviações, letras repetidas e palavras grudadas.
   - Detecta automaticamente qual dos dois tipos de lista foi colado.
   - Pedidos extras do mesmo cliente recebem a mesma sequência.
3. **Exportar Excel**: gera a planilha de entregas do dia a partir da tela.
4. **Desfazer**: limpa os campos preenchidos (só na tela, nada é salvo).

## Segurança na conferência

- Cada nome recebe uma **nota de 0 a 100%**. Abaixo do mínimo, é dado como "não encontrado".
- Nomes com nota baixa, ou com dois clientes parecidos competindo, ficam **pintados de laranja** para conferir.
- Ao final aparece um resumo: quantos foram preenchidos, quais ficaram em dúvida, quais não foram achados e quais pedidos da tela ficaram sem sequência.

## Destaques técnicos

- Normalização de texto (acentos, pontuação, letras soltas como "A B C" → "abc", números romanos como "II" → 2).
- Similaridade por **distância de Levenshtein**, prefixos e **bigramas**, com peso maior para palavras longas e para números (ex.: "loja 05").
- Casamento **um-para-um**: as melhores notas escolhem primeiro, para um nome não "roubar" a linha de outro.
- Configurável no topo do arquivo: rota padrão, notas mínima e segura, cores e layout do Excel.

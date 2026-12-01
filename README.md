# Alertas automáticos de vencimento (Google Apps Script)

Automação que lê uma planilha de contas a pagar no Google Sheets e envia todo dia um e-mail com o resumo do que precisa de atenção:

- contas **em atraso**
- contas que **vencem hoje**
- contas que vencem nos **próximos 7 dias**
- o **total comprometido** somando as três listas

## O problema

As contas e vencimentos de um cliente ficavam numa planilha bem organizada, mas a planilha só funciona se alguém abre. Numa semana corrida ninguém abriu, e uma conta venceu, gerando juros e multa.

A solução foi inverter a lógica: em vez de alguém ir até a planilha, a planilha manda o resumo por e-mail todas as manhãs. Uso um script por planilha de cliente, então cada cliente tem o próprio e-mail, com o próprio contexto.

## Como funciona

1. Um acionador (trigger) diário do Apps Script executa `enviarAlertasContas`.
2. O script lê a aba configurada e localiza as colunas pelo nome do cabeçalho. A ordem das colunas não importa.
3. Linhas com status `PAGO`, `PAGA` ou `LIQUIDADO` são ignoradas.
4. Cada conta é classificada pela data de vencimento (atrasada, hoje ou próximos 7 dias), já no fuso horário da planilha.
5. Se houver alguma conta, o script monta um e-mail em HTML e envia com `MailApp`. Se não houver nada, nenhum e-mail é enviado.

## Formato da planilha

A primeira linha precisa ter cabeçalhos que contenham estas palavras (maiúsculas ou minúsculas):

| Coluna | Obrigatória | Exemplos de cabeçalho aceitos |
| --- | --- | --- |
| Vencimento | Sim | `Vencimento`, `Data de vencimento` |
| Descrição | Sim | `Descrição`, `Descricao` |
| Valor | Não | `Valor`, `Valor previsto` |
| Status | Não | `Status`, `Situação` |
| Categoria | Não | `Categoria`, `Centro de custo` |

As datas podem estar como data do Sheets ou como texto `dd/mm/aaaa`. Os valores podem ser número ou texto como `R$ 1.234,56`.

## Como usar

1. Na planilha, abra **Extensões > Apps Script**.
2. Cole o conteúdo de [`Code.gs`](Code.gs).
3. Ajuste o objeto `CONFIG` no topo do arquivo:
   - `NOME_ABA`: nome da aba com as contas.
   - `EMAIL_DESTINO`: quem recebe o resumo.
   - `NOME_REMETENTE`: nome que aparece no assunto e no rodapé.
   - `LINHA_INICIAL`: primeira linha com dados (2, se a linha 1 for o cabeçalho).
4. Execute `enviarAlertasContas` uma vez manualmente para autorizar o acesso à planilha e ao envio de e-mail.
5. Em **Acionadores**, crie um acionador para `enviarAlertasContas`, do tipo **Baseado em tempo > Contador de dias**, no horário que preferir (por exemplo, entre 7h e 8h).

## Tecnologias

- Google Apps Script (JavaScript)
- SpreadsheetApp (leitura do Google Sheets)
- MailApp (envio de e-mail em HTML)
- Acionadores baseados em tempo

## Próximos passos

- Ler os destinatários de uma aba de configuração, em vez de deixar no código.
- Enviar alerta também por WhatsApp ou Telegram.
- Adicionar testes para as regras de classificação de datas.

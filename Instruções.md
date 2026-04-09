# Automação de Envio de Emails

## Como funciona

Esta ferramenta automatiza o envio de e-mails de cobrança com base nas datas informadas na planilha **diligenciamento.xlsx**.

O sistema verifica as datas de entrega e envia automaticamente e-mails quando faltarem:

* 10 dias
* 5 dias
* 3 dias
* 1 dia

A data considerada será:

* **Data de Remarcação**, caso exista
* **Data Promessa**, caso não haja remarcação

Após o envio do e-mail, o sistema registra automaticamente na planilha a quantidade de dias da cobrança enviada.

---

## Como executar

1. Coloque o arquivo **diligenciamento.xlsx** na mesma pasta do **app.exe**
2. Clique duas vezes no arquivo **app.exe**
3. A interface será aberta
4. Clique no botão **Executar**
5. Aguarde a finalização do processo

Pronto! Os e-mails serão preparados automaticamente no Outlook.

---

## Requisitos

* Outlook instalado e configurado (basta ter a versão desktop)
* Planilha **diligenciamento.xlsx** na mesma pasta do executável
* Planilha **diligenciamento.xlsx** atualizada
* Planilha **diligenciamento.xlsx** fechada (isso é necessário pois a aplicação não consegue acessar se ela estiver aberta)

---

## Observações

* O sistema não envia e-mails fora dos dias configurados
* Apenas linhas com e-mail preenchido serão processadas
* **Não altere o nome da planilha ou das colunas**

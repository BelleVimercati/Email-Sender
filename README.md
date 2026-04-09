# 📧 Automação de Envio de Emails - Diligenciamento

## 📌 Visão Geral

Este projeto consiste em uma ferramenta de automação para envio de e-mails de diligenciamento com base em datas registradas em uma planilha Excel. A aplicação foi desenvolvida em Python e possui interface gráfica simples para facilitar a utilização por usuários não técnicos.

A solução automatiza a verificação de prazos e a geração de e-mails, reduzindo a necessidade de acompanhamento manual e diminuindo o risco de atrasos.

---

## ⚙️ Funcionamento

A aplicação executa o seguinte fluxo:

1. Leitura da planilha **diligenciamento.xlsx**
2. Extração dos dados relevantes:

   * PO
   * Fornecedor
   * Data Promessa
   * Data de Remarcação
   * Email
   * Status de cobrança
3. Definição da data a ser utilizada:

   * Prioriza **Data de Remarcação**
   * Caso contrário, utiliza **Data Promessa**
4. Cálculo da diferença entre a data atual e a data de entrega
5. Verificação dos critérios de envio:

   * 10 dias
   * 5 dias
   * 3 dias
   * 1 dia
6. Geração do e-mail em HTML
7. Integração com Outlook para criação do e-mail
8. Registro da cobrança na planilha
9. Salvamento do arquivo atualizado

---

## 🏗️ Arquitetura

A aplicação foi estruturada de forma modular, separando responsabilidades em funções específicas:

### Principais Componentes

* **Leitura de dados**

  * Responsável por carregar a planilha Excel
  * Utiliza a biblioteca `openpyxl`

* **Processamento de dados**

  * Seleção da data válida
  * Cálculo dos dias restantes

* **Criação de mensagem**

  * Geração dinâmica de e-mail em HTML

* **Envio de e-mail**

  * Integração com Outlook via `win32com`

* **Interface gráfica**

  * Botão de execução utilizando `CustomTkinter`

---

## 🛠️ Tecnologias Utilizadas

* Python 3.x
* OpenPyXL — Manipulação de arquivos Excel
* Win32com — Integração com Microsoft Outlook
* CustomTkinter — Interface gráfica
* PyInstaller — Geração do executável

---

## 🖥️ Interface

A aplicação possui uma interface gráfica simples com:

* Botão **Executar**
* Feedback visual de execução
* Execução sem necessidade de terminal

Isso permite que usuários não técnicos executem a automação facilmente.

---

## 🚀 Como Executar

1. Coloque o arquivo **diligenciamento.xlsx** na mesma pasta do executável
2. Execute o arquivo **app.exe**
3. Clique no botão **Executar**
4. Aguarde a finalização do processo

---

## 📋 Requisitos

* Windows
* Microsoft Outlook instalado e configurado
* Python (apenas para desenvolvimento)
* Planilha **diligenciamento.xlsx**

---

## 📂 Estrutura do Projeto

```
Automacao_Email/
├── app.py              # Interface gráfica
├── script.py           # Lógica principal
├── diligenciamento.xlsx
├── README.md
```

---

## 🔄 Fluxo de Execução

```
Interface → Leitura Excel → Processamento → Criação Email → Outlook → Atualização Excel
```

---

## 📈 Possíveis Melhorias

* Seleção dinâmica da planilha
* Barra de progresso
* Log de execução
* Configuração de dias de cobrança
* Envio automático sem abertura do Outlook
* Validação de dados da planilha

---

## 🎯 Objetivo

Automatizar o processo de diligenciamento, reduzir esforço manual e aumentar a confiabilidade no acompanhamento de prazos.

---

## 👩‍💻 Autoria

Projeto desenvolvido para automação de processos internos e ganho de produtividade operacional.

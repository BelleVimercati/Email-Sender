import pandas as pd
import win32com.client as win32
from datetime import datetime, timedelta, time
import os


BASE_DIR = os.path.dirname(os.path.abspath(__file__))

ARQUIVO = os.path.join(
    BASE_DIR,
    "scraping",
    "diligenciamento_teste.xlsx"
)    

DIAS_COBRANCA = [10, 5, 3, 1]

COLUNAS_COBRANCA = {
    10:  "Cobrança (10 dias)",
    5: "Cobrança (5 dias)",
    3: "Cobrança (3 dias)*",
    1: "Cobrança (Véspera)",  
}

df = pd.read_excel(ARQUIVO, dtype=str).fillna("")

def criar_mensagem(nome, data_entrega, po):
    print("criou mensagem")
    mensagem = f"""
    <html>
        <body>

            <p>Olá, <b>{nome}</b>!</p>

            <p>
                Gentileza verificar e confirmar a entrega
                do pedido {po} até o dia
                {data_entrega.strftime('%d/%m/%Y')}.
            </p>

            <br>

            <p>
                Qualquer dúvida estou à disposição.
            </p>

            <p>
                Atenciosamente
            </p>

        </body>
    </html>
    """

    return mensagem

def criar_mensagem_inicial(data_entrega):

    mensagem = f"""
    <html>
        <body>

            <p>Bom dia,</b></p>
            <p>Gentileza confirmar o recebimento da ordem de compra anexa no prazo de até 24 horas.</b></p>

            <p>
                Solicito atenção ao prazo de entrega (<b>{data_entrega.strftime('%d/%m/%Y')}</b>.) estabelecido e que qualquer imprevisto que possa impactá-lo seja previamente comunicado.
            </p>

            <br>

            <p>
                Atenciosamente
            </p>

        </body>
    </html>
    """

    return mensagem

def calcular_data_agendamento(data_entrega, dias_cabranca):
    data_envio = (data_entrega - timedelta(days=dias_cabranca))

    data_envio = datetime.combine(data_envio, time(8,0))

    return data_envio

def escolher_data(data_promessa, data_remarcacao):
    if pd.notna(data_remarcacao) and data_remarcacao != "":
        return data_remarcacao

    return data_promessa

def validar_anexo(po, anexo):
    if not anexo:
        print(f"PO {po} sem anexo")
        return False

    if not os.path.exists(anexo):

        print(f"Arquivo não encontr ado: {anexo}")
        return False
    
    return True

def enviar_email(destinatario, assunto, corpo, data_agendada, anexo=None):

    outlook = win32.Dispatch("outlook.application")

    email = outlook.CreateItem(0)

    email.To = destinatario
    email.Subject = assunto
    email.HTMLBody = corpo

    # Adiciona anexo
    if anexo and os.path.exists(anexo):

        email.Attachments.Add(anexo)

    email.DeferredDeliveryTime = data_agendada

    email.Display()

    print(
    f"Email agendado para "
    f"{data_agendada}"
)

def processar_primeiro_envio(df, index, po, email_destino, data_usada, anexo):
        primeiro_envio = df.loc[index, "1ª ENVIO"]

        if primeiro_envio == "TRUE":
            return
        
        mensagem_inicial = criar_mensagem_inicial(
            pd.to_datetime(data_usada, dayfirst=True)
        )

        assunto_inicial = (
            f"Pedido registrado - PO {po}"
        )

        enviar_email(
            email_destino,
            assunto_inicial,
            mensagem_inicial,
            datetime.now(),
            anexo
        )

        df.loc[index, "1ª ENVIO"] = "TRUE"

        print(
            f"Primeiro envio realizado "
            f"para PO {po}"
        )

def processar_cobrancas(df, index, row, po, fornecedor, data_usada,email_destino, anexo):
    if not validar_anexo(po, anexo):
        return
    
    data_convertida = pd.to_datetime(data_usada, dayfirst=True)

    for dias in DIAS_COBRANCA:

        coluna = COLUNAS_COBRANCA[dias]

        if row.get(coluna, "") == "TRUE":
            continue

        mensagem = criar_mensagem(
            fornecedor, data_convertida, po
        )

        assunto = f"Confirmação de recebimento - PO {po}"

        data_agendada = calcular_data_agendamento(
            data_convertida, dias
        )

        enviar_email(email_destino, assunto, mensagem, data_agendada, anexo)

        df.loc[index, coluna] = "TRUE"
        # Atualiza coluna
        df.loc[index, "Dias Cobrança"] = str(dias)

        print(f"Email preparado para PO {po}")


def processar_planilha_cobranca():
    df = pd.read_excel(ARQUIVO, dtype=str).fillna("")

    for index, row in df.iterrows():
        po = row.get("PO (Pedido)", "")
        fornecedor = row.get("Fornecedor", "")
        data_promessa = row.get("Data Promessa", "")
        data_remarcacao = row.get("Data Remarcação", "")
        email_destino = row.get("Email", "")
        anexo = row.get("Anexo", "")

        data_usada = escolher_data(data_promessa, data_remarcacao)

        processar_primeiro_envio(df, index, po, email_destino, data_usada, anexo)

        processar_cobrancas(
            df, index, row, po, fornecedor, data_usada, email_destino, anexo
        )

    df.to_excel(ARQUIVO, index=False)

    print("Processamento concluído.")


if __name__ == "__main__":
    processar_planilha_cobranca()

import pandas as pd
import win32com.client as win32
from datetime import datetime
import os

def processar_planilha_cobranca():
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

    ARQUIVO = os.path.join(
        BASE_DIR,
        "scraping",
        "diligenciamento_teste.xlsx"
    )    
    
    DIAS_COBRANCA = [10, 5, 3, 1]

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


    def escolher_data(data_promessa, data_remarcacao):

        if pd.notna(data_remarcacao) and data_remarcacao != "":
            return data_remarcacao

        return data_promessa


    def deve_enviar_email(data_entrega):
        print("deve enviar")
        if not data_entrega:
            return None

        hoje = datetime.today().date()

        # Converte string para datetime
        data_promessa = pd.to_datetime(data_entrega, dayfirst=True).date()

        dias = (data_promessa - hoje).days

        if dias in DIAS_COBRANCA:
            return dias

        return None


    def enviar_email(destinatario, assunto, corpo, anexo=None):

        outlook = win32.Dispatch("outlook.application")

        email = outlook.CreateItem(0)

        email.To = destinatario
        email.Subject = assunto
        email.HTMLBody = corpo

        # Adiciona anexo
        if anexo and os.path.exists(anexo):

            email.Attachments.Add(anexo)

        email.Display()

    for index, row in df.iterrows():

        po = row.get("PO (Pedido)", "")
        fornecedor = row.get("Fornecedor", "")
        data_promessa = row.get("Data Promessa", "")
        data_remarcacao = row.get("Data Remarcação", "")
        email_destino = row.get("Email", "")
        anexo = row.get("Anexo", "")

        data_usada = escolher_data(data_promessa, data_remarcacao)

        dias = deve_enviar_email(data_usada)

        if dias:

            # Valida anexo
            if not anexo:

                print(f"PO {po} sem anexo")

                continue

            if not os.path.exists(anexo):

                print(f"Arquivo não encontrado: {anexo}")

                continue

            mensagem = criar_mensagem(
                fornecedor, pd.to_datetime(data_usada, dayfirst=True), po
            )

            assunto = f"Confirmação de recebimento - PO {po}"

            enviar_email(email_destino, assunto, mensagem, anexo)

            # Atualiza coluna
            df.loc[index, "Dias Cobrança"] = str(dias)

            print(f"Email preparado para PO {po}")

    df.to_excel(ARQUIVO, index=False)

    print("Processamento concluído.")

if __name__ == "__main__":
    processar_planilha()
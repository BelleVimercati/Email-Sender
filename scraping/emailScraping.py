""" Adicionar verificações de erro """

from openpyxl import load_workbook
import win32com.client as win32
from datetime import datetime
import pandas as pd
import os

def processar_planilha():
    outlook = win32.Dispatch('outlook.application').GetNamespace('MAPI')

    root_folder = outlook.Folders.Item(1)  # Acessa a primeira conta de email

    inbox_folder = root_folder.Folders['Caixa de Entrada']  # Acessa a pasta "Caixa de Entrada"

    messages = inbox_folder.Items.Restrict(
        "@SQL=\"urn:schemas:httpmail:subject\" like '%Documento Ordem de Compra%'"
    )

    pasta_download = r"C:\temp\anexos"

    os.makedirs(pasta_download, exist_ok=True)

    excel_path = r".\diligenciamento_teste.xlsx"

    df = pd.read_excel(excel_path, dtype=str).fillna("")

    for msg in messages:
        print(f"Email encontrado: {msg.Subject}")

        attachments = msg.Attachments

        for attachment in attachments:

            nome_arquivo = attachment.FileName

            caminho_arquivo = os.path.join(pasta_download, nome_arquivo)

            attachment.SaveAsFile(caminho_arquivo)

            print(f"Anexo salvo: {caminho_arquivo}")

            nome_sem_extensao = os.path.splitext(nome_arquivo)[0]

            filtro = df["PO (Pedido)"] == nome_sem_extensao

            df.loc[filtro, "Anexo"] = caminho_arquivo

    df.to_excel(excel_path, index=False)
    print("Processamento concluído. Anexos salvos e planilha atualizada.")

if __name__ == "__main__":
    processar_planilha()

from openpyxl import load_workbook
import win32com.client as win32
from datetime import datetime

ARQUIVO = 'diligenciamento.xlsx'
ABA = 'Dados'
DIAS_COBRANCA = [10, 5, 3, 1]

def carregar_planilha():
    arquivo = load_workbook(ARQUIVO)
    aba = arquivo[ABA]
    return arquivo, aba

def criar_mensagem(nome, data_entrega, po):
    mensagem = f"""
    <html>
        <body>
            <p>Olá, <b>{nome}</b>!</p>
            
            <p>Gentileza verificar e confirmar a entrega do pedido {po} até o dia {data_entrega.strftime('%d/%m/%Y')}.</p>
            
            <br>
            <p>Qualquer dúvida estou à disposição.</p>
            
            <p>
                Atenciosamente<br>
            </p>
        </body>
    </html>
    """
    return mensagem

def deve_enviar_email(data_entrega):
    if not data_entrega:
        return None
    
    hoje = datetime.today().date()
    data_promessa = data_entrega.date()

    dias = (data_promessa - hoje).days

    if dias in DIAS_COBRANCA:
        return dias
    return None

def enviar_email(destinatario, assunto, corpo):
        outlook = win32.Dispatch('outlook.application')
        email = outlook.CreateItem(0)

        email.To = destinatario
        email.Subject = assunto
        email.HTMLBody = corpo
        email.Display()

def escolher_cata(data_promessa, data_remarcacao):
    return data_remarcacao if data_remarcacao else data_promessa

def processar_planilha():
    arquivo, aba = carregar_planilha()

    for i, linha in enumerate(aba.iter_rows(min_row=2, values_only=True), start=2):
        po = linha[0]
        fornecedor = linha[1]
        data_promessa = linha[2]
        data_remarcacao = linha[3]
        email = linha[5]


        data_usada = escolher_cata(data_promessa, data_remarcacao)

        dias = deve_enviar_email(data_usada)

        if dias:
            mensagem = criar_mensagem(fornecedor, data_usada, po)
            assunto = f'Confirmação de recebimento - PO {po}'

            enviar_email(email, assunto, mensagem)

            aba[f"O{i}"] = dias
    arquivo.save('diligenciamento.xlsx')

if __name__ == "__main__":
    processar_planilha()

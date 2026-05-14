import customtkinter as ctk
from tkinter import messagebox
import threading
import pythoncom
import sys
import os

# pega pasta anterior
sys.path.append(
    os.path.abspath(
        os.path.join(os.path.dirname(__file__), "..")
    )
)

from emailScraping import processar_planilha
from script import processar_planilha_cobranca

# =========================
# CONFIG
# =========================

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

# =========================
# EXECUÇÃO
# =========================


def executar():

    pythoncom.CoInitialize()

    try:

        botao.configure(state="disabled")

        status_label.configure(text="Processando emails...")

        progress.start()

        # Executa script
        processar_planilha()

        progress.stop()

        progress.set(1)

        status_label.configure(text="Processamento concluído!")

        messagebox.showinfo("Sucesso", "Anexos processados com sucesso!")

    except Exception as e:

        progress.stop()

        progress.set(0)

        status_label.configure(text="Erro durante processamento")

        messagebox.showerror("Erro", str(e))

    finally:

        botao.configure(state="normal")

        pythoncom.CoUninitialize()


def executar_thread():

    thread = threading.Thread(target=executar, daemon=True)

    thread.start()


def executar_cobranca():

    pythoncom.CoInitialize()

    try:

        botao2.configure(state="disabled")

        status_label2.configure(text="Enviando cobranças...")

        progress2.start()

        # Executa cobrança
        processar_planilha_cobranca()

        progress2.stop()

        progress2.set(1)

        status_label2.configure(text="Cobranças enviadas!")

        messagebox.showinfo("Sucesso", "Emails enviados com sucesso!")

    except Exception as e:

        progress2.stop()

        progress2.set(0)

        status_label2.configure(text="Erro durante envio")

        messagebox.showerror("Erro", str(e))

    finally:

        botao2.configure(state="normal")

        pythoncom.CoUninitialize()


def executar_thread_cobranca():

    thread = threading.Thread(target=executar_cobranca, daemon=True)

    thread.start()


# =========================
# APP
# =========================

app = ctk.CTk()

app.title("Automação Outlook")

app.geometry("950x560")

app.resizable(False, False)

# =========================
# TABS
# =========================

tabview = ctk.CTkTabview(app)

tabview.pack(fill="both", expand=True, padx=15, pady=15)

tabview.add("Buscar Anexos")
tabview.add("Enviar Cobranças")

# =========================
# TAB 1
# =========================

tab1 = tabview.tab("Buscar Anexos")

tab1.grid_columnconfigure(0, weight=1)
tab1.grid_columnconfigure(1, weight=1)

tab1.grid_rowconfigure(0, weight=1)

# =========================
# FRAME ESQUERDO
# =========================

left_frame = ctk.CTkFrame(tab1)

left_frame.grid(row=0, column=0, sticky="nsew", padx=(15, 5), pady=15)

# =========================
# FRAME DIREITO
# =========================

right_frame = ctk.CTkFrame(tab1)

right_frame.grid(row=0, column=1, sticky="nsew", padx=(5, 15), pady=15)

# =========================
# CARD INSTRUÇÕES
# =========================

instruction_card = ctk.CTkFrame(left_frame, fg_color="#2F6FED", corner_radius=20)

instruction_card.pack(fill="both", expand=True, padx=20, pady=20)

titulo_instrucao = ctk.CTkLabel(
    instruction_card,
    text="Instruções",
    font=ctk.CTkFont(size=22, weight="bold"),
    text_color="white",
    justify="left",
)

titulo_instrucao.pack(anchor="w", padx=25, pady=(30, 15))

separator = ctk.CTkFrame(
    instruction_card, width=120, height=3, fg_color="#AFC8FF", corner_radius=10
)

separator.pack(anchor="w", padx=25, pady=(0, 20))

descricao_instrucao = ctk.CTkLabel(
    instruction_card,
    text=(
        "Este sistema busca emails do Outlook,\n"
        "baixa automaticamente os anexos\n"
        "e atualiza a planilha Excel.\n\n"
        "Como utilizar:\n\n"
        "• Mantenha o Outlook aberto\n"
        "• Verifique se a planilha está fechada\n"
        "• Clique em 'Executar Automação'\n"
        "• Aguarde o processamento"
    ),
    justify="left",
    text_color="white",
    font=ctk.CTkFont(size=14),
    wraplength=280,
)

descricao_instrucao.pack(anchor="w", padx=25, pady=(0, 20))

# =========================
# CONTEÚDO DIREITO
# =========================

titulo = ctk.CTkLabel(
    right_frame, text="Buscador de Anexos", font=ctk.CTkFont(size=24, weight="bold")
)

titulo.pack(pady=(30, 15))

descricao = ctk.CTkLabel(
    right_frame,
    text=(
        "Busca emails do Outlook,\n"
        "baixa anexos e atualiza\n"
        "a planilha automaticamente."
    ),
    justify="center",
    font=ctk.CTkFont(size=14),
)

descricao.pack(pady=(0, 25))

botao = ctk.CTkButton(
    right_frame,
    text="Executar Automação",
    command=executar_thread,
    width=220,
    height=45,
    font=ctk.CTkFont(size=15),
)

botao.pack(pady=15)

progress = ctk.CTkProgressBar(right_frame, width=250)

progress.pack(pady=20)

progress.configure(mode="indeterminate")

progress.set(0)

status_label = ctk.CTkLabel(
    right_frame,
    text="Aguardando execução...",
    text_color="gray",
    font=ctk.CTkFont(size=13),
)

status_label.pack(pady=10)

footer = ctk.CTkLabel(
    right_frame,
    text="Outlook + Excel Automation",
    text_color="gray50",
    font=ctk.CTkFont(size=11),
)

footer.pack(side="bottom", pady=20)

# =========================
# TAB 2
# =========================

tab2 = tabview.tab("Enviar Cobranças")

tab2.grid_columnconfigure(0, weight=1)
tab2.grid_columnconfigure(1, weight=1)

tab2.grid_rowconfigure(0, weight=1)

# =========================
# FRAME ESQUERDO
# =========================

left_frame2 = ctk.CTkFrame(tab2)

left_frame2.grid(row=0, column=0, sticky="nsew", padx=(15, 5), pady=15)

# =========================
# FRAME DIREITO
# =========================

right_frame2 = ctk.CTkFrame(tab2)

right_frame2.grid(row=0, column=1, sticky="nsew", padx=(5, 15), pady=15)

# =========================
# CARD INSTRUÇÕES
# =========================

instruction_card2 = ctk.CTkFrame(left_frame2, fg_color="#2F6FED", corner_radius=20)

instruction_card2.pack(fill="both", expand=True, padx=20, pady=20)

titulo_instrucao2 = ctk.CTkLabel(
    instruction_card2,
    text="Instruções",
    font=ctk.CTkFont(size=22, weight="bold"),
    text_color="white",
)

titulo_instrucao2.pack(anchor="w", padx=25, pady=(30, 15))

separator2 = ctk.CTkFrame(
    instruction_card2, width=120, height=3, fg_color="#AFC8FF", corner_radius=10
)

separator2.pack(anchor="w", padx=25, pady=(0, 20))

descricao_instrucao2 = ctk.CTkLabel(
    instruction_card2,
    text=(
        "Este sistema envia emails automáticos\n"
        "de cobrança com base nas datas\n"
        "da planilha Excel.\n\n"
        "Como utilizar:\n\n"
        "• Mantenha o Outlook aberto\n"
        "• Verifique se a planilha está fechada\n"
        "• Confira os emails cadastrados\n"
        "• Clique em 'Executar Cobrança'\n"
        "• Aguarde o processamento"
    ),
    justify="left",
    text_color="white",
    font=ctk.CTkFont(size=14),
    wraplength=280,
)

descricao_instrucao2.pack(anchor="w", padx=25, pady=(0, 20))

# =========================
# CONTEÚDO DIREITO
# =========================

titulo2 = ctk.CTkLabel(
    right_frame2, text="Automação de Cobrança", font=ctk.CTkFont(size=24, weight="bold")
)

titulo2.pack(pady=(30, 15))

descricao2 = ctk.CTkLabel(
    right_frame2,
    text=(
        "Envia emails automáticos\n" "com base nas datas\n" "de entrega da planilha."
    ),
    justify="center",
    font=ctk.CTkFont(size=14),
)

descricao2.pack(pady=(0, 25))

botao2 = ctk.CTkButton(
    right_frame2,
    text="Executar Cobrança",
    command=executar_thread_cobranca,
    width=220,
    height=45,
    font=ctk.CTkFont(size=15),
)

botao2.pack(pady=15)

progress2 = ctk.CTkProgressBar(right_frame2, width=250)

progress2.pack(pady=20)

progress2.configure(mode="indeterminate")

progress2.set(0)

status_label2 = ctk.CTkLabel(
    right_frame2,
    text="Aguardando execução...",
    text_color="gray",
    font=ctk.CTkFont(size=13),
)

status_label2.pack(pady=10)

footer2 = ctk.CTkLabel(
    right_frame2,
    text="Outlook + Excel Automation",
    text_color="gray50",
    font=ctk.CTkFont(size=11),
)

footer2.pack(side="bottom", pady=20)

# =========================
# START
# =========================

app.mainloop()

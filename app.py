import customtkinter as ctk
from tkinter import messagebox
import threading
import pythoncom

from script import processar_planilha

ctk.set_appearance_mode("light")  # light ou dark
ctk.set_default_color_theme("blue")


def executar():
    pythoncom.CoInitialize()

    try:
        status_label.configure(text="Processando...")
        progress.start()

        processar_planilha()

        progress.stop()
        status_label.configure(text="Finalizado com sucesso!")
        messagebox.showinfo("Sucesso", "Emails enviados com sucesso!")

    except Exception as e:
        progress.stop()
        status_label.configure(text="Erro")
        messagebox.showerror("Erro", str(e))


def executar_thread():
    thread = threading.Thread(target=executar)
    thread.start()


# Janela
app = ctk.CTk()
app.title("Automação de Emails")
app.geometry("400x250")

titulo = ctk.CTkLabel(
    app, text="Automação de Cobrança", font=ctk.CTkFont(size=20, weight="bold")
)
titulo.pack(pady=20)

botao = ctk.CTkButton(
    app, text="Executar", command=executar_thread, width=200, height=40
)
botao.pack(pady=10)

progress = ctk.CTkProgressBar(app)
progress.pack(pady=10)
progress.set(0)

status_label = ctk.CTkLabel(app, text="Aguardando...", text_color="gray")
status_label.pack(pady=10)

app.mainloop()

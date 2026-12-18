import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd

from pdf_helper import gerar_pdf


class JuntadorPlanilhasApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Juntar Planilhas Excel + PDF")
        self.root.geometry("480x260")
        self.root.resizable(False, False)

        self.arquivos_locais = []

        tk.Label(
            root,
            text="Consolidador de Planilhas Excel",
            font=("Arial", 14, "bold")
        ).pack(pady=15)

        self.btn_local = tk.Button(
            root,
            text="1. Selecionar do Computador (.xlsx / .xls)",
            command=self.selecionar_locais,
            width=36,
            height=2
        )
        self.btn_local.pack(pady=5)

        self.lbl_status = tk.Label(
            root,
            text="Nenhuma planilha selecionada.",
            fg="gray"
        )
        self.lbl_status.pack(pady=12)

        self.btn_processar = tk.Button(
            root,
            text="2. Juntar e Gerar Excel + PDF",
            command=self.iniciar_processamento,
            width=36,
            height=2,
            state=tk.DISABLED
        )
        self.btn_processar.pack(pady=5)

    def selecionar_locais(self):
        arquivos = filedialog.askopenfilenames(
            title="Selecione as planilhas Excel",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
        )
        if arquivos:
            self.arquivos_locais = list(arquivos)
            qtd = len(self.arquivos_locais)
            self.lbl_status.config(
                text=f"{qtd} planilha(s) selecionada(s).",
                fg="blue"
            )
            self.btn_processar.config(state=tk.NORMAL)

    def iniciar_processamento(self):
        caminho_saida = filedialog.asksaveasfilename(
            title="Salvar planilha consolidada como...",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="planilha_consolidada.xlsx"
        )
        if not caminho_saida:
            return

        self.btn_local.config(state=tk.DISABLED)
        self.btn_processar.config(state=tk.DISABLED)
        self.lbl_status.config(text="Iniciando processamento...", fg="orange")

        thread = threading.Thread(
            target=self.processar,
            args=(caminho_saida,),
            daemon=True
        )
        thread.start()

    def processar(self, caminho_excel):
        try:
            lista_dfs = []
            total = len(self.arquivos_locais)

            for i, arq in enumerate(self.arquivos_locais, start=1):
                df = pd.read_excel(arq)
                lista_dfs.append(df)
                self.root.after(
                    0,
                    lambda idx=i: self.lbl_status.config(
                        text=f"Lendo arquivo {idx} de {total}...",
                        fg="orange"
                    )
                )

            tabela_final = pd.concat(lista_dfs, ignore_index=True)

            self.root.after(0, lambda: self.lbl_status.config(text="Salvando Excel...", fg="orange"))
            tabela_final.to_excel(caminho_excel, index=False)

            self.root.after(0, lambda: self.lbl_status.config(text="Gerando PDF...", fg="orange"))
            caminho_pdf = os.path.splitext(caminho_excel)[0] + ".pdf"
            gerar_pdf(tabela_final, caminho_pdf)

            self.root.after(0, lambda: self.finalizar_sucesso(caminho_excel, caminho_pdf))

        except Exception as erro:
            self.root.after(0, lambda e=erro: self.finalizar_erro(e))

    def finalizar_sucesso(self, caminho_excel, caminho_pdf):
        self.lbl_status.config(text="Concluído com sucesso!", fg="green")
        self.btn_local.config(state=tk.NORMAL)
        self.btn_processar.config(state=tk.NORMAL)
        messagebox.showinfo(
            "Sucesso",
            f"Arquivos gerados com sucesso!\n\nExcel: {caminho_excel}\nPDF: {caminho_pdf}"
        )

    def finalizar_erro(self, erro):
        self.lbl_status.config(text="Erro ao processar.", fg="red")
        self.btn_local.config(state=tk.NORMAL)
        self.btn_processar.config(state=tk.NORMAL)
        messagebox.showerror("Erro", f"Ocorreu um problema:\n{erro}")


if __name__ == "__main__":
    root = tk.Tk()
    app = JuntadorPlanilhasApp(root)
    root.mainloop()
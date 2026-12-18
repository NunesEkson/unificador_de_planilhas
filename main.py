import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd

from pdf_helper import gerar_pdf


class JuntadorPlanilhasApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Juntador de Planilhas do Nando")
        self.root.geometry("540x430")
        self.root.resizable(False, False)

        self.arquivos_locais = []

        tk.Label(
            root,
            text="Juntador de Planilhas do Nando",
            font=("Arial", 14, "bold")
        ).pack(pady=10)

        # Botão para adicionar planilhas
        self.btn_local = tk.Button(
            root,
            text="Jogue suas planilhas aqui Nandinho sz ",
            command=self.adicionar_locais,
            width=36,
            height=2
        )
        self.btn_local.pack(pady=5)

        # Área da lista de arquivos com barra de rolagem
        frame_lista = tk.Frame(root)
        frame_lista.pack(pady=8, padx=20, fill=tk.BOTH, expand=True)

        scrollbar = tk.Scrollbar(frame_lista)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.listbox = tk.Listbox(
            frame_lista,
            selectmode=tk.EXTENDED,  # Permite selecionar mais de uma com Ctrl/Shift
            yscrollcommand=scrollbar.set,
            height=8
        )
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.listbox.yview)

        # Botões para editar a lista
        frame_botoes_lista = tk.Frame(root)
        frame_botoes_lista.pack(pady=5)

        self.btn_remover = tk.Button(
            frame_botoes_lista,
            text="Remover selecionada(s)",
            command=self.remover_selecionadas,
            width=22,
            state=tk.DISABLED
        )
        self.btn_remover.pack(side=tk.LEFT, padx=5)

        self.btn_limpar = tk.Button(
            frame_botoes_lista,
            text="Limpar lista",
            command=self.limpar_lista,
            width=16,
            state=tk.DISABLED
        )
        self.btn_limpar.pack(side=tk.LEFT, padx=5)

        self.lbl_status = tk.Label(
            root,
            text="Nenhuma planilha selecionada.",
            fg="gray"
        )
        self.lbl_status.pack(pady=6)

        self.btn_processar = tk.Button(
            root,
            text="2. Juntar e Gerar Excel + PDF",
            command=self.iniciar_processamento,
            width=36,
            height=2,
            state=tk.DISABLED
        )
        self.btn_processar.pack(pady=8)

    def _atualizar_interface_lista(self):
        """Atualiza o texto de status e o estado dos botões conforme a lista."""
        qtd = len(self.arquivos_locais)
        if qtd > 0:
            self.lbl_status.config(
                text=f"{qtd} planilha(s) na lista.",
                fg="blue"
            )
            self.btn_processar.config(state=tk.NORMAL)
            self.btn_remover.config(state=tk.NORMAL)
            self.btn_limpar.config(state=tk.NORMAL)
        else:
            self.lbl_status.config(
                text="Nenhuma planilha selecionada.",
                fg="gray"
            )
            self.btn_processar.config(state=tk.DISABLED)
            self.btn_remover.config(state=tk.DISABLED)
            self.btn_limpar.config(state=tk.DISABLED)

    def adicionar_locais(self):
        arquivos = filedialog.askopenfilenames(
            title="Selecione as planilhas Excel",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
        )
        if not arquivos:
            return

        adicionados = 0
        for arq in arquivos:
            if arq not in self.arquivos_locais:  # Evita duplicados
                self.arquivos_locais.append(arq)
                self.listbox.insert(tk.END, os.path.basename(arq))
                adicionados += 1

        self._atualizar_interface_lista()

        if adicionados < len(arquivos):
            messagebox.showinfo(
                "Aviso",
                f"{len(arquivos) - adicionados} arquivo(s) já estava(m) na lista e foi(ram) ignorado(s)."
            )

    def remover_selecionadas(self):
        indices = self.listbox.curselection()
        if not indices:
            messagebox.showwarning("Atenção", "Clique em pelo menos uma planilha na lista para remover.")
            return

        # Remove de trás para frente para não bagunçar os índices
        for idx in reversed(indices):
            self.listbox.delete(idx)
            del self.arquivos_locais[idx]

        self._atualizar_interface_lista()

    def limpar_lista(self):
        self.listbox.delete(0, tk.END)
        self.arquivos_locais.clear()
        self._atualizar_interface_lista()

    def _definir_estado_controles(self, estado):
        self.btn_local.config(state=estado)
        self.btn_remover.config(state=estado)
        self.btn_limpar.config(state=estado)
        self.btn_processar.config(state=estado)

    def iniciar_processamento(self):
        caminho_saida = filedialog.asksaveasfilename(
            title="Salvar planilha consolidada como...",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="planilha_consolidada.xlsx"
        )
        if not caminho_saida:
            return

        self._definir_estado_controles(tk.DISABLED)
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
        self._atualizar_interface_lista()
        self.btn_local.config(state=tk.NORMAL)
        self.lbl_status.config(text="Concluído com sucesso!", fg="green")
        messagebox.showinfo(
            "Sucesso",
            f"Arquivos gerados com sucesso!\n\nExcel: {caminho_excel}\nPDF: {caminho_pdf}"
        )

    def finalizar_erro(self, erro):
        self._atualizar_interface_lista()
        self.btn_local.config(state=tk.NORMAL)
        self.lbl_status.config(text="Erro ao processar.", fg="red")
        messagebox.showerror("Erro", f"Ocorreu um problema:\n{erro}")


if __name__ == "__main__":
    root = tk.Tk()
    app = JuntadorPlanilhasApp(root)
    root.mainloop()
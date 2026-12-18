import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import pandas as pd

from drive_helper import autenticar_drive, listar_planilhas_drive, baixar_planilha_como_df
from pdf_helper import gerar_pdf


class JuntadorPlanilhasApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Juntar Planilhas Excel + PDF")
        self.root.geometry("560x470")
        self.root.resizable(False, False)

        # Lista unificada: cada item é um dict {"origem": "local"|"drive", "id": ..., "nome": ..., "dados": ...}
        self.itens = []
        self.drive_service = None

        tk.Label(
            root,
            text="Consolidador de Planilhas Excel",
            font=("Arial", 14, "bold")
        ).pack(pady=10)

        # Botões para adicionar de origens diferentes
        frame_origens = tk.Frame(root)
        frame_origens.pack(pady=5)

        self.btn_local = tk.Button(
            frame_origens,
            text="Adicionar do Computador",
            command=self.adicionar_locais,
            width=24,
            height=2
        )
        self.btn_local.pack(side=tk.LEFT, padx=6)

        self.btn_drive = tk.Button(
            frame_origens,
            text="Conectar ao Google Drive",
            command=self.adicionar_do_drive,
            width=24,
            height=2
        )
        self.btn_drive.pack(side=tk.LEFT, padx=6)

        # Área da lista de arquivos com barra de rolagem
        frame_lista = tk.Frame(root)
        frame_lista.pack(pady=10, padx=20, fill=tk.BOTH, expand=True)

        scrollbar = tk.Scrollbar(frame_lista)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.listbox = tk.Listbox(
            frame_lista,
            selectmode=tk.EXTENDED,
            yscrollcommand=scrollbar.set,
            height=9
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
            text="Juntar e Gerar Excel + PDF",
            command=self.iniciar_processamento,
            width=36,
            height=2,
            state=tk.DISABLED
        )
        self.btn_processar.pack(pady=8)

    def _atualizar_interface_lista(self):
        qtd = len(self.itens)
        if qtd > 0:
            self.lbl_status.config(text=f"{qtd} planilha(s) na lista.", fg="blue")
            self.btn_processar.config(state=tk.NORMAL)
            self.btn_remover.config(state=tk.NORMAL)
            self.btn_limpar.config(state=tk.NORMAL)
        else:
            self.lbl_status.config(text="Nenhuma planilha selecionada.", fg="gray")
            self.btn_processar.config(state=tk.DISABLED)
            self.btn_remover.config(state=tk.DISABLED)
            self.btn_limpar.config(state=tk.DISABLED)

    def _definir_estado_controles(self, estado):
        self.btn_local.config(state=estado)
        self.btn_drive.config(state=estado)
        self.btn_remover.config(state=estado)
        self.btn_limpar.config(state=estado)
        self.btn_processar.config(state=estado)

    def _ja_existe(self, origem, identificador):
        return any(
            item["origem"] == origem and item["id"] == identificador
            for item in self.itens
        )

    def adicionar_locais(self):
        arquivos = filedialog.askopenfilenames(
            title="Selecione as planilhas Excel",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
        )
        if not arquivos:
            return

        adicionados = 0
        for arq in arquivos:
            if not self._ja_existe("local", arq):
                nome = os.path.basename(arq)
                self.itens.append({
                    "origem": "local",
                    "id": arq,
                    "nome": nome,
                    "dados": arq
                })
                self.listbox.insert(tk.END, f"[PC] {nome}")
                adicionados += 1

        self._atualizar_interface_lista()

        if adicionados < len(arquivos):
            messagebox.showinfo(
                "Aviso",
                f"{len(arquivos) - adicionados} arquivo(s) já estava(m) na lista e foi(ram) ignorado(s)."
            )

    def adicionar_do_drive(self):
        nome_pasta = simpledialog.askstring(
            "Pasta do Google Drive",
            "Digite o nome exato da pasta no Drive\n(ou deixe em branco para buscar todas):",
            parent=self.root
        )
        if nome_pasta is None:
            return

        nome_pasta = nome_pasta.strip() or None
        self._definir_estado_controles(tk.DISABLED)
        self.lbl_status.config(text="Conectando ao Google Drive...", fg="orange")

        thread = threading.Thread(
            target=self._buscar_drive_thread,
            args=(nome_pasta,),
            daemon=True
        )
        thread.start()

    def _buscar_drive_thread(self, nome_pasta):
        try:
            service = self.drive_service or autenticar_drive()
            arquivos = listar_planilhas_drive(service, nome_pasta)

            if not arquivos:
                self.root.after(
                    0,
                    lambda: self._apos_erro_drive("Nenhuma planilha encontrada nessa pasta.")
                )
                return

            self.drive_service = service
            self.root.after(0, lambda: self._apos_sucesso_drive(arquivos))
        except Exception as erro:
            self.root.after(0, lambda e=erro: self._apos_erro_drive(str(e)))

    def _apos_sucesso_drive(self, arquivos):
        adicionados = 0
        for arq in arquivos:
            if not self._ja_existe("drive", arq["id"]):
                self.itens.append({
                    "origem": "drive",
                    "id": arq["id"],
                    "nome": arq["name"],
                    "dados": arq
                })
                self.listbox.insert(tk.END, f"[Drive] {arq['name']}")
                adicionados += 1

        self.btn_local.config(state=tk.NORMAL)
        self.btn_drive.config(state=tk.NORMAL)
        self._atualizar_interface_lista()

        if adicionados < len(arquivos):
            messagebox.showinfo(
                "Google Drive",
                f"{adicionados} adicionada(s). {len(arquivos) - adicionados} já estava(m) na lista."
            )

    def _apos_erro_drive(self, mensagem):
        self.btn_local.config(state=tk.NORMAL)
        self.btn_drive.config(state=tk.NORMAL)
        self._atualizar_interface_lista()
        self.lbl_status.config(text="Erro ao conectar ao Drive.", fg="red")
        messagebox.showerror("Google Drive", mensagem)

    def remover_selecionadas(self):
        indices = self.listbox.curselection()
        if not indices:
            messagebox.showwarning("Atenção", "Clique em pelo menos uma planilha na lista para remover.")
            return

        for idx in reversed(indices):
            self.listbox.delete(idx)
            del self.itens[idx]

        self._atualizar_interface_lista()

    def limpar_lista(self):
        self.listbox.delete(0, tk.END)
        self.itens.clear()
        self._atualizar_interface_lista()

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
            total = len(self.itens)

            for i, item in enumerate(self.itens, start=1):
                if item["origem"] == "local":
                    df = pd.read_excel(item["dados"])
                else:
                    df = baixar_planilha_como_df(self.drive_service, item["dados"])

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
        self.btn_local.config(state=tk.NORMAL)
        self.btn_drive.config(state=tk.NORMAL)
        self._atualizar_interface_lista()
        self.lbl_status.config(text="Concluído com sucesso!", fg="green")
        messagebox.showinfo(
            "Sucesso",
            f"Arquivos gerados com sucesso!\n\nExcel: {caminho_excel}\nPDF: {caminho_pdf}"
        )

    def finalizar_erro(self, erro):
        self.btn_local.config(state=tk.NORMAL)
        self.btn_drive.config(state=tk.NORMAL)
        self._atualizar_interface_lista()
        self.lbl_status.config(text="Erro ao processar.", fg="red")
        messagebox.showerror("Erro", f"Ocorreu um problema:\n{erro}")


if __name__ == "__main__":
    root = tk.Tk()
    app = JuntadorPlanilhasApp(root)
    root.mainloop()
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd

from driver_linker import autenticar_drive, listar_conteudo_pasta, baixar_planilha_como_df
from pdf_helper import gerar_pdf


def ler_arquivo_local(caminho):
    """Lê arquivos Excel (.xlsx, .xls) ou XML do computador."""
    if caminho.lower().endswith(".xml"):
        return pd.read_xml(caminho)
    return pd.read_excel(caminho)


class JuntadorPlanilhasApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Juntar Planilhas Excel / XML + PDF")
        self.root.geometry("560x470")
        self.root.resizable(False, False)

        # Lista unificada: {"origem": "local"|"drive", "id": ..., "nome": ..., "dados": ...}
        self.itens = []
        self.drive_service = None

        tk.Label(
            root,
            text="Consolidador de Planilhas / XML",
            font=("Arial", 14, "bold")
        ).pack(pady=10)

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
            text="Navegar no Google Drive",
            command=self.abrir_navegador_drive,
            width=24,
            height=2
        )
        self.btn_drive.pack(side=tk.LEFT, padx=6)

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

        frame_botoes_lista = tk.Frame(root)
        frame_botoes_lista.pack(pady=5)

        self.btn_remover = tk.Button(
            frame_botoes_lista,
            text="Remover selecionado(s)",
            command=self.remover_selecionados,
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
            text="Nenhum arquivo selecionado.",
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
            self.lbl_status.config(text=f"{qtd} arquivo(s) na lista.", fg="blue")
            self.btn_processar.config(state=tk.NORMAL)
            self.btn_remover.config(state=tk.NORMAL)
            self.btn_limpar.config(state=tk.NORMAL)
        else:
            self.lbl_status.config(text="Nenhum arquivo selecionado.", fg="gray")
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
            title="Selecione as planilhas Excel ou XML",
            filetypes=[("Planilhas e XML", "*.xlsx *.xls *.xml"), ("Todos os arquivos", "*.*")]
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

    def abrir_navegador_drive(self):
        self._definir_estado_controles(tk.DISABLED)
        self.lbl_status.config(text="Conectando ao Google Drive...", fg="orange")

        def autenticar_thread():
            try:
                service = self.drive_service or autenticar_drive()
                self.drive_service = service
                self.root.after(0, self._iniciar_janela_navegador)
            except Exception as erro:
                self.root.after(0, lambda e=erro: self._apos_erro_drive(str(e)))

        threading.Thread(target=autenticar_thread, daemon=True).start()

    def _iniciar_janela_navegador(self):
        self.btn_local.config(state=tk.NORMAL)
        self.btn_drive.config(state=tk.NORMAL)
        self._atualizar_interface_lista()

        janela = tk.Toplevel(self.root)
        janela.title("Navegar no Google Drive")
        janela.geometry("560x470")
        janela.grab_set()

        # Pilha de histórico de pastas: lista de tuplas (id, nome)
        historico = [("root", "Meu Drive")]
        itens_visiveis = []  # {"tipo": "pasta"|"arquivo", "dados": dict}
        pastas_atuais = []
        arquivos_atuais = []

        # Barra superior com botão Voltar e caminho atual
        frame_topo = tk.Frame(janela)
        frame_topo.pack(fill=tk.X, padx=10, pady=(10, 5))

        btn_voltar = tk.Button(frame_topo, text="← Voltar", width=10, state=tk.DISABLED)
        btn_voltar.pack(side=tk.LEFT)

        lbl_caminho = tk.Label(
            frame_topo,
            text="Meu Drive",
            font=("Arial", 10, "bold"),
            anchor="w"
        )
        lbl_caminho.pack(side=tk.LEFT, padx=10, fill=tk.X, expand=True)

        # Campo de busca dentro da pasta atual
        frame_busca = tk.Frame(janela)
        frame_busca.pack(fill=tk.X, padx=10, pady=4)

        tk.Label(frame_busca, text="Buscar nesta pasta:").pack(side=tk.LEFT)
        var_busca = tk.StringVar()
        entry_busca = tk.Entry(frame_busca, textvariable=var_busca)
        entry_busca.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        tk.Label(
            janela,
            text="Dica: duplo clique em uma [Pasta] para entrar. Use Ctrl/Shift para selecionar vários arquivos.",
            fg="gray",
            font=("Arial", 8)
        ).pack(anchor="w", padx=10)

        # Lista de pastas e arquivos
        frame_lista = tk.Frame(janela)
        frame_lista.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        scrollbar = tk.Scrollbar(frame_lista)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        listbox_drive = tk.Listbox(
            frame_lista,
            selectmode=tk.EXTENDED,
            yscrollcommand=scrollbar.set
        )
        listbox_drive.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=listbox_drive.yview)

        lbl_info_pasta = tk.Label(janela, text="", fg="orange")
        lbl_info_pasta.pack(pady=2)

        def obter_icone(arquivo):
            nome = arquivo["name"].lower()
            mime = arquivo.get("mimeType", "")
            if nome.endswith(".xml") or mime in ("text/xml", "application/xml"):
                return "📄"
            return "📊"

        def renderizar_lista(*_):
            termo = var_busca.get().lower().strip()
            listbox_drive.delete(0, tk.END)
            itens_visiveis.clear()

            for p in pastas_atuais:
                if termo in p["name"].lower():
                    itens_visiveis.append({"tipo": "pasta", "dados": p})
                    listbox_drive.insert(tk.END, f"📁  {p['name']}")
                    idx = listbox_drive.size() - 1
                    listbox_drive.itemconfig(idx, fg="#1a5fb4")

            for a in arquivos_atuais:
                if termo in a["name"].lower():
                    icone = obter_icone(a)
                    itens_visiveis.append({"tipo": "arquivo", "dados": a})
                    listbox_drive.insert(tk.END, f"{icone}  {a['name']}")
                    idx = listbox_drive.size() - 1
                    listbox_drive.itemconfig(idx, fg="#2e3436")

        def carregar_pasta(pasta_id):
            lbl_info_pasta.config(text="Carregando conteúdo da pasta...", fg="orange")
            listbox_drive.delete(0, tk.END)
            btn_voltar.config(state=tk.DISABLED)

            def worker():
                try:
                    pastas, arquivos = listar_conteudo_pasta(self.drive_service, pasta_id)
                    janela.after(0, lambda: ao_carregar(pastas, arquivos))
                except Exception as e:
                    janela.after(0, lambda err=e: ao_erro(err))

            threading.Thread(target=worker, daemon=True).start()

        def ao_carregar(pastas, arquivos):
            nonlocal pastas_atuais, arquivos_atuais
            pastas_atuais = pastas
            arquivos_atuais = arquivos
            var_busca.set("")
            lbl_caminho.config(text=" / ".join(nome for _, nome in historico))
            btn_voltar.config(state=tk.NORMAL if len(historico) > 1 else tk.DISABLED)
            lbl_info_pasta.config(
                text=f"{len(pastas)} pasta(s) e {len(arquivos)} arquivo(s) encontrados.",
                fg="gray"
            )
            renderizar_lista()

        def ao_erro(err):
            lbl_info_pasta.config(text="Erro ao carregar pasta.", fg="red")
            btn_voltar.config(state=tk.NORMAL if len(historico) > 1 else tk.DISABLED)
            messagebox.showerror("Google Drive", f"Erro ao abrir pasta:\n{err}", parent=janela)

        def ao_duplo_clique(_event):
            indices = listbox_drive.curselection()
            if not indices:
                return
            item = itens_visiveis[indices[0]]
            if item["tipo"] == "pasta":
                pasta = item["dados"]
                historico.append((pasta["id"], pasta["name"]))
                carregar_pasta(pasta["id"])

        def voltar_pasta():
            if len(historico) > 1:
                historico.pop()
                carregar_pasta(historico[-1][0])

        def selecionar_todos_arquivos():
            listbox_drive.selection_clear(0, tk.END)
            for idx, item in enumerate(itens_visiveis):
                if item["tipo"] == "arquivo":
                    listbox_drive.selection_set(idx)

        def confirmar_selecao():
            indices = listbox_drive.curselection()
            arquivos_escolhidos = [
                itens_visiveis[idx]["dados"]
                for idx in indices
                if itens_visiveis[idx]["tipo"] == "arquivo"
            ]
            if not arquivos_escolhidos:
                messagebox.showwarning(
                    "Atenção",
                    "Selecione pelo menos um arquivo (não uma pasta).",
                    parent=janela
                )
                return

            pasta_atual_nome = historico[-1][1]
            adicionados = 0
            for arq in arquivos_escolhidos:
                if not self._ja_existe("drive", arq["id"]):
                    self.itens.append({
                        "origem": "drive",
                        "id": arq["id"],
                        "nome": arq["name"],
                        "dados": arq
                    })
                    self.listbox.insert(tk.END, f"[Drive: {pasta_atual_nome}] {arq['name']}")
                    adicionados += 1

            self._atualizar_interface_lista()
            if adicionados > 0:
                lbl_info_pasta.config(
                    text=f"{adicionados} arquivo(s) adicionado(s) à lista principal!",
                    fg="green"
                )
            else:
                lbl_info_pasta.config(
                    text="Os arquivos selecionados já estavam na lista.",
                    fg="blue"
                )

        btn_voltar.config(command=voltar_pasta)
        listbox_drive.bind("<Double-Button-1>", ao_duplo_clique)

        # Botões inferiores
        frame_botoes = tk.Frame(janela)
        frame_botoes.pack(pady=10)

        tk.Button(
            frame_botoes,
            text="Selecionar todos da pasta",
            command=selecionar_todos_arquivos,
            width=22
        ).pack(side=tk.LEFT, padx=4)

        tk.Button(
            frame_botoes,
            text="Adicionar selecionados",
            command=confirmar_selecao,
            width=20
        ).pack(side=tk.LEFT, padx=4)

        tk.Button(
            frame_botoes,
            text="Concluir",
            command=janela.destroy,
            width=10
        ).pack(side=tk.LEFT, padx=4)

        # Carrega a raiz do Drive ao abrir
        carregar_pasta("root")

    def _apos_erro_drive(self, mensagem):
        self.btn_local.config(state=tk.NORMAL)
        self.btn_drive.config(state=tk.NORMAL)
        self._atualizar_interface_lista()
        self.lbl_status.config(text="Erro ao conectar ao Drive.", fg="red")
        messagebox.showerror("Google Drive", mensagem)

    def remover_selecionados(self):
        indices = self.listbox.curselection()
        if not indices:
            messagebox.showwarning("Atenção", "Clique em pelo menos um arquivo na lista para remover.")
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
                    df = ler_arquivo_local(item["dados"])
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
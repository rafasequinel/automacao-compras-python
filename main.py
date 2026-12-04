import ctypes
import json
import os
import shutil
import sqlite3
import sys
import webbrowser
from contextlib import closing
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk

# --- SUPORTE A RESOLUÇÃO (DPI) ---
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# Importação do gerador de PDF
try:
    from gerador_pdf import gerar_relatorio_compras
except ImportError:
    pass

# --- TEMA CLARO ---
# A paleta fica centralizada; os destaques verde/vermelho do comparativo
# continuam definidos no próprio comparativo, com suas cores originais.
CORES = {
    "fundo": "#F2F0EB",
    "painel": "#F7F6F2",
    "card": "#FFFFFF",
    "borda": "#C3BEB1",
    "aba_hover": "#D5D0C4",
    "texto": "#211F1E",
    "texto_secundario": "#5E5145",
    "primaria": "#484C40",
    "primaria_hover": "#5E5145",
    "secundaria": "#858063",
    "secundaria_hover": "#6F6A52",
    "texto_botao": "#FFFFFF",
    "perigo": "#A84A43",
    "perigo_hover": "#873A35",
    "desabilitado": "#777165",
}


def aplicar_tema_institucional():
    """Aplica o tema antes da criação da janela, sem arquivo extra de tema."""
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    estilos = {
        "CTk": {"fg_color": CORES["fundo"]},
        "CTkToplevel": {"fg_color": CORES["fundo"]},
        "CTkFrame": {
            "fg_color": CORES["card"],
            "top_fg_color": CORES["painel"],
            "border_color": CORES["borda"],
        },
        "CTkLabel": {"text_color": CORES["texto"]},
        "CTkButton": {
            "fg_color": CORES["primaria"],
            "hover_color": CORES["primaria_hover"],
            "border_color": CORES["borda"],
            "text_color": CORES["texto_botao"],
            "text_color_disabled": CORES["borda"],
        },
        "CTkEntry": {
            "fg_color": CORES["card"],
            "border_color": CORES["borda"],
            "text_color": CORES["texto"],
            "placeholder_text_color": CORES["texto_secundario"],
        },
        "CTkOptionMenu": {
            "fg_color": CORES["primaria"],
            "button_color": CORES["primaria"],
            "button_hover_color": CORES["primaria_hover"],
            "text_color": CORES["texto_botao"],
            "text_color_disabled": CORES["borda"],
        },
        "DropdownMenu": {
            "fg_color": CORES["card"],
            "hover_color": CORES["borda"],
            "text_color": CORES["texto"],
        },
        "CTkCheckBox": {
            "fg_color": CORES["primaria"],
            "border_color": CORES["secundaria"],
            "hover_color": CORES["secundaria"],
            "checkmark_color": CORES["texto_botao"],
            "text_color": CORES["texto"],
            "text_color_disabled": CORES["desabilitado"],
        },
        "CTkScrollbar": {
            "button_color": CORES["secundaria"],
            "button_hover_color": CORES["primaria"],
        },
        # Abas claras; a classe AbasInstitucionais ajusta o texto da aba ativa.
        "CTkSegmentedButton": {
            "fg_color": CORES["borda"],
            "selected_color": CORES["primaria"],
            "selected_hover_color": CORES["primaria"],
            "unselected_color": CORES["borda"],
            "unselected_hover_color": CORES["aba_hover"],
            "text_color": CORES["texto_botao"],
            "text_color_disabled": CORES["borda"],
        },
        "CTkScrollableFrame": {"label_fg_color": CORES["borda"]},
    }
    for widget, estilo in estilos.items():
        ctk.ThemeManager.theme[widget].update(estilo)


class EntradaTema(ctk.CTkEntry):
    """Campo claro com borda oliva ao receber foco."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.bind(
            "<FocusIn>",
            lambda event: self.configure(border_color=CORES["secundaria"]),
            add="+",
        )
        self.bind(
            "<FocusOut>",
            lambda event: self.configure(border_color=CORES["borda"]),
            add="+",
        )


class AbasInstitucionais(ctk.CTkTabview):
    """Mantém texto escuro nas abas bege e branco na aba oliva selecionada."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, command=self._atualizar_cores, **kwargs)

    def _atualizar_cores(self):
        selecionada = self.get()
        # CustomTkinter 5.2.2 usa uma única cor de texto no segmented button.
        # O acesso interno fica isolado aqui para colorir cada botão de aba.
        for nome, botao in self._segmented_button._buttons_dict.items():
            botao.configure(
                text_color=CORES["texto_botao"] if nome == selecionada else CORES["texto"]
            )

    def insert(self, index, name):
        aba = super().insert(index, name)
        self._atualizar_cores()
        return aba

    def set(self, name):
        super().set(name)
        self._atualizar_cores()


class SistemaGestaoCompras(ctk.CTk):
    def __init__(self):
        aplicar_tema_institucional()
        super().__init__()

        if not os.path.exists("referencias_compras"):
            os.makedirs("referencias_compras")

        self.inicializar_banco()
        self.id_cotacao_atual = self.obter_proximo_id()

        self.title("Gestão de Compras")
        self.geometry("1100x750")
        self.after(0, lambda: self.state("zoomed"))

        # --- ESTILO PARA A TREEVIEW (HISTÓRICO) ---
        style = ttk.Style()
        style.theme_use("default")
        style.configure(
            "Treeview",
            background=CORES["card"],
            foreground=CORES["texto"],
            fieldbackground=CORES["card"],
            bordercolor=CORES["borda"],
            borderwidth=1,
            rowheight=28,
        )
        style.map(
            "Treeview",
            background=[("selected", CORES["primaria"])],
            foreground=[("selected", CORES["texto_botao"])],
        )
        style.configure(
            "Treeview.Heading",
            background=CORES["primaria"],
            foreground=CORES["texto_botao"],
            relief="flat",
        )
        style.map(
            "Treeview.Heading",
            background=[("active", CORES["primaria_hover"])],
            foreground=[("active", CORES["texto_botao"])],
        )

        # Variáveis de Controle
        self.itens = []
        self.itens_solicitacao = []
        self.vencedor_da_vez = "N/A"
        self.resultados_cache = None
        self.checks_motivos = {}
        self.caminho_foto_temp = ""
        self.janela_detalhes = None
        self.conteudo_detalhes = None
        self.janela_fornecedor = None
        self.conteudo_fornecedor = None

        # "pagamentos" guarda uma lista de condições por fornecedor.
        # "ent_pagamento" continua existindo como campo de inclusão para manter
        # o restante da estrutura do programa simples e compatível.
        self.fornecedores = {
            "A": {
                "nome": "",
                "precos": [],
                "observacoes": [],
                "pagamentos": [],
                "ent_nome": None,
                "ent_pagamento": None,
                "frame_pagamentos": None,
                "frame_itens": None,
            },
            "B": {
                "nome": "",
                "precos": [],
                "observacoes": [],
                "pagamentos": [],
                "ent_nome": None,
                "ent_pagamento": None,
                "frame_pagamentos": None,
                "frame_itens": None,
            },
            "C": {
                "nome": "",
                "precos": [],
                "observacoes": [],
                "pagamentos": [],
                "ent_nome": None,
                "ent_pagamento": None,
                "frame_pagamentos": None,
                "frame_itens": None,
            },
        }

        self.tabview = AbasInstitucionais(self, fg_color=CORES["painel"])
        self.tabview.pack(padx=20, pady=(12, 32), fill="both", expand=True)

        self.tab_solicitacoes = self.tabview.add("Solicitações Internas")
        self.tab_itens = self.tabview.add("Cadastro de Itens")
        self.tab_forn_a = self.tabview.add("Fornecedor A")
        self.tab_forn_b = self.tabview.add("Fornecedor B")
        self.tab_forn_c = self.tabview.add("Fornecedor C")
        self.tab_resumo = self.tabview.add("Comparativo Final")
        self.tab_historico = self.tabview.add("Histórico/Editar")

        self.setup_aba_solicitacoes()
        self.setup_aba_itens()
        self.setup_aba_fornecedor(self.tab_forn_a, "A")
        self.setup_aba_fornecedor(self.tab_forn_b, "B")
        self.setup_aba_fornecedor(self.tab_forn_c, "C")
        self.setup_aba_resultado()
        self.setup_aba_historico()

        # Rodapé
        footer = ctk.CTkFrame(self, fg_color="transparent", height=30)
        footer.place(relx=0.5, rely=1.0, anchor="s", relwidth=1.0)
        ctk.CTkLabel(
            footer,
            text="Desenvolvido por Rafael Sequinel Correa",
            font=("Arial", 11),
            text_color=CORES["texto_secundario"],
        ).pack(side="left", padx=20)
        ctk.CTkLabel(
            footer,
            text="® Sistema Original",
            font=("Arial", 10, "bold"),
            text_color=CORES["texto_secundario"],
        ).pack(side="right", padx=20)

    def inicializar_banco(self):
        conn = sqlite3.connect("dados_compras.db")
        cursor = conn.cursor()
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS historico_cotacoes (
                id INTEGER PRIMARY KEY AUTOINCREMENT, data_hora TEXT, nome_projeto TEXT,
                forn_a TEXT, forn_b TEXT, forn_c TEXT, total_a REAL, total_b REAL, total_c REAL, 
                vencedor TEXT, json_dados TEXT, motivos TEXT)"""
        )
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS solicitacoes_compras (
                id INTEGER PRIMARY KEY AUTOINCREMENT, data TEXT, dados_json TEXT, status TEXT)"""
        )

        try:
            cursor.execute("SELECT dados_json FROM solicitacoes_compras LIMIT 1")
        except sqlite3.OperationalError:
            try:
                cursor.execute("ALTER TABLE solicitacoes_compras ADD COLUMN dados_json TEXT")
            except Exception:
                pass
        conn.commit()
        conn.close()

    def obter_proximo_id(self):
        try:
            with closing(sqlite3.connect("dados_compras.db")) as conn:
                ultimo_id = conn.execute("SELECT MAX(id) FROM historico_cotacoes").fetchone()[0] or 0
                sequencia = conn.execute(
                    "SELECT seq FROM sqlite_sequence WHERE name=?", ("historico_cotacoes",)
                ).fetchone()
            # Não reutiliza o número de uma cotação que foi deletada.
            return max(ultimo_id, sequencia[0] if sequencia else 0) + 1
        except Exception:
            return 1

    def formatar_real(self, valor):
        try:
            return f"R$ {float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        except Exception:
            return "R$ 0,00"

    # --- ABA 1: SOLICITAÇÕES ---
    def setup_aba_solicitacoes(self):
        header = ctk.CTkFrame(self.tab_solicitacoes, fg_color="transparent")
        header.pack(fill="x", padx=20, pady=10)
        ctk.CTkLabel(
            header,
            text="SOLICITAÇÃO DE COMPRA",
            font=("Arial", 18, "bold"),
            text_color=CORES["primaria"],
        ).pack(side="left")
        ctk.CTkButton(
            header,
            text="Limpar Lista",
            width=100,
            fg_color=CORES["perigo"],
            hover_color=CORES["perigo_hover"],
            command=self.limpar_aba_solicitacao,
        ).pack(side="right")

        input_frame = ctk.CTkFrame(self.tab_solicitacoes, border_width=1)
        input_frame.pack(fill="x", padx=20, pady=10)
        self.solic_desc = EntradaTema(
            input_frame, width=350, placeholder_text="Descrição do item solicitado"
        )
        self.solic_desc.grid(row=0, column=0, padx=10, pady=10)
        self.solic_qtd = EntradaTema(input_frame, width=80, placeholder_text="Qtd")
        self.solic_qtd.grid(row=0, column=1, padx=10)
        self.solic_uom = ctk.CTkOptionMenu(
            input_frame, values=["UN", "KG", "M", "M²", "PC"], width=90
        )
        self.solic_uom.grid(row=0, column=2, padx=10)
        self.solic_link_in = EntradaTema(
            input_frame, width=350, placeholder_text="Link de referência (URL)"
        )
        self.solic_link_in.grid(row=1, column=0, padx=10, pady=5)
        self.btn_foto_solic = ctk.CTkButton(
            input_frame,
            text="Anexar Foto",
            width=180,
            fg_color=CORES["secundaria"],
            hover_color=CORES["secundaria_hover"],
            command=self.anexar_foto_solic,
        )
        self.btn_foto_solic.grid(row=1, column=1, columnspan=2, padx=10)
        ctk.CTkButton(
            input_frame,
            text="Adicionar Item",
            fg_color=CORES["primaria"],
            command=self.adicionar_item_solicitacao,
        ).grid(row=0, column=3, rowspan=2, padx=20)

        self.scroll_solic = ctk.CTkScrollableFrame(
            self.tab_solicitacoes, label_text="Itens na Solicitação Atual"
        )
        self.scroll_solic.pack(fill="both", expand=True, padx=20, pady=10)
        ctk.CTkButton(
            self.tab_solicitacoes,
            text="ENVIAR SOLICITAÇÃO COMPLETA",
            fg_color=CORES["primaria"],
            height=40,
            command=self.salvar_solicitacao_bd,
        ).pack(pady=10)

    def anexar_foto_solic(self):
        path = filedialog.askopenfilename()
        if path:
            self.caminho_foto_temp = path
            self.btn_foto_solic.configure(
                text="✅ Foto OK",
                fg_color=CORES["primaria"],
                hover_color=CORES["primaria_hover"],
            )

    def adicionar_item_solicitacao(self):
        desc = self.solic_desc.get()
        qtd = self.solic_qtd.get()
        uom = self.solic_uom.get()
        link = self.solic_link_in.get()
        foto = self.caminho_foto_temp
        if not desc or not qtd:
            return
        foto_final = ""
        if foto:
            ext = os.path.splitext(foto)[1]
            nome_img = f"ref_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}{ext}"
            foto_final = os.path.join("referencias_compras", nome_img)
            shutil.copy(foto, foto_final)

        item = {"desc": desc, "qtd": qtd, "uom": uom, "link": link, "foto": foto_final}
        self.itens_solicitacao.append(item)
        row = ctk.CTkFrame(self.scroll_solic, fg_color="transparent")
        row.pack(fill="x", pady=2)
        ctk.CTkLabel(row, text=f"• {desc} ({qtd} {uom})", anchor="w").pack(
            side="left", padx=10, expand=True, fill="x"
        )
        if link:
            ctk.CTkButton(
                row,
                text="Link",
                width=50,
                height=20,
                fg_color=CORES["secundaria"],
                hover_color=CORES["secundaria_hover"],
                command=lambda l=link: webbrowser.open(l),
            ).pack(side="left", padx=2)
        if foto_final:
            ctk.CTkButton(
                row,
                text="Foto",
                width=50,
                height=20,
                fg_color=CORES["secundaria"],
                hover_color=CORES["secundaria_hover"],
                command=lambda f=foto_final: os.startfile(f),
            ).pack(side="left", padx=2)
        ctk.CTkButton(
            row,
            text="X",
            width=30,
            height=20,
            fg_color=CORES["perigo"],
            hover_color=CORES["perigo_hover"],
            command=lambda r=row, i=item: self.remover_item_solic(r, i),
        ).pack(side="right", padx=5)
        self.solic_desc.delete(0, "end")
        self.solic_qtd.delete(0, "end")
        self.solic_link_in.delete(0, "end")
        self.caminho_foto_temp = ""
        self.btn_foto_solic.configure(
            text="Anexar Foto",
            fg_color=CORES["secundaria"],
            hover_color=CORES["secundaria_hover"],
        )

    def remover_item_solic(self, frame, item):
        if item in self.itens_solicitacao:
            self.itens_solicitacao.remove(item)
        frame.destroy()

    def limpar_aba_solicitacao(self):
        self.itens_solicitacao = []
        for w in self.scroll_solic.winfo_children():
            w.destroy()

    def salvar_solicitacao_bd(self):
        if not self.itens_solicitacao:
            return
        conn = sqlite3.connect("dados_compras.db")
        conn.execute(
            "INSERT INTO solicitacoes_compras (data, dados_json, status) VALUES (?,?,?)",
            (
                datetime.now().strftime("%d/%m/%Y %H:%M"),
                json.dumps(self.itens_solicitacao),
                "Pendente",
            ),
        )
        conn.commit()
        conn.close()
        messagebox.showinfo("Sucesso", "Solicitação enviada!")
        self.limpar_aba_solicitacao()
        self.atualizar_combo_solicitacoes()

    # --- ABA 2: CADASTRO ---
    def setup_aba_itens(self):
        # Cabeçalho da cotação mais compacto para priorizar a lista de itens.
        header = ctk.CTkFrame(self.tab_itens, fg_color="transparent")
        header.pack(fill="x", padx=20, pady=(6, 4))
        self.lbl_id_topo = ctk.CTkLabel(
            header,
            text=f"Cotação: #{self.id_cotacao_atual:03d}",
            font=("Arial", 17, "bold"),
            text_color=CORES["primaria"],
        )
        self.lbl_id_topo.pack(side="left")
        self.ent_nome_cotacao = EntradaTema(header, placeholder_text="Nome da Cotação", width=350)
        self.ent_nome_cotacao.pack(side="left", padx=(22, 10))
        ctk.CTkButton(
            header,
            text="+ Nova Cotação",
            width=120,
            fg_color=CORES["primaria"],
            command=self.nova_cotacao,
        ).pack(side="right", padx=10)

        import_f = ctk.CTkFrame(self.tab_itens, fg_color=CORES["card"], border_width=1)
        import_f.pack(fill="x", padx=20, pady=(3, 4))
        ctk.CTkLabel(import_f, text="Importar Solicitação:", font=("Arial", 11, "bold")).pack(
            side="left", padx=10
        )
        self.combo_solic = ctk.CTkOptionMenu(import_f, values=["Nenhuma pendência"], width=400)
        self.combo_solic.pack(side="left", padx=10, pady=4)
        ctk.CTkButton(
            import_f, text="Carregar Itens", width=100, command=self.importar_solicitacao
        ).pack(side="left")
        self.atualizar_combo_solicitacoes()

        input_frame = ctk.CTkFrame(self.tab_itens, border_width=1)
        input_frame.pack(fill="x", padx=20, pady=(5, 5))
        self.ent_desc = EntradaTema(input_frame, width=350, placeholder_text="Descrição do Item")
        self.ent_desc.grid(row=0, column=0, padx=10, pady=10)
        self.ent_qtd = EntradaTema(input_frame, width=80, placeholder_text="Qtd")
        self.ent_qtd.grid(row=0, column=1, padx=10)
        self.opt_uom = ctk.CTkOptionMenu(
            input_frame, values=["UN", "KG", "M", "M²", "PC"], width=90
        )
        self.opt_uom.grid(row=0, column=2, padx=10)
        ctk.CTkButton(
            input_frame,
            text="Adicionar Item",
            fg_color=CORES["primaria"],
            command=self.adicionar_item,
        ).grid(row=0, column=3, padx=20)

        self.scroll_itens = ctk.CTkScrollableFrame(
            self.tab_itens, label_text="Lista de Itens da Cotação"
        )
        self.scroll_itens.pack(fill="both", expand=True, padx=20, pady=(5, 8))

    def atualizar_combo_solicitacoes(self):
        try:
            conn = sqlite3.connect("dados_compras.db")
            res = conn.execute(
                "SELECT id, data FROM solicitacoes_compras WHERE status='Pendente'"
            ).fetchall()
            conn.close()
            if res:
                listagem = [f"ID: {r[0]} - Data: {r[1]}" for r in res]
                self.combo_solic.configure(values=listagem)
                self.combo_solic.set(listagem[0])
            else:
                self.combo_solic.configure(values=["Nenhuma pendência"])
                self.combo_solic.set("Nenhuma pendência")
        except Exception:
            pass

    def importar_solicitacao(self):
        selecao = self.combo_solic.get()
        if "ID:" not in selecao:
            return
        try:
            id_solic = selecao.split(" - ")[0].replace("ID: ", "").strip()
            conn = sqlite3.connect("dados_compras.db")
            res = conn.execute(
                "SELECT dados_json FROM solicitacoes_compras WHERE id=?", (id_solic,)
            ).fetchone()
            if res:
                conn.execute(
                    "UPDATE solicitacoes_compras SET status='Em Processo' WHERE id=?", (id_solic,)
                )
                conn.commit()
                conn.close()
                itens_imp = json.loads(res[0])
                self.limpar_aba_solicitacao()
                for it in itens_imp:
                    self.ent_desc.delete(0, "end")
                    self.ent_desc.insert(0, it["desc"])
                    self.ent_qtd.delete(0, "end")
                    self.ent_qtd.insert(0, str(it["qtd"]))
                    self.opt_uom.set(it["uom"])
                    # Passando parâmetros nomeados para evitar erro de assinatura
                    self.adicionar_item(link=it.get("link", ""), foto=it.get("foto", ""))
                self.atualizar_combo_solicitacoes()
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao carregar: {e}")

    def adicionar_item(self, link="", foto=""):
        desc = self.ent_desc.get()
        qtd = self.ent_qtd.get()
        uom = self.opt_uom.get()
        if not desc or not qtd:
            return
        try:
            qtd_num = float(qtd.replace(",", "."))
            item_dict = {
                "desc": desc,
                "qtd": qtd_num,
                "uom": uom,
                "link": link,
                "foto": foto,
            }
            self.fechar_detalhes_item()
            self.itens.append(item_dict)
            row = ctk.CTkFrame(self.scroll_itens, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=f"• {desc} ({qtd_num} {uom})", anchor="w").pack(
                side="left", padx=10, expand=True, fill="x"
            )
            if link:
                ctk.CTkButton(
                    row,
                    text="Link",
                    width=50,
                    height=20,
                    fg_color=CORES["secundaria"],
                    hover_color=CORES["secundaria_hover"],
                    command=lambda l=link: webbrowser.open(l),
                ).pack(side="left", padx=2)
            if foto:
                ctk.CTkButton(
                    row,
                    text="Foto",
                    width=50,
                    height=20,
                    fg_color=CORES["secundaria"],
                    hover_color=CORES["secundaria_hover"],
                    command=lambda f=foto: os.startfile(f),
                ).pack(side="left", padx=2)
            ctk.CTkButton(
                row,
                text="X",
                width=30,
                height=20,
                fg_color=CORES["perigo"],
                hover_color=CORES["perigo_hover"],
                command=lambda f=row, i=item_dict: self.remover_item_individual(f, i),
            ).pack(side="right", padx=5)
            self.rebuild_fornecedores_ui()
            self.ent_desc.delete(0, "end")
            self.ent_qtd.delete(0, "end")
        except Exception:
            pass

    def remover_item_individual(self, frame, item_dict):
        self.fechar_detalhes_item()
        if item_dict in self.itens:
            idx = self.itens.index(item_dict)
            self.itens.remove(item_dict)
            for f in ["A", "B", "C"]:
                if idx < len(self.fornecedores[f]["precos"]):
                    self.fornecedores[f]["precos"].pop(idx)
                if idx < len(self.fornecedores[f]["observacoes"]):
                    self.fornecedores[f]["observacoes"].pop(idx)
        frame.destroy()
        self.rebuild_fornecedores_ui()

    def rebuild_fornecedores_ui(self):
        for f_id in ["A", "B", "C"]:
            f_frame = self.fornecedores[f_id]["frame_itens"]
            precos_atuais = [ent.get() for ent in self.fornecedores[f_id]["precos"]]
            observacoes_atuais = [ent.get() for ent in self.fornecedores[f_id]["observacoes"]]
            for w in f_frame.winfo_children():
                w.destroy()
            self.fornecedores[f_id]["precos"] = []
            self.fornecedores[f_id]["observacoes"] = []
            for i, it in enumerate(self.itens):
                row = i * 2 + 1
                ctk.CTkLabel(f_frame, text=it["desc"], width=250, anchor="w").grid(
                    row=row, column=0, padx=(50, 10), pady=10, sticky="w"
                )
                ctk.CTkLabel(f_frame, text=it["uom"], width=60).grid(row=row, column=1, padx=20)
                ctk.CTkLabel(f_frame, text=str(it["qtd"]), width=60).grid(row=row, column=2, padx=20)
                ent_p = EntradaTema(f_frame, width=120, placeholder_text="0,00")
                if i < len(precos_atuais):
                    ent_p.insert(0, precos_atuais[i])
                ent_p.grid(row=row, column=3, padx=20)
                self.fornecedores[f_id]["precos"].append(ent_p)
                obs_frame = ctk.CTkFrame(f_frame, fg_color="transparent")
                obs_frame.grid(
                    row=row + 1, column=0, columnspan=4, sticky="ew", padx=(50, 20), pady=(0, 10)
                )
                ctk.CTkLabel(
                    obs_frame,
                    text="Modelo / diferenças:",
                    font=("Arial", 11),
                    text_color=CORES["texto_secundario"],
                ).pack(side="left", padx=(0, 10))
                ent_obs = EntradaTema(
                    obs_frame,
                    placeholder_text="Ex.: Modelo X, capacidade 30 kg, precisão 5 g, com bateria",
                )
                if i < len(observacoes_atuais):
                    ent_obs.insert(0, observacoes_atuais[i])
                ent_obs.pack(side="left", fill="x", expand=True)
                self.fornecedores[f_id]["observacoes"].append(ent_obs)

    def normalizar_pagamentos(self, valor):
        """Converte pagamento antigo (texto) ou novo (lista) para lista limpa."""
        if isinstance(valor, str):
            valor = valor.strip()
            return [valor] if valor else []
        if isinstance(valor, (list, tuple)):
            pagamentos = []
            for item in valor:
                texto = str(item).strip() if item is not None else ""
                if texto and texto.casefold() not in {p.casefold() for p in pagamentos}:
                    pagamentos.append(texto)
            return pagamentos
        return []

    def render_pagamentos_fornecedor(self, id_forn):
        """Atualiza a lista visual de condições de pagamento do fornecedor."""
        frame = self.fornecedores[id_forn].get("frame_pagamentos")
        if frame is None:
            return
        for widget in frame.winfo_children():
            widget.destroy()

        pagamentos = self.fornecedores[id_forn]["pagamentos"]
        if not pagamentos:
            ctk.CTkLabel(
                frame,
                text="Nenhuma condição adicionada.",
                font=("Arial", 11),
                text_color=CORES["texto_secundario"],
            ).pack(anchor="w", padx=8, pady=6)
            return

        for indice, condicao in enumerate(pagamentos):
            linha = ctk.CTkFrame(frame, fg_color="transparent")
            linha.pack(fill="x", padx=4, pady=1)
            ctk.CTkLabel(linha, text=f"• {condicao}", anchor="w", font=("Arial", 11)).pack(
                side="left", fill="x", expand=True, padx=(4, 8)
            )
            ctk.CTkButton(
                linha,
                text="X",
                width=26,
                height=20,
                fg_color=CORES["perigo"],
                hover_color=CORES["perigo_hover"],
                command=lambda f=id_forn, i=indice: self.remover_condicao_pagamento(f, i),
            ).pack(side="right", padx=(0, 4))

    def adicionar_condicao_pagamento(self, id_forn, valor=None):
        """Inclui uma condição sem duplicar textos iguais."""
        entrada = self.fornecedores[id_forn]["ent_pagamento"]
        texto = (valor if valor is not None else entrada.get()).strip()
        if not texto:
            return

        pagamentos = self.fornecedores[id_forn]["pagamentos"]
        if texto.casefold() not in {p.casefold() for p in pagamentos}:
            pagamentos.append(texto)

        if valor is None:
            entrada.delete(0, "end")
        self.render_pagamentos_fornecedor(id_forn)

    def remover_condicao_pagamento(self, id_forn, indice):
        pagamentos = self.fornecedores[id_forn]["pagamentos"]
        if 0 <= indice < len(pagamentos):
            pagamentos.pop(indice)
        self.render_pagamentos_fornecedor(id_forn)

    def obter_pagamentos_fornecedor(self, id_forn, incluir_pendente=True):
        """Retorna as condições e, ao calcular, aproveita o texto ainda não adicionado."""
        fornecedor = self.fornecedores[id_forn]
        if incluir_pendente and fornecedor.get("ent_pagamento") is not None:
            pendente = fornecedor["ent_pagamento"].get().strip()
            if pendente:
                self.adicionar_condicao_pagamento(id_forn)
        return list(fornecedor["pagamentos"])

    def setup_aba_fornecedor(self, aba, id_forn):
        ctk.CTkLabel(aba, text=f"Preços Fornecedor {id_forn}", font=("Arial", 18, "bold")).pack(
            pady=(12, 8)
        )
        self.fornecedores[id_forn]["ent_nome"] = EntradaTema(
            aba, placeholder_text="Nome da Empresa", width=400
        )
        self.fornecedores[id_forn]["ent_nome"].pack(pady=(0, 8))

        bloco_pagamento = ctk.CTkFrame(aba, fg_color="transparent")
        bloco_pagamento.pack(fill="x", padx=20, pady=(0, 6))
        ctk.CTkLabel(
            bloco_pagamento,
            text="Condições de pagamento",
            font=("Arial", 11, "bold"),
            text_color=CORES["texto_secundario"],
        ).pack(anchor="center", pady=(0, 3))

        linha_pagamento = ctk.CTkFrame(bloco_pagamento, fg_color="transparent")
        linha_pagamento.pack(anchor="center")
        self.fornecedores[id_forn]["ent_pagamento"] = EntradaTema(
            linha_pagamento,
            placeholder_text="Ex.: 30/60 dias, à vista, entrada + 30/60/90",
            width=400,
        )
        self.fornecedores[id_forn]["ent_pagamento"].pack(side="left", padx=(0, 6))
        self.fornecedores[id_forn]["ent_pagamento"].bind(
            "<Return>", lambda event, f=id_forn: self.adicionar_condicao_pagamento(f)
        )
        ctk.CTkButton(
            linha_pagamento,
            text="+ Adicionar",
            width=90,
            fg_color=CORES["secundaria"],
            hover_color=CORES["secundaria_hover"],
            command=lambda f=id_forn: self.adicionar_condicao_pagamento(f),
        ).pack(side="left")

        # Área compacta: exibe aproximadamente 4 condições por vez.
        # Continua aceitando quantas condições forem necessárias; acima disso,
        # a própria área passa a usar rolagem sem empurrar o botão do comparativo.
        container_pagamentos = ctk.CTkFrame(
            bloco_pagamento, width=500, height=112, fg_color="transparent"
        )
        container_pagamentos.pack(anchor="center", pady=(5, 0))
        container_pagamentos.pack_propagate(False)

        self.fornecedores[id_forn]["frame_pagamentos"] = ctk.CTkScrollableFrame(
            container_pagamentos,
            width=480,
            height=92,
            fg_color=CORES["card"],
            border_width=1,
            border_color=CORES["borda"],
        )
        self.fornecedores[id_forn]["frame_pagamentos"].pack(fill="both", expand=True)
        self.render_pagamentos_fornecedor(id_forn)

        # Botão fica em uma faixa fixa acima da lista de itens.
        # Assim ele permanece sempre visível mesmo quando a área de itens ocupa toda a altura.
        barra_comparativo = ctk.CTkFrame(aba, fg_color="transparent")
        barra_comparativo.pack(fill="x", padx=20, pady=(2, 5))
        ctk.CTkButton(
            barra_comparativo,
            text="Calcular Comparativo",
            fg_color=CORES["primaria"],
            hover_color=CORES["primaria_hover"],
            command=self.atualizar_comparativo,
        ).pack(anchor="center")

        self.fornecedores[id_forn]["frame_itens"] = ctk.CTkScrollableFrame(aba, width=950)
        self.fornecedores[id_forn]["frame_itens"].pack(
            padx=20, pady=(0, 8), fill="both", expand=True
        )

    def atualizar_comparativo(self):
        for w in self.frame_cards.winfo_children():
            w.destroy()
        for w in self.master_table_frame.winfo_children():
            w.destroy()

        resultados = {}
        for f in ["A", "B", "C"]:
            nome = self.fornecedores[f]["ent_nome"].get().strip() or f"Forn. {f}"
            precos_texto = [e.get().strip() for e in self.fornecedores[f]["precos"]]
            cotados = [bool(preco) for preco in precos_texto]
            unitarios = [float(preco.replace(",", ".")) if preco else 0 for preco in precos_texto]
            subtotais = [preco * self.itens[i]["qtd"] for i, preco in enumerate(unitarios)]
            pagamentos = self.obter_pagamentos_fornecedor(f)
            # Mantém a chave antiga "pagamento" como texto para o gerador de PDF e
            # qualquer integração existente; a nova chave "pagamentos" é a lista completa.
            pagamento = " | ".join(pagamentos)
            observacoes = [e.get().strip() for e in self.fornecedores[f]["observacoes"]]
            resultados[f] = {
                "nome": nome,
                "total": sum(subtotais),
                "subtotais": subtotais,
                "unitarios": unitarios,
                "pagamento": pagamento,
                "pagamentos": pagamentos,
                "observacoes": observacoes,
                "cotados": cotados,
            }

        v_totais = [r["total"] for r in resultados.values() if r["total"] > 0]
        self.vencedor_da_vez = "N/A"
        venc = min(v_totais) if v_totais else 0
        mais_caro = max(v_totais) if v_totais else 0

        for f, res in resultados.items():
            is_venc = res["total"] == venc and venc > 0
            is_caro = res["total"] == mais_caro and mais_caro > venc

            cor_borda = CORES["borda"]
            cor_destaque = None
            texto_rodape = ""
            icone = ""
            cor_icone = "white"

            if is_venc:
                cor_borda = "#2ecc71"
                cor_destaque = "#1b5e20"
                texto_rodape = "MELHOR PREÇO"
                icone = "▲"
                cor_icone = "#2ecc71"
                self.vencedor_da_vez = res["nome"]
            elif is_caro:
                cor_borda = "#e74c3c"
                cor_destaque = "#c0392b"
                texto_rodape = "MAIS CARO"
                icone = "▼"
                cor_icone = "#e74c3c"

            card = ctk.CTkFrame(
                self.frame_cards, width=250, height=250, border_width=1, border_color=cor_borda
            )
            card.pack(side="left", padx=15)
            card.pack_propagate(False)

            # O nome do fornecedor usa o mesmo padrão clicável já usado nos itens.
            nome_fornecedor = ctk.CTkLabel(
                card,
                text=res["nome"].upper(),
                cursor="hand2",
                font=ctk.CTkFont(family="Roboto", size=11, weight="bold", underline=True),
                text_color=CORES["texto_secundario"],
            )
            nome_fornecedor.pack(pady=(20, 0))
            nome_fornecedor.bind(
                "<Button-1>",
                lambda event, fornecedor_id=f: self.abrir_detalhes_fornecedor(fornecedor_id),
            )

            ctk.CTkLabel(
                card,
                text=self.formatar_real(res["total"]) if any(res["cotados"]) else "Não cotado",
                font=("Roboto", 24, "bold"),
            ).pack(pady=(10, 0))

            ctk.CTkLabel(card, text=icone, font=("Roboto", 35), text_color=cor_icone, height=42).pack(
                pady=(5, 0)
            )

            if not res["pagamentos"]:
                texto_pagamento = "Pagamento: não informado"
            elif len(res["pagamentos"]) == 1:
                texto_pagamento = f"Pagamento: {res['pagamentos'][0]}"
            else:
                texto_pagamento = f"Pagamento: {len(res['pagamentos'])} condições"

            pagamento_label = ctk.CTkLabel(
                card,
                text=texto_pagamento,
                cursor="hand2",
                font=("Arial", 11),
                text_color=CORES["texto_secundario"],
                wraplength=210,
                width=210,
                height=18,
            )
            pagamento_label.pack(padx=10, pady=(8, 0))
            pagamento_label.bind(
                "<Button-1>",
                lambda event, fornecedor_id=f: self.abrir_detalhes_fornecedor(fornecedor_id),
            )

            if cor_destaque:
                barra = ctk.CTkLabel(
                    card,
                    text=texto_rodape,
                    fg_color=cor_destaque,
                    text_color="white",
                    font=("Roboto", 11, "bold"),
                    height=30,
                    corner_radius=4,
                )
                barra.pack(side="bottom", fill="x", padx=10, pady=10)

        # Estrutura compacta original: item, quantidade, unidade e três fornecedores.
        headers = [
            "ITEM",
            "QTD",
            "UOM",
            resultados["A"]["nome"],
            resultados["B"]["nome"],
            resultados["C"]["nome"],
        ]
        for col, h in enumerate(headers):
            ctk.CTkLabel(self.master_table_frame, text=h, font=("Arial", 10, "bold")).grid(
                row=0, column=col, padx=15, pady=10
            )
        for i, it in enumerate(self.itens):
            nome_item = ctk.CTkLabel(
                self.master_table_frame,
                text=it["desc"],
                cursor="hand2",
                font=ctk.CTkFont(family="Arial", size=13, underline=True),
                anchor="w",
            )
            nome_item.grid(row=i + 1, column=0, sticky="nw", padx=10, pady=3)
            nome_item.bind("<Button-1>", lambda event, indice=i: self.abrir_detalhes_item(indice))
            ctk.CTkLabel(self.master_table_frame, text=str(it["qtd"])).grid(
                row=i + 1, column=1, sticky="n", pady=3
            )
            ctk.CTkLabel(self.master_table_frame, text=it["uom"]).grid(
                row=i + 1, column=2, sticky="n", pady=3
            )
            for col, f in enumerate(["A", "B", "C"]):
                celula = ctk.CTkFrame(self.master_table_frame, fg_color="transparent")
                celula.grid(row=i + 1, column=col + 3, sticky="n", padx=15, pady=3)
                if resultados[f]["cotados"][i]:
                    ctk.CTkLabel(
                        celula, text=self.formatar_real(resultados[f]["subtotais"][i])
                    ).pack()
                    if it["qtd"] > 1:
                        ctk.CTkLabel(
                            celula,
                            text=f"Unit.: {self.formatar_real(resultados[f]['unitarios'][i])}",
                            font=("Arial", 10),
                            text_color=CORES["texto_secundario"],
                            height=16,
                        ).pack()
                else:
                    ctk.CTkLabel(
                        celula, text="Não cotado", text_color=CORES["texto_secundario"]
                    ).pack()
        self.resultados_cache = resultados

    def fechar_detalhes_item(self):
        if self.janela_detalhes is not None:
            if self.janela_detalhes.winfo_exists():
                self.janela_detalhes.destroy()
        self.janela_detalhes = None
        self.conteudo_detalhes = None

    def abrir_detalhes_item(self, indice):
        if not 0 <= indice < len(self.itens):
            return
        item = self.itens[indice]
        fornecedores_ativos = []
        for f in ["A", "B", "C"]:
            fornecedor = self.fornecedores[f]
            nome = fornecedor["ent_nome"].get().strip()
            pagamentos = self.obter_pagamentos_fornecedor(f)
            precos = [entrada.get().strip() for entrada in fornecedor["precos"]]
            observacoes = [entrada.get().strip() for entrada in fornecedor["observacoes"]]
            # Inclui os fornecedores preenchidos na cotação, mesmo sem observação deste item.
            if nome or pagamentos or any(precos) or any(observacoes):
                observacao = observacoes[indice] if indice < len(observacoes) else ""
                fornecedores_ativos.append((nome or f"Forn. {f}", observacao))

        nova_janela = self.janela_detalhes is None or not self.janela_detalhes.winfo_exists()
        if nova_janela:
            self.janela_detalhes = ctk.CTkToplevel(self)
            janela = self.janela_detalhes
            janela.transient(self)
            janela.minsize(480, 300)
            self.update_idletasks()
            largura = min(920, max(520, len(fornecedores_ativos) * 280 + 40))
            altura = 420
            x = max(0, self.winfo_rootx() + (self.winfo_width() - largura) // 2)
            y = max(0, self.winfo_rooty() + (self.winfo_height() - altura) // 2)
            janela.geometry(f"{largura}x{altura}+{x}+{y}")
            janela.protocol("WM_DELETE_WINDOW", self.fechar_detalhes_item)
            janela.bind("<Escape>", lambda event: self.fechar_detalhes_item())
            self.conteudo_detalhes = ctk.CTkFrame(janela, fg_color="transparent")
            self.conteudo_detalhes.pack(fill="both", expand=True)
        else:
            janela = self.janela_detalhes
            for widget in self.conteudo_detalhes.winfo_children():
                widget.destroy()

        janela.title(f"Características - {item['desc']}")
        titulo = ctk.CTkLabel(
            self.conteudo_detalhes,
            text=item["desc"],
            font=("Arial", 20, "bold"),
            anchor="w",
            justify="left",
            width=1,
        )
        titulo.pack(fill="x", padx=20, pady=(20, 2))
        titulo.bind("<Configure>", lambda event: titulo.configure(wraplength=max(100, event.width)))
        ctk.CTkLabel(
            self.conteudo_detalhes,
            text=f"Quantidade: {item['qtd']}  |  Unidade: {item['uom']}",
            font=("Arial", 12),
            text_color=CORES["texto_secundario"],
            anchor="w",
        ).pack(fill="x", padx=20, pady=(0, 12))
        # O rodapé mantém o botão acessível mesmo quando há textos longos.
        ctk.CTkButton(
            self.conteudo_detalhes, text="Fechar", width=120, command=self.fechar_detalhes_item
        ).pack(side="bottom", pady=15)
        area = ctk.CTkScrollableFrame(self.conteudo_detalhes, fg_color="transparent")
        area.pack(fill="both", expand=True, padx=12, pady=(0, 4))
        if not fornecedores_ativos:
            ctk.CTkLabel(
                area,
                text="Nenhum fornecedor preenchido nesta cotação.",
                text_color=CORES["texto_secundario"],
            ).pack(pady=30)
        else:
            for col, (nome, observacao) in enumerate(fornecedores_ativos):
                area.grid_columnconfigure(col, weight=1, uniform="fornecedores")
                card = ctk.CTkFrame(area, border_width=1, border_color=CORES["borda"])
                card.grid(row=0, column=col, sticky="nsew", padx=8, pady=8)
                card.grid_columnconfigure(0, weight=1)
                nome_label = ctk.CTkLabel(
                    card,
                    text=nome,
                    font=("Arial", 13, "bold"),
                    anchor="w",
                    justify="left",
                    width=1,
                    wraplength=200,
                )
                nome_label.grid(row=0, column=0, sticky="ew", padx=16, pady=(16, 8))
                nome_label.bind(
                    "<Configure>",
                    lambda event, label=nome_label: label.configure(
                        wraplength=max(80, event.width)
                    ),
                )
                descricao = ctk.CTkLabel(
                    card,
                    text=observacao or "Sem observações para este item.",
                    font=("Arial", 12),
                    text_color=CORES["texto_secundario"],
                    anchor="nw",
                    justify="left",
                    width=1,
                    wraplength=200,
                )
                descricao.grid(row=1, column=0, sticky="new", padx=16, pady=(0, 18))
                descricao.bind(
                    "<Configure>",
                    lambda event, label=descricao: label.configure(wraplength=max(80, event.width)),
                )
        # Sem bloquear a tela principal: clicar em outro item atualiza o mesmo card.
        janela.lift()
        janela.after(100, janela.focus_force)

    def fechar_detalhes_fornecedor(self):
        if self.janela_fornecedor is not None:
            if self.janela_fornecedor.winfo_exists():
                self.janela_fornecedor.destroy()
        self.janela_fornecedor = None
        self.conteudo_fornecedor = None

    def abrir_detalhes_fornecedor(self, id_forn):
        if id_forn not in self.fornecedores:
            return

        fornecedor = self.fornecedores[id_forn]
        nome = fornecedor["ent_nome"].get().strip() or f"Fornecedor {id_forn}"
        pagamentos = self.obter_pagamentos_fornecedor(id_forn)

        resultado = self.resultados_cache.get(id_forn) if self.resultados_cache else None
        precos_preenchidos = [entrada.get().strip() for entrada in fornecedor["precos"]]
        qtd_cotados = sum(bool(preco) for preco in precos_preenchidos)
        total_itens = len(self.itens)

        nova_janela = self.janela_fornecedor is None or not self.janela_fornecedor.winfo_exists()
        if nova_janela:
            self.janela_fornecedor = ctk.CTkToplevel(self)
            janela = self.janela_fornecedor
            janela.transient(self)
            janela.minsize(500, 340)
            self.update_idletasks()
            largura, altura = 580, 440
            x = max(0, self.winfo_rootx() + (self.winfo_width() - largura) // 2)
            y = max(0, self.winfo_rooty() + (self.winfo_height() - altura) // 2)
            janela.geometry(f"{largura}x{altura}+{x}+{y}")
            janela.protocol("WM_DELETE_WINDOW", self.fechar_detalhes_fornecedor)
            janela.bind("<Escape>", lambda event: self.fechar_detalhes_fornecedor())
            self.conteudo_fornecedor = ctk.CTkFrame(janela, fg_color="transparent")
            self.conteudo_fornecedor.pack(fill="both", expand=True)
        else:
            janela = self.janela_fornecedor
            for widget in self.conteudo_fornecedor.winfo_children():
                widget.destroy()

        janela.title(f"Detalhes do fornecedor - {nome}")
        ctk.CTkLabel(
            self.conteudo_fornecedor, text=nome, font=("Arial", 20, "bold"), anchor="w"
        ).pack(fill="x", padx=22, pady=(20, 2))
        ctk.CTkLabel(
            self.conteudo_fornecedor,
            text=f"Fornecedor {id_forn}  •  Itens cotados: {qtd_cotados} de {total_itens}",
            font=("Arial", 11),
            text_color=CORES["texto_secundario"],
            anchor="w",
        ).pack(fill="x", padx=22, pady=(0, 12))

        if resultado and any(resultado.get("cotados", [])):
            total_texto = self.formatar_real(resultado["total"])
        else:
            total_texto = "Não cotado"

        resumo = ctk.CTkFrame(
            self.conteudo_fornecedor,
            fg_color=CORES["card"],
            border_width=1,
            border_color=CORES["borda"],
        )
        resumo.pack(fill="x", padx=22, pady=(0, 12))
        ctk.CTkLabel(
            resumo, text="Total da cotação", font=("Arial", 10), text_color=CORES["texto_secundario"]
        ).pack(anchor="w", padx=14, pady=(10, 0))
        ctk.CTkLabel(
            resumo, text=total_texto, font=("Arial", 18, "bold"), text_color=CORES["primaria"]
        ).pack(anchor="w", padx=14, pady=(0, 10))

        ctk.CTkLabel(
            self.conteudo_fornecedor,
            text="Condições de pagamento",
            font=("Arial", 13, "bold"),
            anchor="w",
        ).pack(fill="x", padx=22, pady=(0, 5))

        area = ctk.CTkScrollableFrame(
            self.conteudo_fornecedor,
            fg_color="transparent",
            border_width=1,
            border_color=CORES["borda"],
        )
        area.pack(fill="both", expand=True, padx=22, pady=(0, 8))

        if pagamentos:
            for indice, condicao in enumerate(pagamentos, start=1):
                linha = ctk.CTkFrame(area, fg_color=CORES["card"], corner_radius=5)
                linha.pack(fill="x", padx=5, pady=4)
                ctk.CTkLabel(
                    linha,
                    text=f"{indice:02d}",
                    width=35,
                    font=("Arial", 11, "bold"),
                    text_color=CORES["secundaria"],
                ).pack(side="left", padx=(10, 4), pady=9)
                ctk.CTkLabel(
                    linha,
                    text=condicao,
                    anchor="w",
                    justify="left",
                    font=("Arial", 12),
                    wraplength=430,
                ).pack(side="left", fill="x", expand=True, padx=(4, 12), pady=9)
        else:
            ctk.CTkLabel(
                area,
                text="Nenhuma condição de pagamento informada para este fornecedor.",
                font=("Arial", 11),
                text_color=CORES["texto_secundario"],
            ).pack(pady=25)

        ctk.CTkButton(
            self.conteudo_fornecedor,
            text="Fechar",
            width=120,
            command=self.fechar_detalhes_fornecedor,
        ).pack(pady=(0, 14))
        janela.lift()
        janela.after(100, janela.focus_force)

    def setup_aba_resultado(self):
        self.res_container = ctk.CTkScrollableFrame(self.tab_resumo)
        self.res_container.pack(fill="both", expand=True)
        self.frame_cards = ctk.CTkFrame(self.res_container, fg_color="transparent")
        self.frame_cards.pack(pady=20)
        self.master_table_frame = ctk.CTkFrame(self.res_container, border_width=1)
        self.master_table_frame.pack(fill="x", padx=20)
        motivos_f = ctk.CTkFrame(self.res_container, fg_color="transparent")
        motivos_f.pack(pady=(12, 0))
        grid_m = ctk.CTkFrame(motivos_f, fg_color="transparent")
        grid_m.pack()
        # Preserva as chaves já utilizadas no banco e no PDF; muda só o rótulo visual.
        criterios = [
            ("Menor Preço Total", "Menor preço total"),
            ("Menor Prazo de Entrega", "Menor prazo de entrega"),
            ("Fornecedor Homologado", "Fornecedor homologado"),
            ("Condição de Pagamento", "Condição de pagamento"),
        ]
        for i, (chave, rotulo) in enumerate(criterios):
            var = ctk.BooleanVar()
            cb = ctk.CTkCheckBox(
                grid_m,
                text=rotulo,
                variable=var,
                font=("Arial", 12),
                checkbox_width=18,
                checkbox_height=18,
                height=24,
                corner_radius=3,
                border_width=1.5,
                fg_color=CORES["primaria"],
                hover_color=CORES["secundaria"],
                border_color=CORES["secundaria"],
                text_color=CORES["texto"],
                checkmark_color=CORES["texto_botao"],
            )
            cb.grid(row=i // 2, column=i % 2, padx=15, pady=4, sticky="w")
            self.checks_motivos[chave] = var
        ctk.CTkButton(
            self.res_container,
            text="Salvar e Gerar PDF",
            fg_color=CORES["primaria"],
            command=self.finalizar_processo,
        ).pack(pady=20)

    def setup_aba_historico(self):
        self.tree = ttk.Treeview(
            self.tab_historico,
            columns=("ID", "Cotação", "Data", "Vencedor", "Valor"),
            show="headings",
            selectmode="browse",
        )
        for h in [
            ("ID", 50),
            ("Cotação", 350),
            ("Data", 150),
            ("Vencedor", 180),
            ("Valor", 150),
        ]:
            self.tree.heading(h[0], text=h[0])
            self.tree.column(h[0], width=h[1], anchor="center")
        self.tree.pack(fill="both", expand=True, padx=20, pady=10)
        botoes = ctk.CTkFrame(self.tab_historico, fg_color="transparent")
        botoes.pack(pady=15)
        ctk.CTkButton(
            botoes, text="Carregar Cotação", command=self.editar_cotacao, fg_color=CORES["primaria"]
        ).pack(side="left", padx=8)
        ctk.CTkButton(
            botoes,
            text="Deletar",
            command=self.deletar_cotacao,
            fg_color=CORES["perigo"],
            hover_color=CORES["perigo_hover"],
        ).pack(side="left", padx=8)
        self.carregar_lista_historico()

    def carregar_lista_historico(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        conn = sqlite3.connect("dados_compras.db")
        cursor = conn.execute(
            "SELECT id, nome_projeto, data_hora, vencedor, MIN(total_a, total_b, total_c) "
            "FROM historico_cotacoes GROUP BY id ORDER BY id DESC"
        )
        for l in cursor.fetchall():
            l_list = list(l)
            l_list[4] = self.formatar_real(l[4])
            self.tree.insert("", "end", values=l_list)
        conn.close()

    def finalizar_processo(self):
        if not self.resultados_cache:
            return
        self.atualizar_comparativo()
        nome = self.ent_nome_cotacao.get() or "Sem Nome"
        motivos = ", ".join([m for m, v in self.checks_motivos.items() if v.get()])
        pacote = {
            "itens": self.itens,
            "precos_a": [e.get() for e in self.fornecedores["A"]["precos"]],
            "precos_b": [e.get() for e in self.fornecedores["B"]["precos"]],
            "precos_c": [e.get() for e in self.fornecedores["C"]["precos"]],
        }
        pacote["pagamentos"] = {f: self.resultados_cache[f]["pagamentos"] for f in ["A", "B", "C"]}
        pacote["observacoes"] = {f: self.resultados_cache[f]["observacoes"] for f in ["A", "B", "C"]}
        conn = sqlite3.connect("dados_compras.db")
        cursor = conn.cursor()
        cursor.execute(
            "INSERT OR REPLACE INTO historico_cotacoes "
            "(id, data_hora, nome_projeto, forn_a, forn_b, forn_c, total_a, total_b, total_c, "
            "vencedor, json_dados, motivos) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                self.id_cotacao_atual,
                datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                nome,
                self.resultados_cache["A"]["nome"],
                self.resultados_cache["B"]["nome"],
                self.resultados_cache["C"]["nome"],
                self.resultados_cache["A"]["total"],
                self.resultados_cache["B"]["total"],
                self.resultados_cache["C"]["total"],
                self.vencedor_da_vez,
                json.dumps(pacote),
                motivos,
            ),
        )
        conn.commit()
        conn.close()
        detalhes = []
        for f in ["A", "B", "C"]:
            res = self.resultados_cache[f]
            if res["pagamentos"]:
                detalhes.append(f"{res['nome']} - Pagamentos: {' | '.join(res['pagamentos'])}")
        for i, item in enumerate(self.itens):
            for f in ["A", "B", "C"]:
                res = self.resultados_cache[f]
                if res["observacoes"][i]:
                    detalhes.append(f"{item['desc']} / {res['nome']}: {res['observacoes'][i]}")
        try:
            gerar_relatorio_compras(
                self.id_cotacao_atual,
                self.itens,
                self.resultados_cache,
                self.formatar_real,
                nome,
                "\n".join(detalhes),
                motivos,
            )
        except Exception:
            pass
        self.carregar_lista_historico()
        messagebox.showinfo("Sucesso", "Salvo!")

    def editar_cotacao(self):
        sel = self.tree.selection()
        if not sel:
            return
        id_cot = self.tree.item(sel[0])["values"][0]
        conn = sqlite3.connect("dados_compras.db")
        res = conn.execute(
            "SELECT json_dados, forn_a, forn_b, forn_c, nome_projeto, motivos "
            "FROM historico_cotacoes WHERE id=?",
            (id_cot,),
        ).fetchone()
        conn.close()
        if res:
            try:
                dados = json.loads(res[0])
                self.fechar_detalhes_item()
                self.fechar_detalhes_fornecedor()
                self.itens.clear()
                self.ent_nome_cotacao.delete(0, "end")
                self.ent_nome_cotacao.insert(0, res[4] or "")
                for m in self.checks_motivos:
                    self.checks_motivos[m].set(False)
                if res[5]:
                    for m_s in res[5].split(", "):
                        if m_s in self.checks_motivos:
                            self.checks_motivos[m_s].set(True)
                for f in ["A", "B", "C"]:
                    self.fornecedores[f]["precos"].clear()
                    self.fornecedores[f]["observacoes"].clear()
                    self.fornecedores[f]["ent_pagamento"].delete(0, "end")
                    # Compatibilidade: cotações antigas têm uma string; novas têm lista.
                    pagamento_salvo = dados.get("pagamentos", {}).get(f, [])
                    self.fornecedores[f]["pagamentos"] = self.normalizar_pagamentos(pagamento_salvo)
                    self.render_pagamentos_fornecedor(f)
                    for w in self.fornecedores[f]["frame_itens"].winfo_children():
                        w.destroy()
                for w in self.scroll_itens.winfo_children():
                    w.destroy()
                for f, n in zip(["A", "B", "C"], res[1:4]):
                    self.fornecedores[f]["ent_nome"].delete(0, "end")
                    self.fornecedores[f]["ent_nome"].insert(0, n)
                mapa = {"A": "precos_a", "B": "precos_b", "C": "precos_c"}
                self.ent_desc.delete(0, "end")
                self.ent_qtd.delete(0, "end")
                for i, it in enumerate(dados["itens"]):
                    self.ent_desc.insert(0, it["desc"])
                    self.ent_qtd.insert(0, str(it["qtd"]))
                    self.opt_uom.set(it["uom"])
                    l, f = it.get("link", ""), it.get("foto", "")
                    self.adicionar_item(link=l, foto=f)
                    for f_id in ["A", "B", "C"]:
                        lp = dados[mapa[f_id]]
                        if i < len(lp):
                            self.fornecedores[f_id]["precos"][i].insert(0, str(lp[i]))
                        lo = dados.get("observacoes", {}).get(f_id, [])
                        if i < len(lo):
                            self.fornecedores[f_id]["observacoes"][i].insert(0, lo[i])
                self.id_cotacao_atual = id_cot
                self.lbl_id_topo.configure(
                    text=f"Cotação: #{id_cot:03d}", text_color=CORES["primaria"]
                )
                self.tabview.set("Comparativo Final")
                self.atualizar_comparativo()
            except Exception:
                pass

    def deletar_cotacao(self):
        selecionados = self.tree.selection()
        if not selecionados:
            messagebox.showwarning(
                "Selecione uma cotação",
                "Selecione a cotação no histórico antes de clicar em Deletar.",
                parent=self,
            )
            return
        valores = self.tree.item(selecionados[0])["values"]
        id_cotacao = int(valores[0])
        nome = valores[1] or "Sem Nome"
        mensagem = (
            f"Deletar a cotação #{id_cotacao:03d} ({nome})?\n\n"
            "Ela será excluída do histórico e do banco de dados."
        )
        if id_cotacao == self.id_cotacao_atual:
            mensagem += "\nA cotação aberta para edição também será limpa."
        if not messagebox.askyesno("Deletar cotação", mensagem, parent=self):
            return
        try:
            with closing(sqlite3.connect("dados_compras.db")) as conn, conn:
                cursor = conn.execute("DELETE FROM historico_cotacoes WHERE id = ?", (id_cotacao,))
                removida = cursor.rowcount > 0
        except sqlite3.Error as erro:
            messagebox.showerror(
                "Erro ao deletar", f"Não foi possível excluir a cotação: {erro}", parent=self
            )
            return
        if not removida:
            self.carregar_lista_historico()
            messagebox.showinfo(
                "Cotação não encontrada",
                "A cotação selecionada já não está no banco de dados.",
                parent=self,
            )
            return
        # Evita que salvar novamente recrie uma cotação que acabou de ser excluída.
        if id_cotacao == self.id_cotacao_atual:
            self.limpar_cotacao_atual(mudar_aba=False)
        self.carregar_lista_historico()
        messagebox.showinfo(
            "Cotação deletada", f"Cotação #{id_cotacao:03d} excluída do banco de dados.", parent=self
        )

    def limpar_cotacao_atual(self, mudar_aba=True):
        self.fechar_detalhes_item()
        self.fechar_detalhes_fornecedor()
        self.itens = []
        self.id_cotacao_atual = self.obter_proximo_id()
        self.lbl_id_topo.configure(
            text=f"Cotação: #{self.id_cotacao_atual:03d}", text_color=CORES["primaria"]
        )
        self.ent_nome_cotacao.delete(0, "end")
        self.ent_desc.delete(0, "end")
        self.ent_qtd.delete(0, "end")
        for var in self.checks_motivos.values():
            var.set(False)
        for widget in self.scroll_itens.winfo_children():
            widget.destroy()
        for f in ["A", "B", "C"]:
            self.fornecedores[f]["ent_nome"].delete(0, "end")
            self.fornecedores[f]["ent_pagamento"].delete(0, "end")
            self.fornecedores[f]["pagamentos"] = []
            self.render_pagamentos_fornecedor(f)
            self.fornecedores[f]["precos"] = []
            self.fornecedores[f]["observacoes"] = []
            for widget in self.fornecedores[f]["frame_itens"].winfo_children():
                widget.destroy()
        for widget in self.frame_cards.winfo_children():
            widget.destroy()
        for widget in self.master_table_frame.winfo_children():
            widget.destroy()
        self.resultados_cache = None
        self.vencedor_da_vez = "N/A"
        if mudar_aba:
            self.tabview.set("Cadastro de Itens")
        self.atualizar_combo_solicitacoes()

    def nova_cotacao(self):
        if messagebox.askyesno("Nova Cotação", "Deseja limpar a cotação atual?"):
            self.limpar_cotacao_atual()


if __name__ == "__main__":
    # Banco, fotos e PDFs ficam na pasta do app, inclusive ao abrir por atalho.
    # No executável, __file__ pode apontar para os arquivos internos do pacote.
    caminho_app = sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__)
    os.chdir(os.path.dirname(caminho_app))
    SistemaGestaoCompras().mainloop()
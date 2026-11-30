# -*- coding: utf-8 -*-
"""
====================================================================
SISTEMA INTEGRADO DE CONTROLE DE INVENTÁRIO SAP - MI04
====================================================================
Recursos:
- Interface moderna com Planilha Interativa estilo Excel
- Botão "📥 PUXAR MATERIAIS DA MI04":
    * Baseado no NÚMERO DO ITEM DO SAP (ISEG-ZEILI):
      Evita 100% qualquer repetição ao rolar para a última página!
      Exemplo: 30 itens -> 14 na pág 1, 14 na pág 2 e apenas os 2 últimos na pág 3. Total exato de 30 itens.
    * Extrai Código do Material e Descrição completa
- Edição e Colagem estilo Excel:
    * Edição direta na célula com clique duplo ou Enter
    * Colar em lote direto com Ctrl+V (distribui na coluna Qtd Contada)
- Preenchimento sincronizado pelo Número do Item:
    * Garante que a quantidade correta seja lançada no item correspondente
    * Suporte a Contagem Zero (flag chkISEG-XNULL no SAP)
====================================================================
"""

import sys
import os
import re
import time
import threading
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

try:
    import win32com.client
    import pythoncom
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


# ==================================================================
# CONSTANTES SAP MI04
# ==================================================================
CAMINHO_QUANTIDADE = "wnd[0]/usr/sub:SAPMM07I:0731/txtISEG-ERFMG[{},77]"
CAMINHO_ZERO = "wnd[0]/usr/sub:SAPMM07I:0731/chkISEG-XNULL[{},107]"
BTN_PRIMEIRA_PAGINA = "wnd[0]/tbar[0]/btn[80]"  # Primeira Página (Top)
BTN_VOLTAR_PAGINA = "wnd[0]/tbar[0]/btn[81]"    # Página Anterior (Page Up)
BTN_AVANCAR_PAGINA = "wnd[0]/tbar[0]/btn[82]"   # Próxima Página (Page Down)


def voltar_para_primeira_pagina_sap(sessao, max_tentativas=10):
    """
    Garante que o SAP GUI retorne para a PRIMEIRA página da MI04 (Item 1).
    Usa o botão Primeira Página (btn[80]) e confere se a tela não volta mais.
    """
    # 1. Tenta acionar diretamente o botão de 'Primeira Página' (Top / btn[80])
    try:
        sessao.findById(BTN_PRIMEIRA_PAGINA).press()
        time.sleep(0.8)
        return True
    except Exception:
        pass

    # 2. Caso o botão btn[80] não esteja habilitado ou disponível, volta via Página Anterior (btn[81])
    for _ in range(max_tentativas):
        try:
            # Captura o primeiro item antes de voltar
            itens_antes = ler_grade_completa_pagina(sessao)
            primeiro_antes = itens_antes[0]["mat"] if itens_antes else ""

            sessao.findById(BTN_VOLTAR_PAGINA).press()
            time.sleep(0.6)

            itens_depois = ler_grade_completa_pagina(sessao)
            primeiro_depois = itens_depois[0]["mat"] if itens_depois else ""

            # Se não mudou mais, já estamos na primeira página!
            if primeiro_depois == primeiro_antes:
                break
        except Exception:
            break

    return True


def ler_grade_completa_pagina(sessao):
    """
    Inspeciona diretamente TODOS os controles da subscreen da grade na MI04.
    Captura:
      - linha_idx: índice visual do SAP
      - num_item: número do item no documento (ISEG-ZEILI, ex: 1, 2, ..., 30)
      - cod_mat: código do material (ISEG-MATNR)
      - desc: descrição do material (MAKTX)
      - qtd: quantidade existente (ISEG-ERFMG)
    Retorna lista de dicionários por item válido.
    """
    itens_pagina = []
    
    try:
        sub = sessao.findById("wnd[0]/usr/sub:SAPMM07I:0731")
    except Exception as e:
        raise Exception(f"Não foi possível acessar a grade da MI04 (SAPMM07I:0731): {e}")

    total_filhos = sub.Children.Count
    linhas_map = {}

    for i in range(total_filhos):
        try:
            filho = sub.Children(i)
            fid = getattr(filho, "Id", "")
            ftxt = getattr(filho, "Text", "").strip()
            ftip = getattr(filho, "Tooltip", "").strip()

            # Padrão [linha,coluna]
            match = re.search(r"\[(\d+),\s*(\d+)\]", fid)
            if not match:
                continue

            linha_idx = int(match.group(1))

            if linha_idx not in linhas_map:
                linhas_map[linha_idx] = {
                    "linha_idx": linha_idx,
                    "num_item": "",
                    "mat": "",
                    "desc": "",
                    "qtd": 0.0,
                    "textos_extras": []
                }

            fid_upper = fid.upper()

            # Número do Item (ISEG-ZEILI)
            if "ZEILI" in fid_upper:
                if ftxt:
                    linhas_map[linha_idx]["num_item"] = ftxt

            # Código do Material (ISEG-MATNR)
            elif "MATNR" in fid_upper:
                if ftxt:
                    linhas_map[linha_idx]["mat"] = ftxt
                # Se o próprio campo de material tiver tooltip ou texto explicativo
                if ftip and len(ftip) > 2 and not ftip.isdigit():
                    linhas_map[linha_idx]["textos_extras"].append(ftip)

            # Quantidade (ISEG-ERFMG)
            elif "ERFMG" in fid_upper:
                if ftxt:
                    try:
                        linhas_map[linha_idx]["qtd"] = float(ftxt.replace(",", "."))
                    except ValueError:
                        pass

            # Descrição do Material (MAKTX, TXMAT, ARKTX, TXZ01...)
            elif any(termo in fid_upper for termo in ["MAKTX", "TXMAT", "MATXT", "ARKTX", "TXZ01"]):
                if ftxt:
                    linhas_map[linha_idx]["desc"] = ftxt

            # Qualquer outro campo de texto ou label daquela linha (GuiTextField, GuiCTextField, GuiLabel)
            else:
                texto_candidato = ftxt if ftxt else ftip
                if texto_candidato and len(texto_candidato) > 2:
                    if not any(ign in fid_upper for ign in ["ERFME", "XNULL", "BDIFF", "DIFF", "ZEILI"]):
                        # Não é puramente numérico (é texto descritivo com letras)
                        if any(c.isalpha() for c in texto_candidato):
                            linhas_map[linha_idx]["textos_extras"].append(texto_candidato)

        except Exception:
            continue

    # Processa linhas ordenadas pelo índice visual
    for l_idx in sorted(linhas_map.keys()):
        dados = linhas_map[l_idx]
        cod_mat = dados["mat"]

        if not cod_mat:
            continue

        desc = dados["desc"]
        if not desc and dados["textos_extras"]:
            # Filtra o melhor texto (o mais longo que não seja igual ao próprio código do material)
            candidatos = [t for t in dados["textos_extras"] if t != cod_mat]
            if candidatos:
                desc = max(candidatos, key=len)

        if not desc:
            desc = "-"

        itens_pagina.append({
            "linha_idx": l_idx,
            "num_item": dados["num_item"],
            "mat": cod_mat,
            "desc": desc,
            "qtd": dados["qtd"]
        })

    return itens_pagina


class SistemaInventarioMI04:
    def __init__(self, root):
        self.root = root
        self.root.title("Controle & Automação de Inventário SAP - MI04")
        self.root.geometry("1240x800")
        self.root.minsize(1000, 660)
        self.root.configure(bg="#f3f6fa")

        # Variáveis de Estado
        self.session = None
        self.itens_carregados = []
        self.em_execucao = False
        self.pausado = False
        self.cancelar_solicitado = False
        self.thread_automacao = None

        # Controle de edição inline
        self.editor_entry = None
        self.item_em_edicao = None

        self._configurar_estilos()
        self._construir_interface()

    # --------------------------------------------------------------
    # ESTILOS E TEMA
    # --------------------------------------------------------------
    def _configurar_estilos(self):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure(".", font=("Segoe UI", 10), background="#f3f6fa", foreground="#24364b")
        style.configure("TFrame", background="#f3f6fa")
        style.configure("Header.TFrame", background="#15324b")
        style.configure("Header.TLabel", background="#15324b", foreground="#ffffff", font=("Segoe UI", 19, "bold"))
        style.configure("SubHeader.TLabel", background="#15324b", foreground="#c7d5e2", font=("Segoe UI", 10))
        style.configure("Section.TLabel", background="#f3f6fa", foreground="#18324a", font=("Segoe UI", 13, "bold"))
        style.configure("Muted.TLabel", background="#f3f6fa", foreground="#63758a", font=("Segoe UI", 9))
        style.configure("Connection.TLabelframe", background="#ffffff", bordercolor="#dce4ec", relief="solid")
        style.configure(
            "Connection.TLabelframe.Label",
            background="#ffffff",
            foreground="#52677b",
            font=("Segoe UI", 9, "bold")
        )
        style.configure("StatusConectado.TLabel", background="#e7f5ee", foreground="#18794e", font=("Segoe UI", 10, "bold"), padding=(8, 5))
        style.configure("StatusDesconectado.TLabel", background="#fff1ed", foreground="#b54735", font=("Segoe UI", 10, "bold"), padding=(8, 5))

        style.configure("TButton", font=("Segoe UI", 9, "bold"), padding=(12, 8), background="#ffffff", foreground="#31465b", bordercolor="#d5dee8")
        style.map(
            "TButton",
            background=[("active", "#eaf0f6"), ("disabled", "#e6ebf0")],
            foreground=[("disabled", "#93a0ad")]
        )
        style.configure("Primary.TButton", background="#245b8f", foreground="#ffffff")
        style.map("Primary.TButton", background=[("active", "#19466f"), ("disabled", "#a9bac9")])
        style.configure("Success.TButton", background="#16836e", foreground="#ffffff")
        style.map("Success.TButton", background=[("active", "#116b5a"), ("disabled", "#a9c5bf")])
        style.configure("Warning.TButton", background="#c47a1b", foreground="#ffffff")
        style.map("Warning.TButton", background=[("active", "#a66312"), ("disabled", "#d0b38d")])
        style.configure("Danger.TButton", background="#b94a48", foreground="#ffffff")
        style.map("Danger.TButton", background=[("active", "#963a38"), ("disabled", "#d0a6a5")])
        style.configure("SAPAction.TButton", background="#245b8f", foreground="#ffffff")
        style.map("SAPAction.TButton", background=[("active", "#19466f"), ("disabled", "#a9bac9")])

        style.configure("TNotebook", background="#f3f6fa", borderwidth=0, tabmargins=(0, 0, 0, 0))
        style.configure("TNotebook.Tab", background="#e7edf3", foreground="#52677b", padding=(16, 10), font=("Segoe UI", 10, "bold"))
        style.map(
            "TNotebook.Tab",
            background=[("selected", "#ffffff"), ("active", "#f7f9fb")],
            foreground=[("selected", "#18324a"), ("active", "#18324a")]
        )
        style.configure("Treeview", background="#ffffff", fieldbackground="#ffffff", foreground="#31465b", rowheight=32, bordercolor="#dce4ec", borderwidth=1, font=("Segoe UI", 9))
        style.map("Treeview", background=[("selected", "#dcecf7")], foreground=[("selected", "#18324a")])
        style.configure("Treeview.Heading", background="#eaf0f5", foreground="#40576c", font=("Segoe UI", 9, "bold"), padding=(8, 10), relief="flat")
        style.map("Treeview.Heading", background=[("active", "#dce6ef")])
        style.configure("Horizontal.TProgressbar", background="#16836e", troughcolor="#e2e9ef", bordercolor="#e2e9ef", lightcolor="#16836e", darkcolor="#16836e", thickness=14)

    # --------------------------------------------------------------
    # INTERFACE PRINCIPAL
    # --------------------------------------------------------------
    def _construir_interface(self):
        frame_topo = ttk.Frame(self.root, style="Header.TFrame", padding="24 18 24 16")
        frame_topo.pack(fill="x")

        ttk.Label(
            frame_topo,
            text="Automação & Controle de Inventário SAP (MI04)",
            style="Header.TLabel"
        ).pack(anchor="w")

        ttk.Label(
            frame_topo,
            text="Planilha interativa de contagem física. Carrega dinamicamente os itens exatos da MI04 sem duplicações, com suporte a edição e colagem.",
            style="SubHeader.TLabel"
        ).pack(anchor="w", pady=(4, 14))

        # Status SAP
        frame_conn = ttk.LabelFrame(frame_topo, text="CONEXÃO COM SAP GUI", style="Connection.TLabelframe", padding="12 9")
        frame_conn.pack(fill="x")

        self.lbl_status_sap = ttk.Label(
            frame_conn,
            text="● SAP Desconectado",
            style="StatusDesconectado.TLabel"
        )
        self.lbl_status_sap.pack(side="left", padx=(2, 8))

        self.btn_reconectar = ttk.Button(
            frame_conn,
            text="Testar / Conectar SAP",
            command=self.conectar_sap
        )
        self.btn_reconectar.pack(side="right", padx=5)

        # Abas
        self.notebook = ttk.Notebook(self.root, padding=10)
        self.notebook.pack(fill="both", expand=True, padx=14, pady=(8, 0))

        self.tab_dados = ttk.Frame(self.notebook, padding=10)
        self.tab_execucao = ttk.Frame(self.notebook, padding=10)

        self.notebook.add(self.tab_dados, text=" 📊 Planilha de Contagem (Dados) ")
        self.notebook.add(self.tab_execucao, text=" ⚡ Execução & Progresso ")

        self._construir_aba_dados()
        self._construir_aba_execucao()

        # Rodapé
        frame_rodape = tk.Frame(self.root, bg="#fff7e8", padx=16, pady=9)
        frame_rodape.pack(fill="x", side="bottom")

        lbl_seguranca = tk.Label(
            frame_rodape,
            text="MODO SEGURO  •  O sistema preenche a MI04, mas não grava o documento. Confira os dados e salve manualmente no SAP.",
            fg="#8a5a16",
            bg="#fff7e8",
            font=("Segoe UI", 9, "bold")
        )
        lbl_seguranca.pack(side="left")

    # --------------------------------------------------------------
    # ABA 1: PLANILHA DE DADOS (ESTILO EXCEL)
    # --------------------------------------------------------------
    def _construir_aba_dados(self):
        frame_introducao = ttk.Frame(self.tab_dados)
        frame_introducao.pack(fill="x", pady=(2, 12))
        ttk.Label(frame_introducao, text="Itens para contagem", style="Section.TLabel").pack(anchor="w")
        ttk.Label(
            frame_introducao,
            text="Carregue a grade da MI04 ou importe uma planilha. Edite as quantidades diretamente na tabela.",
            style="Muted.TLabel"
        ).pack(anchor="w", pady=(3, 0))

        frame_top_bar = ttk.Frame(self.tab_dados)
        frame_top_bar.pack(fill="x", pady=(0, 12))

        self.btn_puxar_sap = ttk.Button(
            frame_top_bar,
            text="📥 PUXAR MATERIAIS DA MI04",
            style="SAPAction.TButton",
            command=self.puxar_materiais_do_sap
        )
        self.btn_puxar_sap.pack(side="left", padx=(0, 8))

        btn_excel = ttk.Button(
            frame_top_bar,
            text="📂 Importar do Excel (.xlsx)",
            command=self.importar_excel
        )
        btn_excel.pack(side="left", padx=4)

        btn_exportar = ttk.Button(
            frame_top_bar,
            text="💾 Salvar em Excel",
            command=self.exportar_excel
        )
        btn_exportar.pack(side="left", padx=4)

        btn_limpar = ttk.Button(
            frame_top_bar,
            text="🗑 Limpar Planilha",
            command=self.limpar_dados
        )
        btn_limpar.pack(side="left", padx=4)

        btn_ir_execucao = ttk.Button(
            frame_top_bar,
            text="⚡ IR PARA PREENCHIMENTO SAP ▶",
            style="Success.TButton",
            command=lambda: self.notebook.select(self.tab_execucao)
        )
        btn_ir_execucao.pack(side="right", padx=(8, 0))

        lbl_dica = ttk.Label(
            self.tab_dados,
            text="DICA  •  Dê duplo clique na coluna de quantidade para editar ou cole uma coluna do Excel com Ctrl+V.",
            font=("Segoe UI", 9),
            foreground="#52677b"
        )
        lbl_dica.pack(anchor="w", pady=(0, 8))

        # Tabela
        frame_tabela = ttk.Frame(self.tab_dados)
        frame_tabela.pack(fill="both", expand=True)

        colunas = ("item", "num_item_sap", "material", "descricao", "quantidade", "zero", "status")
        self.tree_itens = ttk.Treeview(
            frame_tabela,
            columns=colunas,
            show="headings",
            selectmode="extended"
        )
        self.tree_itens.heading("item", text="#")
        self.tree_itens.heading("num_item_sap", text="Item SAP")
        self.tree_itens.heading("material", text="Cód. Material")
        self.tree_itens.heading("descricao", text="Descrição do Material")
        self.tree_itens.heading("quantidade", text="Qtd Contada (Clique p/ Editar)")
        self.tree_itens.heading("zero", text="Zero?")
        self.tree_itens.heading("status", text="Status")

        self.tree_itens.column("item", width=45, anchor="center")
        self.tree_itens.column("num_item_sap", width=75, anchor="center")
        self.tree_itens.column("material", width=140, anchor="w")
        self.tree_itens.column("descricao", width=420, anchor="w")
        self.tree_itens.column("quantidade", width=150, anchor="e")
        self.tree_itens.column("zero", width=70, anchor="center")
        self.tree_itens.column("status", width=120, anchor="w")

        scroll_y = ttk.Scrollbar(frame_tabela, orient="vertical", command=self.tree_itens.yview)
        scroll_x = ttk.Scrollbar(frame_tabela, orient="horizontal", command=self.tree_itens.xview)
        self.tree_itens.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        self.tree_itens.tag_configure("linha_par", background="#f6f9fc")
        self.tree_itens.tag_configure("linha_impar", background="#ffffff")

        self.tree_itens.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")

        frame_tabela.grid_rowconfigure(0, weight=1)
        frame_tabela.grid_columnconfigure(0, weight=1)

        # Eventos
        self.tree_itens.bind("<Double-1>", self._iniciar_edicao_celula)
        self.tree_itens.bind("<Control-v>", self._colar_direto_na_tabela)
        self.root.bind("<Control-v>", self._ao_pressionar_ctrl_v)

        self.lbl_resumo_planilha = ttk.Label(
            self.tab_dados,
            text="Planilha vazia  •  Carregue os materiais da MI04 ou importe um arquivo Excel.",
            font=("Segoe UI", 9, "italic"),
            foreground="#63758a"
        )
        self.lbl_resumo_planilha.pack(anchor="w", pady=(6, 0))

    # --------------------------------------------------------------
    # EDIÇÃO INLINE E COLAR (CTRL+V)
    # --------------------------------------------------------------
    def _iniciar_edicao_celula(self, event):
        self._fechar_editor_se_aberto()

        regiao = self.tree_itens.identify_region(event.x, event.y)
        if regiao not in ("cell", "tree"):
            return

        item_id = self.tree_itens.identify_row(event.y)
        coluna = self.tree_itens.identify_column(event.x)

        # Coluna de quantidade agora é a #5
        if not item_id or coluna != "#5":
            return

        self.item_em_edicao = item_id
        bbox = self.tree_itens.bbox(item_id, coluna)
        if not bbox:
            return

        x, y, w, h = bbox
        valores = self.tree_itens.item(item_id, "values")
        qtd_atual = valores[4] if len(valores) > 4 else ""

        self.editor_entry = ttk.Entry(self.tree_itens, font=("Segoe UI", 10))
        self.editor_entry.insert(0, qtd_atual)
        self.editor_entry.select_range(0, tk.END)
        self.editor_entry.place(x=x, y=y, width=w, height=h)
        self.editor_entry.focus_set()

        self.editor_entry.bind("<Return>", lambda e: self._salvar_edicao_celula(avancar_proxima=True))
        self.editor_entry.bind("<Escape>", lambda e: self._fechar_editor_se_aberto())
        self.editor_entry.bind("<FocusOut>", lambda e: self._salvar_edicao_celula(avancar_proxima=False))

    def _salvar_edicao_celula(self, avancar_proxima=False):
        if not self.editor_entry or not self.item_em_edicao:
            return

        novo_texto = self.editor_entry.get().strip().replace(",", ".")
        item_id = self.item_em_edicao
        self._fechar_editor_se_aberto()

        if novo_texto == "":
            return

        try:
            val = float(novo_texto)
            if val < 0:
                raise ValueError()
        except ValueError:
            messagebox.showerror("Erro", "Valor de quantidade inválido.")
            return

        for it in self.itens_carregados:
            if str(it["id"]) == item_id:
                it["qtd"] = val
                it["zero"] = (val == 0.0)
                break

        self._atualizar_visualizacao_tabela()

        if avancar_proxima:
            proximo = self.tree_itens.next(item_id)
            if proximo:
                self.tree_itens.selection_set(proximo)
                self.tree_itens.focus(proximo)
                self.tree_itens.see(proximo)
                self.root.after(50, lambda: self._abrir_editor_por_item_id(proximo))

    def _abrir_editor_por_item_id(self, item_id):
        bbox = self.tree_itens.bbox(item_id, "#5")
        if not bbox:
            return
        x, y, w, h = bbox
        self.item_em_edicao = item_id
        valores = self.tree_itens.item(item_id, "values")
        qtd_atual = valores[4] if len(valores) > 4 else ""

        self.editor_entry = ttk.Entry(self.tree_itens, font=("Segoe UI", 10))
        self.editor_entry.insert(0, qtd_atual)
        self.editor_entry.select_range(0, tk.END)
        self.editor_entry.place(x=x, y=y, width=w, height=h)
        self.editor_entry.focus_set()

        self.editor_entry.bind("<Return>", lambda e: self._salvar_edicao_celula(avancar_proxima=True))
        self.editor_entry.bind("<Escape>", lambda e: self._fechar_editor_se_aberto())
        self.editor_entry.bind("<FocusOut>", lambda e: self._salvar_edicao_celula(avancar_proxima=False))

    def _fechar_editor_se_aberto(self):
        if self.editor_entry:
            self.editor_entry.destroy()
            self.editor_entry = None
            self.item_em_edicao = None

    def _ao_pressionar_ctrl_v(self, event):
        if self.notebook.index(self.notebook.select()) == 0:
            self._colar_direto_na_tabela(event)

    def _colar_direto_na_tabela(self, event=None):
        try:
            clipboard = self.root.clipboard_get()
        except Exception:
            return

        if not clipboard or not clipboard.strip():
            return

        linhas_clip = [l.strip() for l in re.split(r"[\r\n]+", clipboard) if l.strip()]
        if not linhas_clip:
            return

        valores_colados = []
        for l in linhas_clip:
            partes = re.split(r"[\t;]+", l)
            v_str = partes[0].strip().replace(",", ".")
            try:
                v = float(v_str)
                if v >= 0:
                    valores_colados.append(v)
            except ValueError:
                continue

        if not valores_colados:
            return

        itens_tree = self.tree_itens.get_children()
        selecionados = self.tree_itens.selection()
        inicio_idx = 0

        if selecionados and itens_tree:
            try:
                inicio_idx = itens_tree.index(selecionados[0])
            except ValueError:
                inicio_idx = 0

        if self.itens_carregados:
            for i, val in enumerate(valores_colados):
                idx_alvo = inicio_idx + i
                if idx_alvo < len(self.itens_carregados):
                    self.itens_carregados[idx_alvo]["qtd"] = val
                    self.itens_carregados[idx_alvo]["zero"] = (val == 0.0)
                else:
                    self.itens_carregados.append({
                        "id": len(self.itens_carregados) + 1,
                        "num_item_sap": str(len(self.itens_carregados) + 1),
                        "material": "-",
                        "descricao": "-",
                        "qtd": val,
                        "zero": (val == 0.0),
                        "status": "Pendente"
                    })
        else:
            self.itens_carregados = [
                {
                    "id": idx + 1,
                    "num_item_sap": str(idx + 1),
                    "material": "-",
                    "descricao": "-",
                    "qtd": v,
                    "zero": (v == 0.0),
                    "status": "Pendente"
                }
                for idx, v in enumerate(valores_colados)
            ]

        self._atualizar_visualizacao_tabela()
        self.log(f"{len(valores_colados)} quantidades coladas diretamente na planilha.", "SUCESSO")
        messagebox.showinfo("Colar", f"{len(valores_colados)} quantidades coladas com sucesso na planilha!")

    # --------------------------------------------------------------
    # ABA 2: EXECUÇÃO E MONITORAMENTO
    # --------------------------------------------------------------
    def _construir_aba_execucao(self):
        ttk.Label(self.tab_execucao, text="Execução e acompanhamento", style="Section.TLabel").pack(anchor="w", pady=(2, 10))

        painel_controles = ttk.LabelFrame(self.tab_execucao, text="CONTROLES", padding=14)
        painel_controles.pack(fill="x", pady=(0, 12))

        frame_btn = ttk.Frame(painel_controles)
        frame_btn.pack(fill="x")

        self.btn_iniciar = ttk.Button(
            frame_btn,
            text="▶ INICIAR PREENCHIMENTO NA MI04",
            style="Success.TButton",
            command=self.iniciar_processamento
        )
        self.btn_iniciar.pack(side="left", padx=(0, 8))

        self.btn_pausar = ttk.Button(
            frame_btn,
            text="⏸ PAUSAR",
            style="Warning.TButton",
            state="disabled",
            command=self.alternar_pausa
        )
        self.btn_pausar.pack(side="left", padx=8)

        self.btn_cancelar = ttk.Button(
            frame_btn,
            text="⏹ CANCELAR",
            style="Danger.TButton",
            state="disabled",
            command=self.cancelar_processamento
        )
        self.btn_cancelar.pack(side="left", padx=8)

        frame_progresso = ttk.LabelFrame(self.tab_execucao, text="PROGRESSO", padding=14)
        frame_progresso.pack(fill="x", pady=(0, 12))

        self.progresso_var = tk.DoubleVar(value=0)
        self.progresso_bar = ttk.Progressbar(
            frame_progresso,
            variable=self.progresso_var,
            maximum=100
        )
        self.progresso_bar.pack(fill="x", pady=(0, 5))

        self.lbl_progresso_info = ttk.Label(
            frame_progresso,
            text="Aguardando início. Total de itens prontos: 0",
            font=("Segoe UI", 10, "bold")
        )
        self.lbl_progresso_info.pack(anchor="w")

        frame_log = ttk.LabelFrame(self.tab_execucao, text="ATIVIDADE DO SISTEMA", padding=10)
        frame_log.pack(fill="both", expand=True)

        self.log_text = tk.Text(
            frame_log,
            wrap="word",
            font=("Consolas", 9),
            bg="#17283b",
            fg="#d8e3ee",
            insertbackground="white"
        )
        scroll_log = ttk.Scrollbar(frame_log, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scroll_log.set)

        self.log_text.pack(side="left", fill="both", expand=True)
        scroll_log.pack(side="right", fill="y")

        self.log_text.tag_config("INFO", foreground="#8cc8f2")
        self.log_text.tag_config("SUCESSO", foreground="#80d6ad")
        self.log_text.tag_config("AVISO", foreground="#f2c078")
        self.log_text.tag_config("ERRO", foreground="#f28b82")

        self.log("Sistema pronto. Use 'PUXAR MATERIAIS DA MI04' na primeira aba para carregar a grade do SAP.", "INFO")

    def log(self, mensagem, tipo="INFO"):
        hora = datetime.now().strftime("%H:%M:%S")
        prefixo = f"[{hora}] [{tipo}] "
        linha_completa = f"{prefixo}{mensagem}\n"

        def _append():
            self.log_text.insert(tk.END, linha_completa, tipo)
            self.log_text.see(tk.END)

        if threading.current_thread() is threading.main_thread():
            _append()
        else:
            self.root.after(0, _append)

    # --------------------------------------------------------------
    # CONEXÃO SAP GUI
    # --------------------------------------------------------------
    def _obter_sessao_sap(self):
        if not HAS_WIN32:
            raise Exception("Biblioteca 'pywin32' não encontrada no Python.")

        sap_gui = win32com.client.GetObject("SAPGUI")
        app = sap_gui.GetScriptingEngine
        if app.Children.Count == 0:
            raise Exception("Nenhuma conexão SAP aberta encontrada.")

        conexao = app.Children(0)
        if conexao.Children.Count == 0:
            raise Exception("Nenhuma sessão SAP disponível.")

        sessao_encontrada = None
        for i in range(conexao.Children.Count):
            s = conexao.Children(i)
            try:
                s.findById("wnd[0]/usr/sub:SAPMM07I:0731")
                sessao_encontrada = s
                break
            except Exception:
                continue

        if not sessao_encontrada:
            sessao_encontrada = conexao.Children(0)

        return sessao_encontrada

    def conectar_sap(self, silencioso=False):
        try:
            self.session = self._obter_sessao_sap()
            transacao = getattr(self.session.Info, "Transaction", "Desconhecida")

            self.lbl_status_sap.config(
                text=f"● SAP Conectado (Transação: {transacao})",
                style="StatusConectado.TLabel"
            )
            self.log(f"SAP Conectado. Transação ativa: {transacao}", "SUCESSO")

            if not silencioso:
                messagebox.showinfo("Conexão SAP", f"Conectado com sucesso!\nTransação: {transacao}")

            return self.session

        except Exception as err:
            self.session = None
            self.lbl_status_sap.config(
                text="● SAP Desconectado",
                style="StatusDesconectado.TLabel"
            )
            self.log(f"Falha ao conectar ao SAP: {err}", "ERRO")
            if not silencioso:
                messagebox.showerror("Erro de Conexão SAP", f"Não foi possível conectar:\n{err}")
            return None

    # --------------------------------------------------------------
    # PUXAR MATERIAIS COM CHAVE ÚNICA (NÚMERO DO ITEM ZEILI)
    # --------------------------------------------------------------
    def puxar_materiais_do_sap(self):
        sessao = self.conectar_sap(silencioso=True)
        if not sessao:
            messagebox.showwarning(
                "SAP Não Conectado",
                "Abra o SAP GUI na transação MI04 (na grade de contagem) e tente novamente."
            )
            return

        confirma = messagebox.askyesno(
            "Puxar Todos os Materiais",
            "O robô irá percorrer todas as páginas da MI04 no SAP, "
            "identificando cada material pelo seu Número de Item oficial para não duplicar nada.\n\n"
            "Deseja iniciar a importação?"
        )
        if not confirma:
            return

        self.btn_puxar_sap.config(state="disabled")
        self.log("Iniciando leitura completa dos materiais da MI04 sem duplicações...", "INFO")

        threading.Thread(target=self._rotina_ler_materiais_sap, daemon=True).start()

    def _rotina_ler_materiais_sap(self):
        com_ok = False
        try:
            pythoncom.CoInitialize()
            com_ok = True
        except Exception:
            pass

        try:
            sessao = self._obter_sessao_sap()

            # Garante que o SAP esteja na PRIMEIRA PÁGINA antes de começar a ler
            self.log("Voltando para a primeira página da MI04 no SAP...", "INFO")
            voltar_para_primeira_pagina_sap(sessao)

            itens_lidos = []
            
            # Conjuntos para garantir que NENHUM item seja inserido duplicado
            itens_processados_set = set()
            pagina = 1
            idx_geral = 1

            while True:
                itens_da_tela = ler_grade_completa_pagina(sessao)
                novos_nesta_pagina = 0

                if not itens_da_tela:
                    self.log(f"Página {pagina}: Nenhum material visível. Finalizando.", "INFO")
                    break

                for dado in itens_da_tela:
                    num_item = dado["num_item"]
                    cod_mat = dado["mat"]

                    # Chave única: Se o SAP tiver número do item (ex: '0001', '1', '2'...), usamos ele;
                    # Se não tiver, usamos (cod_mat, index)
                    chave_unica = num_item if num_item else f"MAT_{cod_mat}_{idx_geral}"

                    # SE O ITEM JÁ FOI LIDO NAS PÁGINAS ANTERIORES, NÃO ADICIONA NOVAMENTE!
                    if chave_unica in itens_processados_set:
                        continue

                    itens_processados_set.add(chave_unica)

                    itens_lidos.append({
                        "id": idx_geral,
                        "num_item_sap": num_item if num_item else str(idx_geral),
                        "material": cod_mat,
                        "descricao": dado["desc"],
                        "qtd": dado["qtd"],
                        "zero": (dado["qtd"] == 0.0),
                        "status": "Pendente",
                        "linha_sap": dado["linha_idx"]
                    })
                    idx_geral += 1
                    novos_nesta_pagina += 1

                self.log(
                    f"Página {pagina}: {novos_nesta_pagina} novos materiais identificados. Total acumulado sem repetições: {len(itens_lidos)}",
                    "INFO"
                )

                # Se ao rolar a página nenhum item novo foi adicionado, significa que já estávamos na última página!
                if novos_nesta_pagina == 0:
                    self.log("Nenhum item novo adicionado nesta rolagem. Fim do documento alcançado!", "INFO")
                    break

                # Tentar avançar página no SAP
                try:
                    sessao.findById(BTN_AVANCAR_PAGINA).press()
                except Exception as e:
                    self.log(f"Fim das páginas (botão indisponível): {e}", "INFO")
                    break

                time.sleep(1.2)
                pagina += 1

            if not itens_lidos:
                self.log("Nenhum material encontrado na tela MI04.", "AVISO")
                self.root.after(0, lambda: messagebox.showwarning("Aviso", "Nenhum material foi encontrado na tela MI04."))
                return

            self.itens_carregados = itens_lidos
            self.root.after(0, self._atualizar_visualizacao_tabela)
            self.log(f"Sucesso! Total exato de {len(itens_lidos)} materiais importados da MI04 sem duplicações.", "SUCESSO")
            self.root.after(0, lambda: messagebox.showinfo(
                "Leitura Concluída",
                f"Foram importados com sucesso exatamente {len(itens_lidos)} materiais da MI04 (sem repetições)!\n\n"
                "Agora você pode colar ou editar as quantidades na coluna 'Qtd Contada'."
            ))

        except Exception as err:
            self.log(f"Erro ao ler materiais: {err}", "ERRO")
            self.root.after(0, lambda: messagebox.showerror("Erro", str(err)))

        finally:
            if com_ok:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
            self.root.after(0, lambda: self.btn_puxar_sap.config(state="normal"))

    # --------------------------------------------------------------
    # MANIPULAÇÃO DA TABELA
    # --------------------------------------------------------------
    def _atualizar_visualizacao_tabela(self):
        self._fechar_editor_se_aberto()

        for item in self.tree_itens.get_children():
            self.tree_itens.delete(item)

        for indice, dado in enumerate(self.itens_carregados):
            tag_zero = "SIM" if dado.get("zero", False) else "NÃO"
            qtd_str = f"{dado['qtd']:.3f}".rstrip("0").rstrip(".") if dado["qtd"] is not None else ""
            self.tree_itens.insert(
                "",
                tk.END,
                iid=str(dado["id"]),
                values=(
                    dado["id"],
                    dado.get("num_item_sap", str(dado["id"])),
                    dado.get("material", "-"),
                    dado.get("descricao", "-"),
                    qtd_str,
                    tag_zero,
                    dado.get("status", "Pendente")
                ),
                tags=("linha_par" if indice % 2 == 0 else "linha_impar",)
            )

        total = len(self.itens_carregados)
        self.lbl_resumo_planilha.config(
            text=f"{total} itens carregados  •  Duplo clique na quantidade para editar"
        )
        self.lbl_progresso_info.config(
            text=f"Total de itens carregados: {total} | Pendentes para envio."
        )

    def importar_excel(self):
        if not HAS_OPENPYXL:
            messagebox.showerror("Erro", "A biblioteca 'openpyxl' não está instalada.")
            return

        caminho = filedialog.askopenfilename(
            title="Selecione a Planilha",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xltx *.xltm")]
        )
        if not caminho:
            return

        try:
            wb = openpyxl.load_workbook(caminho, data_only=True)
            ws = wb.active

            novos = []
            idx = 1
            for row in ws.iter_rows(values_only=True):
                if not any(row):
                    continue
                cod = str(row[0]).strip() if len(row) > 0 and row[0] is not None else "-"
                desc = str(row[1]).strip() if len(row) > 1 and row[1] is not None else "-"
                
                val = None
                for celula in reversed(row):
                    if celula is not None:
                        try:
                            s = str(celula).strip().replace(",", ".")
                            val = float(s)
                            if val >= 0:
                                break
                        except ValueError:
                            continue

                if val is not None:
                    novos.append({
                        "id": idx,
                        "num_item_sap": str(idx),
                        "material": cod if cod != str(val) else "-",
                        "descricao": desc if desc != str(val) else "-",
                        "qtd": val,
                        "zero": (val == 0.0),
                        "status": "Pendente"
                    })
                    idx += 1

            if not novos:
                messagebox.showwarning("Aviso", "Nenhum dado numérico identificado na planilha.")
                return

            self.itens_carregados = novos
            self._atualizar_visualizacao_tabela()
            self.log(f"Planilha Excel importada: {len(novos)} itens.", "SUCESSO")
            messagebox.showinfo("Sucesso", f"{len(novos)} itens importados do Excel!")

        except Exception as err:
            messagebox.showerror("Erro", str(err))

    def exportar_excel(self):
        if not self.itens_carregados:
            messagebox.showwarning("Aviso", "Não há itens para exportar.")
            return

        if not HAS_OPENPYXL:
            messagebox.showerror("Erro", "Biblioteca 'openpyxl' não instalada.")
            return

        caminho = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"contagem_mi04_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        )
        if not caminho:
            return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Contagem MI04"

            ws.append(["#", "Item SAP", "Material", "Descrição", "Qtd Contada", "Contagem Zero", "Status"])
            for it in self.itens_carregados:
                ws.append([
                    it["id"],
                    it.get("num_item_sap", str(it["id"])),
                    it.get("material", "-"),
                    it.get("descricao", "-"),
                    it.get("qtd", 0),
                    "SIM" if it.get("zero", False) else "NÃO",
                    it.get("status", "Pendente")
                ])

            wb.save(caminho)
            messagebox.showinfo("Sucesso", "Planilha exportada com sucesso!")
            self.log(f"Arquivo Excel exportado para: {caminho}", "SUCESSO")
        except Exception as err:
            messagebox.showerror("Erro ao Exportar", str(err))

    def limpar_dados(self):
        if self.em_execucao:
            messagebox.showwarning("Aviso", "Não é possível limpar durante o preenchimento.")
            return

        if messagebox.askyesno("Limpar", "Deseja realmente limpar toda a planilha?"):
            self.itens_carregados = []
            self._atualizar_visualizacao_tabela()
            self.progresso_var.set(0)
            self.lbl_progresso_info.config(text="Planilha limpa.")
            self.log("Planilha limpa pelo operador.", "INFO")

    # --------------------------------------------------------------
    # EXECUÇÃO DO PREENCHIMENTO NA MI04 (SINCRONIZADO POR ITEM SAP COM RETOMADA)
    # --------------------------------------------------------------
    def iniciar_processamento(self):
        if self.em_execucao:
            return

        if not self.itens_carregados:
            messagebox.showwarning("Atenção", "Nenhum item na planilha para preenchimento.")
            self.notebook.select(self.tab_dados)
            return

        # Itens que ainda precisam ser preenchidos (status diferente de 'Preenchido')
        itens_restantes = [it for it in self.itens_carregados if it.get("status") != "Preenchido"]
        itens_ja_concluidos = [it for it in self.itens_carregados if it.get("status") == "Preenchido"]

        if not itens_restantes:
            messagebox.showinfo(
                "Tudo Preenchido",
                "Todos os itens da planilha já foram marcados como 'Preenchido'!\n\n"
                "Se deseja preencher novamente do início, limpe ou recarregue a planilha."
            )
            return

        qtd_total = len(self.itens_carregados)
        qtd_restante = len(itens_restantes)
        qtd_ja_feita = len(itens_ja_concluidos)

        # Se já tiver itens preenchidos anteriormente, avisa que continuará de onde parou
        if qtd_ja_feita > 0:
            msg_confirm = (
                f"RETOMADA DE PREENCHIMENTO:\n\n"
                f"• Total de itens na planilha: {qtd_total}\n"
                f"• Já preenchidos com sucesso: {qtd_ja_feita}\n"
                f"• Restantes a preencher agora: {qtd_restante}\n\n"
                f"O robô irá CONTINUAR de onde parou, preenchendo apenas os {qtd_restante} itens restantes.\n"
                f"O documento NÃO será gravado no final.\n\n"
                f"Deseja continuar o preenchimento agora?"
            )
        else:
            msg_confirm = (
                f"Total de {qtd_total} itens para preencher na MI04.\n\n"
                "O robô irá navegar pelas páginas da MI04 e preencher exatamente os itens correspondentes.\n"
                "O documento NÃO será gravado no final.\n\n"
                "Deseja iniciar agora?"
            )

        confirm = messagebox.askyesno("Confirmar Execução", msg_confirm)
        if not confirm:
            return

        sessao = self.conectar_sap(silencioso=True)
        if not sessao:
            messagebox.showerror(
                "SAP Não Conectado",
                "Certifique-se de que o SAP GUI está aberto na transação MI04."
            )
            return

        self.em_execucao = True
        self.pausado = False
        self.cancelar_solicitado = False

        self.btn_iniciar.config(state="disabled")
        self.btn_pausar.config(state="normal", text="⏸ PAUSAR")
        self.btn_cancelar.config(state="normal")

        self.notebook.select(self.tab_execucao)
        if qtd_ja_feita > 0:
            self.log(f"Continuando preenchimento na MI04 ({qtd_restante} itens pendentes)...", "INFO")
        else:
            self.log("Iniciando processo de preenchimento na MI04...", "INFO")

        self.thread_automacao = threading.Thread(
            target=self._rotina_preenchimento,
            daemon=True
        )
        self.thread_automacao.start()

    def alternar_pausa(self):
        if not self.em_execucao:
            return

        self.pausado = not self.pausado
        if self.pausado:
            self.btn_pausar.config(text="▶ RETOMAR")
            self.log("Execução PAUSADA pelo operador.", "AVISO")
        else:
            self.btn_pausar.config(text="⏸ PAUSAR")
            self.log("Execução RETOMADA.", "INFO")

    def cancelar_processamento(self):
        if not self.em_execucao:
            return

        if messagebox.askyesno("Cancelar", "Deseja realmente interromper o preenchimento?"):
            self.cancelar_solicitado = True
            self.log("Solicitação de cancelamento enviada. Finalizando ciclo...", "AVISO")

    def _rotina_preenchimento(self):
        com_inicializado = False
        try:
            pythoncom.CoInitialize()
            com_inicializado = True
        except Exception:
            pass

        try:
            sessao_thread = self._obter_sessao_sap()

            total = len(self.itens_carregados)

            # SEMPRE volta para a PRIMEIRA PÁGINA da MI04 (Item 1) para fazer a auditoria e preenchimento
            self.log("Garantindo que o SAP está na PRIMEIRA página da MI04 para verificação...", "INFO")
            voltar_para_primeira_pagina_sap(sessao_thread)

            # Mapa completo de todos os itens da planilha por num_item_sap ou id
            mapa_todos_itens = {
                str(it.get("num_item_sap", "")).strip(): it
                for it in self.itens_carregados
                if it.get("num_item_sap")
            }

            # Conjunto de itens confirmados como preenchidos
            itens_ja_preenchidos_set = set(
                str(it.get("num_item_sap", "")).strip()
                for it in self.itens_carregados
                if it.get("status") == "Preenchido" and it.get("num_item_sap")
            )
            indice_preenchidos = len(itens_ja_preenchidos_set)

            progresso_inicial = (indice_preenchidos / total) * 100 if total > 0 else 0
            self._atualizar_progresso_ui(progresso_inicial, indice_preenchidos, total, 1)

            pagina = 1

            while indice_preenchidos < total and not self.cancelar_solicitado:
                while self.pausado and not self.cancelar_solicitado:
                    time.sleep(0.3)

                if self.cancelar_solicitado:
                    break

                # Lê os itens e valores reais atualmente visíveis na tela do SAP
                itens_tela = ler_grade_completa_pagina(sessao_thread)
                if not itens_tela:
                    self.log("Nenhum material na tela atual do SAP.", "AVISO")
                    break

                itens_modificados_nesta_pagina = 0

                for dado_tela in itens_tela:
                    if indice_preenchidos >= total or self.cancelar_solicitado:
                        break

                    while self.pausado and not self.cancelar_solicitado:
                        time.sleep(0.3)

                    num_item_sap = str(dado_tela["num_item"]).strip()
                    linha_idx = dado_tela["linha_idx"]
                    cod_mat = dado_tela["mat"]

                    # Localiza o item correspondente na planilha
                    item_alvo = None
                    if num_item_sap and num_item_sap in mapa_todos_itens:
                        item_alvo = mapa_todos_itens[num_item_sap]

                    if not item_alvo:
                        continue

                    chave_item = num_item_sap if num_item_sap else f"{cod_mat}_{item_alvo['id']}"

                    id_qtd = CAMINHO_QUANTIDADE.format(linha_idx)
                    id_zero = CAMINHO_ZERO.format(linha_idx)
                    val_str = str(item_alvo["qtd"]).replace(".", ",")
                    val_float = float(item_alvo["qtd"])

                    # 1. VERIFICAÇÃO DO SAP: Lê o que está digitado no campo da tela agora
                    texto_atual_no_sap = ""
                    campo_esta_preenchido_corretamente = False
                    try:
                        campo_obj = sessao_thread.findById(id_qtd)
                        texto_atual_no_sap = campo_obj.Text.strip().replace(",", ".")
                        if texto_atual_no_sap != "":
                            try:
                                if abs(float(texto_atual_no_sap) - val_float) < 0.0001:
                                    campo_esta_preenchido_corretamente = True
                            except ValueError:
                                pass
                    except Exception:
                        pass

                    # Se já estiver preenchido com o valor correto
                    if campo_esta_preenchido_corretamente:
                        if item_alvo["status"] != "Preenchido":
                            item_alvo["status"] = "Preenchido"
                            self._atualizar_status_item_ui(item_alvo["id"], "Preenchido")
                            if chave_item not in itens_ja_preenchidos_set:
                                itens_ja_preenchidos_set.add(chave_item)
                                indice_preenchidos += 1

                        self.log(
                            f"Item {num_item_sap} ({cod_mat}) verificado no SAP: já preenchido corretamente ({val_str}).",
                            "INFO"
                        )
                        progresso_pct = (indice_preenchidos / total) * 100
                        self._atualizar_progresso_ui(progresso_pct, indice_preenchidos, total, pagina)
                        continue

                    # 2. Se o campo estiver VAZIO (ou incorreto), o robô preenche agora:
                    try:
                        campo_qtd = sessao_thread.findById(id_qtd)

                        if item_alvo["zero"]:
                            try:
                                chk_zero = sessao_thread.findById(id_zero)
                                chk_zero.Selected = True
                            except Exception:
                                pass
                            campo_qtd.Text = "0"
                        else:
                            campo_qtd.Text = val_str

                        item_alvo["status"] = "Preenchido"
                        self._atualizar_status_item_ui(item_alvo["id"], "Preenchido")

                        if chave_item not in itens_ja_preenchidos_set:
                            itens_ja_preenchidos_set.add(chave_item)
                            indice_preenchidos += 1

                        itens_modificados_nesta_pagina += 1

                        self.log(
                            f"Pág {pagina} | Item SAP: {num_item_sap} | Linha {linha_idx} | Material: {cod_mat} | Preenchido Qtd: {val_str}",
                            "SUCESSO"
                        )
                    except Exception as err_campo:
                        item_alvo["status"] = f"Erro: {err_campo}"
                        self._atualizar_status_item_ui(item_alvo["id"], "Erro")
                        self.log(f"Falha ao preencher item {item_alvo['id']}: {err_campo}", "ERRO")
                        raise Exception(f"Erro no SAP ao preencher item {num_item_sap} ({cod_mat}): {err_campo}")

                    progresso_pct = (indice_preenchidos / total) * 100
                    self._atualizar_progresso_ui(progresso_pct, indice_preenchidos, total, pagina)

                if indice_preenchidos >= total or self.cancelar_solicitado:
                    break

                self.log(f"Avançando página no SAP (Página {pagina} -> {pagina + 1})...", "INFO")

                try:
                    sessao_thread.findById(BTN_AVANCAR_PAGINA).press()
                except Exception as err_pag:
                    self.log(f"Fim de páginas ou bloqueio: {err_pag}", "INFO")
                    break

                time.sleep(1.2)
                pagina += 1

            if self.cancelar_solicitado:
                self.log(f"Preenchimento interrompido pelo usuário. Total preenchido: {indice_preenchidos} de {total}.", "AVISO")
                self.root.after(0, lambda: messagebox.showwarning("Interrompido", f"Processo interrompido.\n{indice_preenchidos} de {total} itens preenchidos."))
            elif indice_preenchidos < total:
                self.log(f"Preenchimento pausado/parado. {indice_preenchidos} de {total} itens preenchidos. Você pode clicar em CONTINUAR a qualquer momento.", "AVISO")
                self.root.after(0, lambda: messagebox.showwarning(
                    "Atenção - Parada Parcial",
                    f"Foram preenchidos {indice_preenchidos} de {total} itens.\n\n"
                    "O robô parou para sua segurança. Verifique a tela do SAP e, quando estiver pronto, "
                    "basta clicar novamente no botão de execução para CONTINUAR de onde parou!"
                ))
            else:
                self.log(f"Preenchimento concluído com sucesso! Total de itens: {indice_preenchidos}.", "SUCESSO")
                self.root.after(0, lambda: messagebox.showinfo(
                    "Concluído",
                    f"Preenchimento finalizado com sucesso!\n\n"
                    f"Todos os {indice_preenchidos} itens foram processados.\n\n"
                    "Por favor, confira os dados na MI04 antes de efetuar a gravação manual."
                ))

        except Exception as erro_geral:
            self.log(f"Erro durante o processo: {erro_geral}", "ERRO")
            self.root.after(0, lambda: messagebox.showerror(
                "Pausa por Erro no SAP",
                f"Ocorreu uma mensagem/erro no SAP:\n\n{erro_geral}\n\n"
                "Resolva a tela do SAP se necessário. Em seguida, basta clicar em 'CONTINUAR' "
                "para seguir exatamente de onde parou sem perder o que já foi preenchido!"
            ))

        finally:
            if com_inicializado:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
            self.root.after(0, self._finalizar_estado_botoes)

    def _atualizar_progresso_ui(self, pct, atual, total, pagina):
        def _up():
            self.progresso_var.set(pct)
            self.lbl_progresso_info.config(
                text=f"Processando: {atual} de {total} ({pct:.1f}%) | Página SAP: {pagina}"
            )
        self.root.after(0, _up)

    def _atualizar_status_item_ui(self, item_id, novo_status):
        def _up():
            if self.tree_itens.exists(str(item_id)):
                valores = list(self.tree_itens.item(str(item_id), "values"))
                # Coluna status é a #6 (índice 6)
                if len(valores) > 6:
                    valores[6] = novo_status
                    self.tree_itens.item(str(item_id), values=valores)
        self.root.after(0, _up)

    def _finalizar_estado_botoes(self):
        self.em_execucao = False
        self.pausado = False
        self.cancelar_solicitado = False

        # Verifica se ainda restam itens pendentes para alterar o texto do botão
        itens_restantes = [it for it in self.itens_carregados if it.get("status") != "Preenchido"]
        itens_ja_feitos = [it for it in self.itens_carregados if it.get("status") == "Preenchido"]

        if itens_ja_feitos and itens_restantes:
            self.btn_iniciar.config(
                state="normal",
                text=f"▶ CONTINUAR PREENCHIMENTO ({len(itens_restantes)} restantes)"
            )
        else:
            self.btn_iniciar.config(
                state="normal",
                text="▶ INICIAR PREENCHIMENTO NA MI04"
            )

        self.btn_pausar.config(state="disabled", text="⏸ PAUSAR")
        self.btn_cancelar.config(state="disabled")


def main():
    root = tk.Tk()
    app = SistemaInventarioMI04(root)
    root.mainloop()


if __name__ == "__main__":
    main()

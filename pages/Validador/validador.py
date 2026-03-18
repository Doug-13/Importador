# -*- coding: utf-8 -*-
import os
import json
import unicodedata
from datetime import datetime

import pandas as pd
import psycopg2
from psycopg2 import sql

import tkinter as tk
from tkinter import filedialog, messagebox
import tkinter.font as tkfont

import customtkinter as ctk
from PIL import Image

# ============================================================
#  APP: Validador de Planilha (SEM Atividade / SEM Mapeamento)
#  - Fluxo:
#     1) Seleciona planilha + aba + linhas
#     2) Valida (service validate_planilha se existir; senão fallback)
# ============================================================

# =================== Config Básica ===================
APP_TITLE = "Validador de Planilha de Migração"
APP_MIN_SIZE = (1080, 760)

CAMINHO_JSON = r"C:\Migracao_New\dadosBanco\dadosBanco.json"

SUCCESS_IMG = r"C:\Migracao_New\Assets\success.png"
ERROR_IMG   = r"C:\Migracao_New\Assets\error.png"

SETTINGS_JSON = os.path.join(os.path.dirname(CAMINHO_JSON), "config_validador.json")
DEFAULT_SETTINGS = {
    "appearance": "Dark",
    "treat_warnings_as_errors": True,
    "show_only_errors": True,
    "verbose_log": False
}

def load_settings():
    s = DEFAULT_SETTINGS.copy()
    try:
        if os.path.exists(SETTINGS_JSON):
            with open(SETTINGS_JSON, "r", encoding="utf-8") as f:
                s.update(json.load(f))
    except Exception:
        pass
    return s

def save_settings(s):
    try:
        os.makedirs(os.path.dirname(SETTINGS_JSON), exist_ok=True)
        with open(SETTINGS_JSON, "w", encoding="utf-8") as f:
            json.dump(s, f, indent=2, ensure_ascii=False)
    except Exception:
        pass

VERBOSE_LOG = False
SHOW_ONLY_ERRORS = True
TREAT_WARNINGS_AS_ERRORS = True

projetos_dict = {}   # "SIGLA - NOME" -> id_projeto
processos_dict = {}  # nome -> id_processo


# =================== Utilidades gerais ===================
def normalizar(valor):
    if valor is None:
        return ''
    try:
        if pd.isna(valor):
            return ''
    except Exception:
        pass
    valor = str(valor).strip().casefold()
    valor = unicodedata.normalize('NFKD', valor)
    valor = ''.join([c for c in valor if not unicodedata.combining(c)])
    return ' '.join(valor.split())

def carregar_bancos_salvos():
    if os.path.exists(CAMINHO_JSON) and os.path.getsize(CAMINHO_JSON) > 0:
        with open(CAMINHO_JSON, "r", encoding="utf-8") as f:
            try:
                return json.load(f)
            except json.JSONDecodeError:
                return {}
    return {}

def salvar_bancos(bancos_dict):
    os.makedirs(os.path.dirname(CAMINHO_JSON), exist_ok=True)
    with open(CAMINHO_JSON, "w", encoding="utf-8") as f:
        json.dump(bancos_dict, f, indent=4, ensure_ascii=False)


# =================== Helpers de Log (compatível com CTkTextbox) ===================
def _inner_text_widget(text_widget):
    return getattr(text_widget, "_textbox", text_widget)

def text_log_configure_tags(text_widget):
    try:
        tw = _inner_text_widget(text_widget)
        tw.tag_configure("info",  foreground="#1F618D")
        tw.tag_configure("warn",  foreground="#B9770E")
        tw.tag_configure("error", foreground="#C0392B")
        tw.tag_configure("ok",    foreground="#117A65")
    except Exception:
        pass

def text_log_insert(text_widget, msg, tag="info"):
    if SHOW_ONLY_ERRORS and not VERBOSE_LOG and tag not in ("warn", "error"):
        return
    tw = _inner_text_widget(text_widget)
    try:
        tw.insert("end", msg, (tag,))
    except Exception:
        tw.insert("end", msg)
    if not str(msg).endswith("\n"):
        tw.insert("end", "\n")
    tw.see("end")

def text_log_delete(text_widget):
    tw = _inner_text_widget(text_widget)
    tw.delete("1.0", "end")


# =================== Exportações ===================
def exportar_erros(erros, parent):
    caminho = filedialog.asksaveasfilename(
        parent=parent,
        defaultextension=".xlsx",
        filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
        title="Salvar erros/avisos"
    )
    if not caminho:
        return
    df = pd.DataFrame(erros)
    try:
        if caminho.lower().endswith(".csv"):
            df.to_csv(caminho, index=False, encoding="utf-8-sig")
        else:
            df.to_excel(caminho, index=False)
        messagebox.showinfo("Exportação Concluída", f"Arquivo salvo em:\n{caminho}", parent=parent)
    except Exception as e:
        messagebox.showerror("Erro ao Exportar", str(e), parent=parent)

def exportar_log(text_widget, parent):
    try:
        tw = _inner_text_widget(text_widget)
        conteudo = tw.get("1.0", "end").strip()
    except Exception:
        conteudo = ""

    if not conteudo:
        messagebox.showinfo("Exportar log", "Não há conteúdo no log para exportar.", parent=parent)
        return

    caminho = filedialog.asksaveasfilename(
        parent=parent,
        defaultextension=".txt",
        filetypes=[("Texto", "*.txt"), ("Log", "*.log")],
        title="Salvar log de execução"
    )
    if not caminho:
        return

    with open(caminho, "w", encoding="utf-8") as f:
        f.write(conteudo)

    messagebox.showinfo("Exportação Concluída", f"Log salvo em:\n{caminho}", parent=parent)

def exportar_log_csv(text_widget, parent):
    try:
        tw = _inner_text_widget(text_widget)
        conteudo = tw.get("1.0", "end").strip()
    except Exception:
        conteudo = ""

    if not conteudo:
        messagebox.showinfo("Exportar log", "Não há conteúdo no log para exportar.", parent=parent)
        return

    caminho = filedialog.asksaveasfilename(
        parent=parent,
        defaultextension=".csv",
        filetypes=[("CSV", "*.csv")],
        title="Salvar log (CSV)"
    )
    if not caminho:
        return

    def _nivel_from_line(line: str) -> str:
        s = (line or "").lstrip()
        if s.startswith("❌"):
            return "ERROR"
        if s.startswith("⚠️"):
            return "WARN"
        if s.startswith(("✓", "✅")):
            return "OK"
        if s.startswith(("▶", "🔎", "🔐", "☁️", "🧪", "💾", "🔗")):
            return "INFO"
        return "INFO"

    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    linhas = [ln.strip() for ln in conteudo.splitlines() if ln.strip()]
    rows = []
    for ln in linhas:
        rows.append({
            "data_hora": agora,
            "nivel": _nivel_from_line(ln),
            "mensagem": ln
        })

    df = pd.DataFrame(rows)

    try:
        # UTF-8-SIG ajuda a abrir acentos/emoji no Excel
        df.to_csv(caminho, index=False, encoding="utf-8-sig")
        messagebox.showinfo("Exportação Concluída", f"Log (CSV) salvo em:\n{caminho}", parent=parent)
    except Exception as e:
        messagebox.showerror("Erro ao Exportar", str(e), parent=parent)


# =================== Dialogs Modernos ===================
def _fix_to_front(win, parent):
    try:
        win.transient(parent)
        win.lift()
        win.attributes("-topmost", True)
        win.after(150, lambda: win.attributes("-topmost", False))
        win.grab_set()
        win.focus_force()
    except Exception:
        pass

def mostrar_imagem_sucesso(parent):
    win = ctk.CTkToplevel(parent)
    win.title("Processamento Concluído")
    win.resizable(False, False)
    _fix_to_front(win, parent)

    frame = ctk.CTkFrame(win, corner_radius=12, fg_color=("gray95", "gray12"))
    frame.pack(fill="both", expand=True, padx=20, pady=20)

    if os.path.exists(SUCCESS_IMG):
        img = Image.open(SUCCESS_IMG).resize((260, 260), Image.Resampling.LANCZOS)
        cimg = ctk.CTkImage(light_image=img, dark_image=img, size=(260, 260))
        ctk.CTkLabel(frame, image=cimg, text="").pack(pady=(0, 10))
    else:
        ctk.CTkLabel(frame, text="✓", font=ctk.CTkFont(size=72, weight="bold")).pack()

    ctk.CTkLabel(frame, text="Planilha validada sem erros!",
                 font=ctk.CTkFont(size=14, weight="bold")).pack(pady=(4, 12))
    ctk.CTkButton(frame, text="Fechar", command=win.destroy).pack()

def mostrar_imagem_erro(parent, erros, text_log_widget=None):
    win = ctk.CTkToplevel(parent)
    win.title("Erros Encontrados")
    win.resizable(False, False)
    _fix_to_front(win, parent)

    frame = ctk.CTkFrame(win, corner_radius=12, fg_color=("gray95", "gray12"))
    frame.pack(fill="both", expand=True, padx=20, pady=20)

    if os.path.exists(ERROR_IMG):
        img = Image.open(ERROR_IMG).resize((260, 260), Image.Resampling.LANCZOS)
        cimg = ctk.CTkImage(light_image=img, dark_image=img, size=(260, 260))
        ctk.CTkLabel(frame, image=cimg, text="").pack(pady=(0, 10))
    else:
        ctk.CTkLabel(frame, text="✗", font=ctk.CTkFont(size=72, weight="bold")).pack()

    ctk.CTkLabel(
        frame,
        text=f"Foram encontrados {len(erros)} item(ns) (erros/avisos)!",
        font=ctk.CTkFont(size=14, weight="bold")
    ).pack(pady=(4, 12))

    btns = ctk.CTkFrame(frame, fg_color="transparent")
    btns.pack(pady=(6, 0))
    ctk.CTkButton(btns, text="Exportar Erros",
                  command=lambda: [exportar_erros(erros, parent), win.destroy()]).grid(row=0, column=0, padx=(0, 8))
    ctk.CTkButton(btns, text="Exportar Log (TXT)",
                  command=lambda: exportar_log(text_log_widget or getattr(parent, "text_output", None), parent)
                  ).grid(row=0, column=1, padx=(0, 8))
    ctk.CTkButton(btns, text="Fechar", command=win.destroy).grid(row=0, column=2)


# =================== Validação (service se existir; fallback se não) ===================
try:
    # Ajuste este import conforme seu projeto real
    from pages.verificador.services.validator import validate_planilha  # type: ignore
except Exception:
    validate_planilha = None

def _fallback_validate_planilha(caminho_planilha, db_config, projeto_id, start_row, header_row, sheet_name, processo_id=None):
    df = pd.read_excel(
        caminho_planilha,
        sheet_name=sheet_name if sheet_name else 0,
        header=max(0, header_row - 1)
    )

    excel_first_data_row = header_row + 1
    slice_start = max(0, start_row - excel_first_data_row)
    df_dados = df.iloc[slice_start:].reset_index(drop=True)

    class _Item:
        def __init__(self, tipo, linha, coluna, valor, mensagem):
            self.tipo = tipo
            self.linha = linha
            self.coluna = coluna
            self.valor = valor
            self.mensagem = mensagem

    class _Result:
        def __init__(self, df_dados):
            self.df_dados = df_dados
            self.erros = []
            self.avisos = []

    return _Result(df_dados)


# =================== Aplicação (CustomTkinter) ===================
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.minsize(*APP_MIN_SIZE)
        self.geometry(f"{APP_MIN_SIZE[0]}x{APP_MIN_SIZE[1]}+120+60")

        self.settings = load_settings()
        ctk.set_appearance_mode(self.settings.get("appearance", "Dark").lower())
        ctk.set_default_color_theme("blue")

        globals()["TREAT_WARNINGS_AS_ERRORS"] = bool(self.settings.get("treat_warnings_as_errors", True))
        globals()["SHOW_ONLY_ERRORS"]        = bool(self.settings.get("show_only_errors", True))
        globals()["VERBOSE_LOG"]             = bool(self.settings.get("verbose_log", False))

        self.bancos_salvos = carregar_bancos_salvos()
        self.current_banco_name = None
        self.current_config = None

        self._last_errors = []
        self.var_start_row  = tk.IntVar(value=3)
        self.var_header_row = tk.IntVar(value=2)
        self.sheet_names = []

        self.grid_columnconfigure(0, weight=0, minsize=340)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=0)

        self.sidebar   = self._build_sidebar()
        self.main_area = self._build_main()
        self.statusbar = self._build_statusbar()

        self.bind("<Control-o>", lambda e: self._selecionar_arquivo())
        self.bind("<F5>",        lambda e: self._iniciar_validacao())

        self._fill_bancos_dropdown()

    # =================== UI ===================
    def _build_sidebar(self):
        side = ctk.CTkFrame(self, corner_radius=0, fg_color=("gray96", "gray10"))
        side.grid(row=0, column=0, sticky="nsew")
        side.grid_rowconfigure(20, weight=1)

        ctk.CTkLabel(side, text="Empresa / Conexão",
                     font=ctk.CTkFont(size=14, weight="bold")).grid(row=0, column=0, sticky="w", padx=14, pady=(14, 8))

        self.dd_bancos = ctk.CTkComboBox(side, values=[], state="readonly",
                                         command=lambda v: self._carregar_config())
        self.dd_bancos.grid(row=1, column=0, sticky="ew", padx=14)

        btns = ctk.CTkFrame(side, fg_color="transparent")
        btns.grid(row=2, column=0, sticky="ew", padx=14, pady=(10, 10))
        btns.grid_columnconfigure((0, 1, 2), weight=1)

        ctk.CTkButton(btns, text="Novo acesso…",
                      command=lambda: self._abrir_editor_acesso(novo=True)).grid(row=0, column=0, sticky="ew", padx=(0, 6))
        ctk.CTkButton(btns, text="Editar acesso…",
                      command=lambda: self._abrir_editor_acesso()).grid(row=0, column=1, sticky="ew", padx=(0, 6))
        ctk.CTkButton(btns, text="Buscar Projetos",
                      command=self._buscar_projetos).grid(row=0, column=2, sticky="ew")

        ctk.CTkLabel(side, text="Projeto").grid(row=3, column=0, sticky="w", padx=14)
        self.dd_projetos = ctk.CTkComboBox(side, values=["Nenhum projeto"], state="readonly",
                                           command=lambda v: self._on_projeto_selected())
        self.dd_projetos.set("Nenhum projeto")
        self.dd_projetos.grid(row=4, column=0, sticky="ew", padx=14)

        # ✅ Mantive Processo (caso sua validação dependa)
        ctk.CTkLabel(side, text="Processo (opcional)").grid(row=5, column=0, sticky="w", padx=14, pady=(8, 0))
        self.dd_processos = ctk.CTkComboBox(side, values=["Selecione um projeto"], state="readonly",
                                            command=lambda v: self._on_processo_selected())
        self.dd_processos.set("Selecione um projeto")
        self.dd_processos.grid(row=6, column=0, sticky="ew", padx=14)

        ctk.CTkButton(side, text="Recarregar Processos", command=self._carregar_processos)\
            .grid(row=7, column=0, sticky="ew", padx=14, pady=(8, 8))

        # ✅ REMOVIDO: Atividade

        ctk.CTkButton(side, text="Configurações", command=self._abrir_configuracoes)\
            .grid(row=11, column=0, sticky="ew", padx=14, pady=(8, 8))

        return side

    def _build_main(self):
        # ✅ defaults pedidos (header=1, start=2)
        try:
            self.var_header_row.set(1)
            self.var_start_row.set(2)
        except Exception:
            pass

        main = ctk.CTkFrame(self, corner_radius=0)
        main.grid(row=0, column=1, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(7, weight=1)

        head = ctk.CTkFrame(main, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=14, pady=(14, 8))
        ctk.CTkLabel(
            head,
            text="Arquivo de Planilha",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, sticky="w")

        sel = ctk.CTkFrame(main, fg_color="transparent")
        sel.grid(row=1, column=0, sticky="ew", padx=14, pady=(4, 8))
        sel.grid_columnconfigure(0, weight=1)

        self.entry_path = ctk.CTkEntry(sel, placeholder_text="Selecione um arquivo .xlsx")
        self.entry_path.grid(row=0, column=0, sticky="ew")

        ctk.CTkButton(sel, text="Selecionar…", command=self._selecionar_arquivo, width=160)\
            .grid(row=0, column=1, padx=(8, 0), sticky="e")

        sheet_row = ctk.CTkFrame(main, fg_color="transparent")
        sheet_row.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 8))
        sheet_row.grid_columnconfigure(3, weight=1)

        ctk.CTkLabel(sheet_row, text="Aba:").grid(row=0, column=0, sticky="w")
        self.dd_sheets = ctk.CTkComboBox(sheet_row, values=[], state="readonly", width=240)
        self.dd_sheets.grid(row=0, column=1, padx=(8, 16), sticky="w")

        ctk.CTkButton(sheet_row, text="Recarregar abas", command=self._recarregar_abas, width=160)\
            .grid(row=0, column=2, sticky="w")

        self.input_font = tkfont.Font(family="Segoe UI", size=12)

        # ---- Linha do cabeçalho (min 1)
        row_a = ctk.CTkFrame(main, fg_color="transparent")
        row_a.grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 8))
        ctk.CTkLabel(row_a, text="Linha do cabeçalho (nomeinterno):").grid(row=0, column=0, sticky="w")

        self.spin_header = tk.Spinbox(
            row_a,
            from_=1,              # ✅ mínimo 1
            to=1000000,
            width=8,
            textvariable=self.var_header_row,
            font=self.input_font
        )
        self.spin_header.grid(row=0, column=1, padx=(8, 16))

        # ---- Linha inicial (dados) (min 2)
        row_b = ctk.CTkFrame(main, fg_color="transparent")
        row_b.grid(row=4, column=0, sticky="ew", padx=14, pady=(0, 8))
        ctk.CTkLabel(row_b, text="Linha inicial (dados):").grid(row=0, column=0, sticky="w")

        self.spin_start = tk.Spinbox(
            row_b,
            from_=2,              # ✅ mínimo 2
            to=1000000,
            width=8,
            textvariable=self.var_start_row,
            font=self.input_font
        )
        self.spin_start.grid(row=0, column=1, padx=(8, 16))

        ctk.CTkLabel(row_b, text="(deve ser ≥ cabeçalho+1)").grid(row=0, column=2, sticky="w")

        # ---- Log
        ctk.CTkLabel(main, text="Log de Execução (somente erros/avisos)")\
            .grid(row=5, column=0, sticky="w", padx=14)

        log_frame = ctk.CTkFrame(main)
        log_frame.grid(row=7, column=0, sticky="nsew", padx=14, pady=(4, 8))
        log_frame.grid_rowconfigure(0, weight=1)
        log_frame.grid_columnconfigure(0, weight=1)

        self.text_output = ctk.CTkTextbox(
            log_frame,
            wrap="word",
            font=ctk.CTkFont(family="Consolas", size=11)
        )
        self.text_output.grid(row=0, column=0, sticky="nsew")
        text_log_configure_tags(self.text_output)

        # ---- AÇÕES (2 linhas, barra não domina)
        BTN_W = 190

        actions = ctk.CTkFrame(main, fg_color="transparent")
        actions.grid(row=8, column=0, sticky="ew", padx=14, pady=(8, 12))

        # Linha 0: [progress (expande)] [validar (fixo)]
        actions.grid_columnconfigure(0, weight=1)   # progress expande
        actions.grid_columnconfigure(1, weight=0)   # botão fica do tamanho dele

        # Linha 1: botões (cada um em sua coluna; última expande “sobra” se precisar)
        for c in range(0, 6):
            actions.grid_columnconfigure(c, weight=0)
        actions.grid_columnconfigure(5, weight=1)

        self.progress = ctk.CTkProgressBar(actions, height=12)
        self.progress.grid(row=0, column=0, sticky="ew", padx=(0, 10), pady=(0, 6))
        self.progress.set(0.0)

        self.btn_validar = ctk.CTkButton(
            actions,
            text="Iniciar Validação (F5)",
            command=self._iniciar_validacao,
            width=BTN_W
        )
        self.btn_validar.grid(row=0, column=1, sticky="e", pady=(0, 6))

        self.btn_export_log = ctk.CTkButton(
            actions,
            text="Exportar Log (TXT)",
            command=lambda: exportar_log(self.text_output, self),
            width=BTN_W
        )
        self.btn_export_log.grid(row=1, column=0, sticky="w", padx=(0, 8))

        self.btn_export_log_csv = ctk.CTkButton(
            actions,
            text="Exportar Log (CSV)",
            command=lambda: exportar_log_csv(self.text_output, self),
            width=BTN_W
        )
        self.btn_export_log_csv.grid(row=1, column=1, sticky="w", padx=(0, 8))

        self.btn_export_erros = ctk.CTkButton(
            actions,
            text="Exportar Erros (Excel)",
            state="disabled",
            command=self._exportar_erros_da_memoria,
            width=BTN_W
        )
        self.btn_export_erros.grid(row=1, column=2, sticky="w", padx=(0, 8))

        # ✅ AGORA SIM: cria o botão antes de usar
        self.btn_clear = ctk.CTkButton(
            actions,
            text="Limpar",
            command=self._limpar_formulario,
            width=BTN_W
        )
        self.btn_clear.grid(row=1, column=3, sticky="w")

        self._hide_export_buttons()
        return main


    def _build_statusbar(self):
        bar = ctk.CTkFrame(self, height=34, corner_radius=0, fg_color=("gray95", "gray12"))
        bar.grid(row=1, column=0, columnspan=2, sticky="ew")
        bar.grid_columnconfigure(0, weight=1)
        self.lbl_status = ctk.CTkLabel(bar, text="Pronto.")
        self.lbl_status.grid(row=0, column=0, sticky="w", padx=12, pady=6)
        return bar

    def _set_status(self, txt):
        self.lbl_status.configure(text=txt)

    # =================== Conexões ===================
    def _obter_config_atual(self):
        if not self.current_banco_name:
            return None
        return self.bancos_salvos.get(self.current_banco_name)

    def _fill_bancos_dropdown(self):
        nomes = list(self.bancos_salvos.keys())
        self.dd_bancos.configure(values=nomes)
        if nomes:
            self.dd_bancos.set(nomes[0])
            self._carregar_config()
        else:
            self.dd_bancos.set("")

    def _carregar_config(self):
        nome = self.dd_bancos.get().strip()
        if not nome:
            self.current_banco_name = None
            self.current_config = None
            self._set_status("Nenhuma conexão selecionada.")
            return
        if nome in self.bancos_salvos:
            self.current_banco_name = nome
            self.current_config = self.bancos_salvos[nome]
            if isinstance(self.current_config, dict) and "projeto" in self.current_config:
                try:
                    self.dd_projetos.set(self.current_config.get("projeto") or "Nenhum projeto")
                except Exception:
                    pass
            self._set_status(f"Conexão selecionada: {nome}")
            try:
                self._carregar_processos(restore_only=True)
            except Exception:
                pass
        else:
            self.current_banco_name = None
            self.current_config = None
            self._set_status("Conexão inválida.")

    # =================== Resolver tabela/colunas (case-insensitive) ===================
    def _find_table(self, cur, candidates):
        cur.execute("""
            SELECT table_name
            FROM information_schema.tables
            WHERE table_schema='public'
        """)
        all_tables = [r[0] for r in cur.fetchall()]
        lookup = {t.lower(): t for t in all_tables}
        for c in candidates:
            if c.lower() in lookup:
                return lookup[c.lower()]
        for t in all_tables:
            if t.lower() in [c.lower() for c in candidates]:
                return t
        return None

    def _has_col(self, cur, table_name, col_name):
        cur.execute("""
            SELECT 1
            FROM information_schema.columns
            WHERE table_schema='public'
              AND table_name=%s
              AND lower(column_name)=lower(%s)
            LIMIT 1
        """, (table_name, col_name))
        return cur.fetchone() is not None

    def _pick_col(self, cur, table_name, candidates, label):
        for c in candidates:
            if self._has_col(cur, table_name, c):
                cur.execute("""
                    SELECT column_name
                    FROM information_schema.columns
                    WHERE table_schema='public'
                      AND table_name=%s
                      AND lower(column_name)=lower(%s)
                    LIMIT 1
                """, (table_name, c))
                r = cur.fetchone()
                return r[0] if r else c
        raise Exception(f"Coluna '{label}' não encontrada na tabela '{table_name}'.")

    # =================== Botões helpers ===================
    def _hide_export_buttons(self):
        if hasattr(self, "btn_export_log"):
            self.btn_export_log.grid_remove()
        if hasattr(self, "btn_export_log_csv"):
            self.btn_export_log_csv.grid_remove()
        if hasattr(self, "btn_export_erros"):
            self.btn_export_erros.grid_remove()

    def _show_export_buttons(self):
        if hasattr(self, "btn_export_log"):
            self.btn_export_log.grid()
        if hasattr(self, "btn_export_log_csv"):
            self.btn_export_log_csv.grid()
        if hasattr(self, "btn_export_erros"):
            self.btn_export_erros.grid()


    def _exportar_erros_da_memoria(self):
        if getattr(self, "_last_errors", None):
            exportar_erros(self._last_errors, self)
        else:
            messagebox.showinfo("Exportar erros", "Nenhum erro de validação disponível para exportar.", parent=self)

    # =================== Selects ===================
    def _on_projeto_selected(self):
        if self.current_banco_name:
            cfg = self._obter_config_atual() or {}
            cfg["projeto"] = self.dd_projetos.get()
            self.bancos_salvos[self.current_banco_name] = cfg
            salvar_bancos(self.bancos_salvos)
        try:
            self._carregar_processos()
        except Exception:
            pass

    def _on_processo_selected(self):
        if self.current_banco_name:
            cfg = self._obter_config_atual() or {}
            cfg["processo"] = self.dd_processos.get()
            self.bancos_salvos[self.current_banco_name] = cfg
            salvar_bancos(self.bancos_salvos)
        try:
            self._set_status(f"Processo selecionado: {self.dd_processos.get()}")
        except Exception:
            pass

    def _carregar_processos(self, restore_only=False):
        try:
            if restore_only and self.dd_processos.cget("values"):
                cfg = self._obter_config_atual() or {}
                saved = (cfg or {}).get("processo")
                if saved and saved in self.dd_processos.cget("values"):
                    self.dd_processos.set(saved)
                return
        except Exception:
            pass

        config = self._obter_config_atual()
        if not config:
            try:
                self.dd_processos.configure(values=["Selecione uma conexão"])
                self.dd_processos.set("Selecione uma conexão")
            except Exception:
                pass
            return

        projeto_str = self.dd_projetos.get()
        if projeto_str not in projetos_dict:
            try:
                self.dd_processos.configure(values=["Selecione um projeto"])
                self.dd_processos.set("Selecione um projeto")
            except Exception:
                pass
            return
        projeto_id = projetos_dict[projeto_str]

        db_config = {k: config.get(k) for k in ("host", "port", "user", "password", "dbname")}
        try:
            with psycopg2.connect(**db_config) as conn:
                df = pd.read_sql(
                    'SELECT id_processo, nome FROM "Processos" WHERE id_projeto = %s ORDER BY nome',
                    conn,
                    params=(projeto_id,)
                )

            valores = []
            processos_dict.clear()
            for _, row in df.iterrows():
                nome = row.get("nome")
                idp = row.get("id_processo")
                if nome is None:
                    continue
                valores.append(nome)
                processos_dict[nome] = int(idp)

            if not valores:
                self.dd_processos.configure(values=["Nenhum processo encontrado"])
                self.dd_processos.set("Nenhum processo encontrado")
                self._set_status("Nenhum processo encontrado.")
                return

            self.dd_processos.configure(values=valores)
            cfg = self._obter_config_atual() or {}
            saved = cfg.get("processo")
            if saved and saved in valores:
                self.dd_processos.set(saved)
            else:
                self.dd_processos.set(valores[0])
                if self.current_banco_name:
                    cfg["processo"] = valores[0]
                    self.bancos_salvos[self.current_banco_name] = cfg
                    salvar_bancos(self.bancos_salvos)

            self._set_status(f"{len(valores)} processo(s) carregado(s).")

        except Exception as e:
            self.dd_processos.configure(values=[f"Erro: {e}"])
            self.dd_processos.set(f"Erro: {e}")

    # =================== Arquivo ===================
    def _selecionar_arquivo(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos os arquivos", "*.*")],
            title="Selecionar planilha",
            parent=self
        )
        if path:
            self.entry_path.delete(0, "end")
            self.entry_path.insert(0, path)
            self._set_status(f"Arquivo selecionado: {os.path.basename(path)}")
            self._recarregar_abas()

    def _recarregar_abas(self):
        caminho = self.entry_path.get()
        if not caminho or not os.path.exists(caminho):
            messagebox.showwarning("Atenção", "Selecione um arquivo de planilha primeiro.", parent=self)
            return
        try:
            xls = pd.ExcelFile(caminho)
            self.sheet_names = xls.sheet_names
            self.dd_sheets.configure(values=self.sheet_names)
            if self.sheet_names and not self.dd_sheets.get():
                self.dd_sheets.set(self.sheet_names[0])
            self._set_status(f"{len(self.sheet_names)} aba(s) encontrada(s).")
        except PermissionError:
            messagebox.showerror(
                "Erro",
                "Não foi possível abrir a planilha (permissão negada).\n"
                "Feche o arquivo no Excel/OneDrive e tente novamente, ou copie-o para uma pasta local (ex.: C:\\Temp).",
                parent=self
            )
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível listar as abas:\n{e}", parent=self)

    # =================== Projetos ===================
    def _buscar_projetos(self):
        config = self._obter_config_atual()
        if not config:
            messagebox.showwarning("Atenção", "Selecione ou crie uma conexão primeiro.", parent=self)
            return

        conn_cfg = {k: config.get(k) for k in ("host", "port", "user", "password", "dbname")}
        try:
            with psycopg2.connect(**conn_cfg) as conn:
                cursor = conn.cursor()
                cursor.execute('SELECT id_projeto, sigla, nome FROM "Projetos" ORDER BY sigla')
                projetos = cursor.fetchall()

            menu_vals = []
            projetos_dict.clear()
            for id_projeto, sigla, nome in projetos:
                label = f"{sigla} - {nome}"
                projetos_dict[label] = int(id_projeto)
                menu_vals.append(label)

            if not menu_vals:
                raise ValueError("Nenhum projeto encontrado.")

            self.dd_projetos.configure(values=menu_vals)
            self.dd_projetos.set(menu_vals[0])

            self.current_config = self._obter_config_atual() or {}
            self.current_config["projeto"] = self.dd_projetos.get()
            self.bancos_salvos[self.current_banco_name] = self.current_config
            salvar_bancos(self.bancos_salvos)

            try:
                self._carregar_processos(restore_only=True)
            except Exception:
                pass

            self._set_status(f"{len(menu_vals)} projeto(s) carregado(s).")
        except Exception as e:
            messagebox.showerror("Erro ao buscar projetos", str(e), parent=self)

    # =================== Limpar ===================
    def _limpar_formulario(self):
        self.entry_path.delete(0, "end")
        self.dd_sheets.configure(values=[])
        self.dd_sheets.set("")
        self.sheet_names = []

        self.var_header_row.set(1)  # ✅
        self.var_start_row.set(2)   # ✅

        text_log_delete(self.text_output)
        self.progress.set(0.0)

        self._last_errors = []
        self.btn_export_erros.configure(state="disabled")
        self._hide_export_buttons()
        self._set_status("Pronto.")


    # =================== VALIDACAO ===================
    def _iniciar_validacao(self):
        self.progress.set(0.10)
        self._set_status("Iniciando validação…")
        self._hide_export_buttons()

        config = self._obter_config_atual()
        if not config:
            messagebox.showwarning("Atenção", "Selecione ou crie uma conexão primeiro.", parent=self)
            self.progress.set(0.0)
            return

        db_config = {k: config.get(k) for k in ("host", "port", "user", "password", "dbname")}
        projeto_str = self.dd_projetos.get()

        try:
            if projeto_str not in projetos_dict:
                raise Exception("Projeto selecionado inválido. Clique em 'Buscar Projetos' e selecione novamente.")
            projeto_id = projetos_dict[projeto_str]

            caminho = self.entry_path.get()
            if not caminho or not os.path.exists(caminho):
                raise Exception("Selecione um arquivo de planilha válido.")

            self.progress.set(0.35)
            self.update_idletasks()

            header_row = int(self.var_header_row.get() or 2)
            start_row  = int(self.var_start_row.get() or (header_row + 1))
            sheet = self.dd_sheets.get() if self.dd_sheets.get() else 0

            # processo é opcional (se sua validação precisar)
            processo_id = processos_dict.get(self.dd_processos.get()) if self.dd_processos.get() else None

            text_log_delete(self.text_output)

            if validate_planilha:
                # tenta passar processo_id se o service aceitar, sem quebrar se não aceitar
                try:
                    result = validate_planilha(
                        caminho_planilha=caminho,
                        db_config=db_config,
                        projeto_id=projeto_id,
                        processo_id=processo_id,
                        start_row=start_row,
                        header_row=header_row,
                        sheet_name=sheet
                    )
                except TypeError:
                    result = validate_planilha(
                        caminho_planilha=caminho,
                        db_config=db_config,
                        projeto_id=projeto_id,
                        start_row=start_row,
                        header_row=header_row,
                        sheet_name=sheet
                    )
            else:
                result = _fallback_validate_planilha(
                    caminho_planilha=caminho,
                    db_config=db_config,
                    projeto_id=projeto_id,
                    processo_id=processo_id,
                    start_row=start_row,
                    header_row=header_row,
                    sheet_name=sheet
                )

            # Built-ins/colunas técnicas que não viram aviso (ex.: path_name)
            builtin_norm = {normalizar(x) for x in [
                "Revisão", "Revisao",
                "NomeDocumento",
                "DataRevisão", "DataRevisao",
                "Indice",
                "Arquivo",
                "path_name",
            ]}

            for a in getattr(result, "avisos", []):
                col = getattr(a, "coluna", "")
                if normalizar(col) in builtin_norm:
                    continue
                linha = getattr(a, "linha", None)
                msg   = getattr(a, "mensagem", "")
                if linha:
                    text_log_insert(self.text_output, f"⚠️ Linha {linha}, Coluna '{col}': {msg}", "warn")
                else:
                    text_log_insert(self.text_output, f"⚠️ Coluna '{col}': {msg}", "warn")

            for e in getattr(result, "erros", []):
                text_log_insert(
                    self.text_output,
                    f"❌ Linha {getattr(e,'linha',None)}, Coluna '{getattr(e,'coluna','')}': Valor '{getattr(e,'valor','')}' → {getattr(e,'mensagem','')}",
                    "error"
                )

            avisos_filtrados = []
            for a in getattr(result, "avisos", []):
                col = getattr(a, "coluna", "")
                if normalizar(col) in builtin_norm:
                    continue
                avisos_filtrados.append(a)

            erros_total = list(getattr(result, "erros", [])) + (list(avisos_filtrados) if TREAT_WARNINGS_AS_ERRORS else [])

            self._last_errors = [
                {"Tipo": getattr(i, "tipo", ""), "Linha": getattr(i, "linha", None), "Coluna": getattr(i, "coluna", ""), "Valor": getattr(i, "valor", ""), "Erro": getattr(i, "mensagem", "")}
                for i in erros_total
            ]
            self.btn_export_erros.configure(state=("normal" if erros_total else "disabled"))

            if not erros_total:
                mostrar_imagem_sucesso(self)
                text_log_insert(self.text_output, "✓ Validação concluída sem erros.", "ok")
            else:
                mostrar_imagem_erro(self, self._last_errors, text_log_widget=self.text_output)

            self._show_export_buttons()
            self.progress.set(1.0)
            self._set_status("Validação concluída.")
        except Exception as e:
            self.progress.set(0.0)
            messagebox.showerror("Erro", f"Erro ao iniciar validação:\n{e}", parent=self)
            self._set_status("Erro na validação.")

    # =================== Configurações ===================
    def _abrir_configuracoes(self):
        win = ctk.CTkToplevel(self)
        win.title("Configurações")
        win.resizable(False, False)
        _fix_to_front(win, self)

        frm = ctk.CTkFrame(win)
        frm.pack(fill="both", expand=True, padx=16, pady=16)
        frm.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(frm, text="Tema:").grid(row=0, column=0, sticky="w", pady=(0, 8))
        opt = ctk.CTkOptionMenu(frm, values=["System", "Light", "Dark"])
        opt.set(self.settings.get("appearance", "Dark"))
        opt.grid(row=0, column=1, sticky="ew", pady=(0, 8))

        self.var_cfg_warn_as_err = tk.BooleanVar(value=bool(self.settings.get("treat_warnings_as_errors", True)))
        self.var_cfg_show_only   = tk.BooleanVar(value=bool(self.settings.get("show_only_errors", True)))
        self.var_cfg_verbose     = tk.BooleanVar(value=bool(self.settings.get("verbose_log", False)))

        ctk.CTkSwitch(frm, text="Tratar avisos como erro",
                      variable=self.var_cfg_warn_as_err).grid(row=1, column=0, columnspan=2, sticky="w", pady=6)
        ctk.CTkSwitch(frm, text="Mostrar somente erros/avisos no log",
                      variable=self.var_cfg_show_only).grid(row=2, column=0, columnspan=2, sticky="w", pady=6)
        ctk.CTkSwitch(frm, text="Log verboso",
                      variable=self.var_cfg_verbose).grid(row=3, column=0, columnspan=2, sticky="w", pady=6)

        btns = ctk.CTkFrame(frm, fg_color="transparent")
        btns.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        btns.grid_columnconfigure((0, 1), weight=1)

        def salvar():
            mode = opt.get()
            ctk.set_appearance_mode(mode.lower())
            self.settings["appearance"] = mode
            self.settings["treat_warnings_as_errors"] = bool(self.var_cfg_warn_as_err.get())
            self.settings["show_only_errors"] = bool(self.var_cfg_show_only.get())
            self.settings["verbose_log"] = bool(self.var_cfg_verbose.get())
            save_settings(self.settings)

            globals()["TREAT_WARNINGS_AS_ERRORS"] = self.settings["treat_warnings_as_errors"]
            globals()["SHOW_ONLY_ERRORS"]        = self.settings["show_only_errors"]
            globals()["VERBOSE_LOG"]             = self.settings["verbose_log"]

            win.destroy()

        ctk.CTkButton(btns, text="Cancelar", command=win.destroy).grid(row=0, column=0, sticky="ew", padx=(0, 6))
        ctk.CTkButton(btns, text="Salvar", command=salvar).grid(row=0, column=1, sticky="ew")

    # =================== Editor de Acesso ===================
    def _abrir_editor_acesso(self, novo=False):
        win = ctk.CTkToplevel(self)
        win.title("Novo acesso" if novo else f"Editar acesso: {self.current_banco_name or ''}")
        win.resizable(False, False)
        _fix_to_front(win, self)

        frm = ctk.CTkFrame(win)
        frm.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(frm, text="Nome da conexão (empresa):").grid(row=0, column=0, sticky="w")
        ent_nome = ctk.CTkEntry(frm, width=360)
        ent_nome.grid(row=0, column=1, sticky="ew", pady=(0, 8))

        def mk_row(i, rotulo, secret=False):
            ctk.CTkLabel(frm, text=rotulo + ":").grid(row=i, column=0, sticky="w")
            e = ctk.CTkEntry(frm, width=360, show="•" if secret else None)
            e.grid(row=i, column=1, sticky="ew", pady=(0, 8))
            return e

        ent_host = mk_row(1, "Host")
        ent_port = mk_row(2, "Porta")
        ent_user = mk_row(3, "Usuário")
        ent_pass = mk_row(4, "Senha", secret=True)
        ent_db   = mk_row(5, "Banco")

        ctk.CTkLabel(frm, text="Projeto (opcional):").grid(row=6, column=0, sticky="w")
        ent_proj = ctk.CTkEntry(frm, width=360)
        ent_proj.grid(row=6, column=1, sticky="ew", pady=(0, 8))

        if not novo:
            cfg = self._obter_config_atual() or {}
            ent_nome.insert(0, self.current_banco_name or "")
            ent_nome.configure(state="disabled")
            if cfg:
                ent_host.insert(0, cfg.get("host", ""))
                ent_port.insert(0, str(cfg.get("port", "")))
                ent_user.insert(0, cfg.get("user", ""))
                ent_pass.insert(0, cfg.get("password", ""))
                ent_db.insert(0, cfg.get("dbname", ""))
                ent_proj.insert(0, cfg.get("projeto", ""))

        btns = ctk.CTkFrame(frm, fg_color="transparent")
        btns.grid(row=11, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        btns.grid_columnconfigure((0, 1), weight=1)

        def salvar():
            nome = ent_nome.get().strip()
            if not nome:
                messagebox.showwarning("Atenção", "Informe um nome para a conexão.", parent=win)
                return

            cfg = {
                "host": ent_host.get().strip(),
                "port": int(ent_port.get().strip() or 5432),
                "user": ent_user.get().strip(),
                "password": ent_pass.get().strip(),
                "dbname": ent_db.get().strip(),
            }
            if ent_proj.get().strip():
                cfg["projeto"] = ent_proj.get().strip()

            if not cfg["host"] or not cfg["user"] or not cfg["dbname"]:
                messagebox.showwarning("Atenção", "Host, Usuário e Banco são obrigatórios.", parent=win)
                return

            bancos = carregar_bancos_salvos()
            bancos[nome] = cfg
            salvar_bancos(bancos)

            self.bancos_salvos = bancos
            self.dd_bancos.configure(values=list(self.bancos_salvos.keys()))
            self.dd_bancos.set(nome)
            self._carregar_config()
            self._set_status(f"Conexão '{nome}' salva.")
            win.destroy()

        ctk.CTkButton(btns, text="Cancelar", command=win.destroy).grid(row=0, column=0, sticky="ew", padx=(0, 6))
        ctk.CTkButton(btns, text="Salvar", command=salvar).grid(row=0, column=1, sticky="ew")


# =================== Execução ===================
if __name__ == "__main__":
    app = App()
    app.mainloop()

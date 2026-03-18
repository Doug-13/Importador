import os
import re
import json
import unicodedata
from datetime import datetime, timedelta
import time
import uuid

import pandas as pd
import psycopg2
from psycopg2 import sql
import traceback

import tkinter as tk
from tkinter import filedialog, messagebox
import tkinter.font as tkfont
import hashlib

import customtkinter as ctk
from PIL import Image

import mimetypes
from azure.storage.blob import BlobServiceClient, ContentSettings

import boto3
from botocore.exceptions import BotoCoreError, ClientError

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import threading
import queue


# ============================================================
#  APP: Verificador + Mapeamento de Colunas + Migração no Banco (POSTGRES)
#  - Fluxo:
#     1) Seleciona planilha + aba + linhas
#     2) Valida (service validate_planilha se existir, senão fallback simples)
#     3) Se ok -> habilita botão "Mapear colunas"
#     4) Usuário mapeia colunas planilha -> metadados do banco (com Built-ins)
#     5) Migrar no banco:
#         - solicita LOGIN (sem senha)
#         - valida no Postgres: ativo=true e services=true
#         - migra documentos/revisões/instâncias/metadados/indice
#         - (opcional) upload do arquivo local (path_name) para Azure Blob com regra do nome do blob:
#             (id_arquivo//1000) + '/' + id_arquivo + lower(ext)
#           * Para aplicar a regra, o id_arquivo precisa existir.
#             Aqui tentamos extrair id_arquivo do nome do arquivo (ex: 1234.pdf, arq_1234.PDF).
# ============================================================


# =================== Config Básica ===================
APP_TITLE = " VALIDADOR DE DADOS + IMPORTADOR"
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

projetos_dict = {}
processos_dict = {}   # nome -> id_processo
atividades_dict = {}  # nome -> id_bpmelemento (para o processo selecionado)


# =================== Azure Helpers ===================
def _sanitize_blob_path(p: str) -> str:
    p = (p or "").replace("\\", "/")
    p = p.replace(":", "")
    return p.strip("/")


def md5_hex_hifen_from_bytes(data: bytes) -> str:
    h = hashlib.md5(data).hexdigest().upper()  # 32 chars
    # vira "AA-BB-CC-..."
    return "-".join(h[i:i+2] for i in range(0, len(h), 2))

def read_file_bytes(local_path: str) -> bytes:
    with open(local_path, "rb") as f:
        return f.read()

def upload_file_to_azure(
    *,
    connection_string: str,
    container_name: str,
    local_path: str,
    blob_name: str | None = None,
    overwrite: bool = True,
):
    local_path = (local_path or "").strip().strip('"')
    if not local_path:
        return {"ok": False, "reason": "path_name vazio", "local_path": local_path, "blob_name": None}

    if not os.path.exists(local_path):
        return {"ok": False, "reason": "Arquivo não encontrado no caminho informado", "local_path": local_path, "blob_name": None}

    if not os.path.isfile(local_path):
        return {"ok": False, "reason": "Caminho não é arquivo", "local_path": local_path, "blob_name": None}

    if not blob_name:
        return {"ok": False, "reason": "blob_name não informado", "local_path": local_path, "blob_name": None}

    blob_name = _sanitize_blob_path(blob_name)

    content_type, _ = mimetypes.guess_type(local_path)
    if not content_type:
        content_type = "application/octet-stream"

    try:
        bsc = BlobServiceClient.from_connection_string(connection_string)
        container = bsc.get_container_client(container_name)

        try:
            container.create_container()
        except Exception:
            pass

        blob = container.get_blob_client(blob_name)

        with open(local_path, "rb") as f:
            blob.upload_blob(
                f,
                overwrite=overwrite,
                content_settings=ContentSettings(content_type=content_type),
            )

        return {"ok": True, "reason": None, "local_path": local_path, "blob_name": blob_name}

    except Exception as e:
        return {"ok": False, "reason": f"Erro ao enviar para Azure: {e}", "local_path": local_path, "blob_name": blob_name}


def ext_from_path(path_name: str) -> str:
    ext = os.path.splitext(path_name or "")[1].strip().lower()
    if ext and not ext.startswith("."):
        ext = "." + ext
    return ext

def extract_id_arquivo_from_filename(path_name: str):
    base = os.path.basename(path_name or "").strip()
    name, _ext = os.path.splitext(base)

    if name.isdigit():
        return int(name)

    nums = re.findall(r"\d+", name)
    if nums:
        return int(nums[-1])

    return None

def blob_name_por_regra(id_arquivo: int, extensao: str) -> str:
    ida = int(id_arquivo)
    ext = (extensao or "").strip().lower()
    if ext and not ext.startswith("."):
        ext = "." + ext
    if not ext:
        raise ValueError("extensão vazia")
    return f"{ida // 1000}/{ida}{ext}"

# =================== S3 Helpers ===================
def _sanitize_s3_key(p: str) -> str:
    # S3 key SEM começar com "/"
    p = (p or "").replace("\\", "/").strip()
    while p.startswith("/"):
        p = p[1:]
    return p

def build_s3_key(prefix_container: str, id_arquivo: int, extensao: str) -> str:
    rel = blob_name_por_regra(id_arquivo, extensao)  # ex: "1/1894.pdf"
    pref = _sanitize_s3_key(prefix_container)
    rel  = _sanitize_s3_key(rel)
    return f"{pref}/{rel}" if pref else rel

def upload_file_to_s3(
    *,
    access_key: str,
    secret_access_key: str,
    bucket_name: str,
    region_name: str,
    local_path: str,
    key_name: str,
    verify: bool = True,
):
    local_path = (local_path or "").strip().strip('"')
    if not local_path:
        return {"ok": False, "reason": "path_name vazio", "local_path": local_path, "key_name": None}

    if not os.path.exists(local_path):
        return {"ok": False, "reason": "Arquivo não encontrado no caminho informado", "local_path": local_path, "key_name": None}

    if not os.path.isfile(local_path):
        return {"ok": False, "reason": "Caminho não é arquivo", "local_path": local_path, "key_name": None}

    if not key_name:
        return {"ok": False, "reason": "key_name não informado", "local_path": local_path, "key_name": None}

    key_name = _sanitize_s3_key(key_name)

    content_type, _ = mimetypes.guess_type(local_path)
    if not content_type:
        content_type = "application/octet-stream"

    try:
        s3 = boto3.client(
            "s3",
            aws_access_key_id=access_key,
            aws_secret_access_key=secret_access_key,
            region_name=region_name,
        )

        s3.upload_file(
            local_path,
            bucket_name,
            key_name,
            ExtraArgs={"ContentType": content_type},
        )

        out = {"ok": True, "reason": None, "local_path": local_path, "key_name": key_name}

        if verify:
            h = s3.head_object(Bucket=bucket_name, Key=key_name)
            out["etag"] = h.get("ETag")
            out["size"] = h.get("ContentLength")
            out["last_modified"] = str(h.get("LastModified"))

        return out

    except ClientError as e:
        try:
            return {"ok": False, "reason": str(e), "aws": e.response, "local_path": local_path, "key_name": key_name}
        except Exception:
            return {"ok": False, "reason": str(e), "local_path": local_path, "key_name": key_name}
    except BotoCoreError as e:
        return {"ok": False, "reason": str(e), "local_path": local_path, "key_name": key_name}
    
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
    rows = [{"data_hora": agora, "nivel": _nivel_from_line(ln), "mensagem": ln} for ln in linhas]
    df = pd.DataFrame(rows)

    try:
        df.to_csv(caminho, index=False, encoding="utf-8-sig")
        messagebox.showinfo("Exportação Concluída", f"Log (CSV) salvo em:\n{caminho}", parent=parent)
    except Exception as e:
        messagebox.showerror("Erro ao Exportar", str(e), parent=parent)

def exportar_relatorio_importacao_excel(rows, parent):
    if not rows:
        messagebox.showinfo("Relatório", "Não há dados de relatório para exportar.", parent=parent)
        return

    caminho = filedialog.asksaveasfilename(
        parent=parent,
        defaultextension=".xlsx",
        filetypes=[("Excel", "*.xlsx")],
        title="Salvar relatório de importação"
    )
    if not caminho:
        return

    df = pd.DataFrame(rows)

    # ✅ ordena colunas (se existirem)
    prefer = [
        "data_hora", "status", "linha_excel",
        "nome_documento", "revisao",
        "id_documento", "id_revisao", "id_arquivo",
        "azure", "container", "blob_name",
        "hash_md5", "tamanho_bytes",
        "path_name",
        "mensagem",
    ]
    cols = [c for c in prefer if c in df.columns] + [c for c in df.columns if c not in prefer]
    df = df[cols]

    try:
        df.to_excel(caminho, index=False)
        messagebox.showinfo("Relatório", f"Relatório salvo em:\n{caminho}", parent=parent)
    except Exception as e:
        messagebox.showerror("Relatório", f"Erro ao salvar relatório:\n{e}", parent=parent)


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
    # ✅ se já existir uma janela de sucesso aberta, fecha antes
    try:
        old = getattr(parent, "_win_sucesso", None)
        if old and old.winfo_exists():
            old.destroy()
    except Exception:
        pass

    win = ctk.CTkToplevel(parent)
    win.title("Processamento Concluído")
    win.resizable(False, False)
    _fix_to_front(win, parent)

    # ✅ guarda referência para fechar depois (no final da importação)
    try:
        parent._win_sucesso = win
    except Exception:
        pass

    # ✅ se usuário fechar no X, limpa a referência
    def _on_close():
        try:
            if getattr(parent, "_win_sucesso", None) is win:
                parent._win_sucesso = None
        except Exception:
            pass
        try:
            win.destroy()
        except Exception:
            pass

    try:
        win.protocol("WM_DELETE_WINDOW", _on_close)
    except Exception:
        pass

    frame = ctk.CTkFrame(win, corner_radius=12, fg_color=("gray95", "gray12"))
    frame.pack(fill="both", expand=True, padx=20, pady=20)

    if os.path.exists(SUCCESS_IMG):
        img = Image.open(SUCCESS_IMG).resize((260, 260), Image.Resampling.LANCZOS)
        cimg = ctk.CTkImage(light_image=img, dark_image=img, size=(260, 260))
        ctk.CTkLabel(frame, image=cimg, text="").pack(pady=(0, 10))
    else:
        ctk.CTkLabel(frame, text="✓", font=ctk.CTkFont(size=72, weight="bold")).pack()

    ctk.CTkLabel(
        frame,
        text="Documento processado sem erros!",
        font=ctk.CTkFont(size=14, weight="bold")
    ).pack(pady=(4, 12))

    ctk.CTkButton(frame, text="Fechar", command=_on_close).pack()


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
    from pages.verificador.services.validator import validate_planilha  # type: ignore
except Exception:
    validate_planilha = None

def _fallback_validate_planilha(caminho_planilha, db_config, projeto_id, start_row, header_row, sheet_name):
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

        # ===================== Janela =====================
        self.title(APP_TITLE)
        self.minsize(*APP_MIN_SIZE)
        self.geometry(f"{APP_MIN_SIZE[0]}x{APP_MIN_SIZE[1]}+120+60")

        # ===================== Settings =====================
        self.settings = load_settings()
        ctk.set_appearance_mode(self.settings.get("appearance", "Dark").lower())
        ctk.set_default_color_theme("blue")

        globals()["TREAT_WARNINGS_AS_ERRORS"] = bool(self.settings.get("treat_warnings_as_errors", True))
        globals()["SHOW_ONLY_ERRORS"]        = bool(self.settings.get("show_only_errors", True))
        globals()["VERBOSE_LOG"]             = bool(self.settings.get("verbose_log", False))

        # ===================== Estado / Cache =====================
        self.bancos_salvos = carregar_bancos_salvos()
        self.current_banco_name = None
        self.current_config = None

        self._last_errors = []
        self._already_imported = False

        self.var_start_row  = tk.IntVar(value=3)
        self.var_header_row = tk.IntVar(value=2)
        self.var_checkpoint_every = tk.IntVar(value=5)  # opções: 1,3,5,10

        self.sheet_names = []

        self._validated_df = None
        self._validated_db_config = None
        self._validated_projeto = None
        self._validated_start_row = None
        self._validated_header_row = None

        self._mapping = {}
        self.metas_banco = []

        # ✅ trava contra clique duplo / reentrância de migração
        self._mig_is_running = False

        # ✅ lock real (único) para proteger self._import_report_rows em threads
        self._report_lock = threading.Lock()

        # ✅ lock para serializar criação de documentos/revisões entre workers
        # Evita race condition (TOCTOU) quando múltiplas threads processam o mesmo doc
        self._doc_rev_lock = threading.Lock()

        # ===================== UI Queue (THREAD-SAFE) =====================
        self._ui_q = queue.Queue()

        # ✅ Agenda consumo contínuo da fila (não bloqueia UI)
        self.after(100, self._drain_ui_queue)

        # ===================== Layout =====================
        self.grid_columnconfigure(0, weight=0, minsize=340)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=0)

        self.sidebar   = self._build_sidebar()
        self.main_area = self._build_main()
        self.statusbar = self._build_statusbar()

        # ✅ cancelamento de migração (thread-safe)
        self._mig_cancel_event = threading.Event()
        self._mig_runtime = None  # vai guardar filas/threads enquanto a migração roda

        # ===================== Atalhos =====================
        self.bind("<Control-o>", lambda e: self._selecionar_arquivo())
        self.bind("<F5>",        lambda e: self._iniciar_validacao())

        # ===================== Startup =====================
        self._fill_bancos_dropdown()

    def _agora_str(self) -> str:
        return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def _file_debug_log_path(self, caminho_planilha: str) -> str:
        base_dir = os.path.dirname(caminho_planilha or "") or "."
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        return os.path.join(base_dir, f"debug_upload_{ts}.log")

    def _parse_connstringstorage(self, raw: str) -> dict:
        """
        Parseia connstringstorage no formato:
        accessKey=...;secretKey=...;bucket=...;region=...

        Retorna dict com chaves normalizadas:
        {"access_key": "...", "secret_key": "...", "bucket": "...", "region": "..."}
        """
        raw = (raw or "").strip()
        if not raw:
            return {}

        parts = [p.strip() for p in raw.split(";") if p.strip()]
        kv = {}
        for p in parts:
            if "=" not in p:
                continue
            k, v = p.split("=", 1)
            k = (k or "").strip().casefold()
            v = (v or "").strip()
            if not k:
                continue
            kv[k] = v

        # aceita variações de nome
        access = kv.get("accesskey") or kv.get("access_key") or kv.get("aws_access_key_id")
        secret = kv.get("secretkey") or kv.get("secret_key") or kv.get("aws_secret_access_key")
        bucket = kv.get("bucket")
        region = kv.get("region") or kv.get("regionname") or kv.get("region_name")

        out = {}
        if access: out["access_key"] = access
        if secret: out["secret_key"] = secret
        if bucket: out["bucket"] = bucket
        if region: out["region"] = region
        return out

    def _file_debug_log(self, path_log: str, line: str):
        try:
            os.makedirs(os.path.dirname(path_log) or ".", exist_ok=True)
            with open(path_log, "a", encoding="utf-8") as f:
                f.write(line.rstrip() + "\n")
        except Exception:
            pass


    def _fmt_bool(self, b: bool) -> str:
        return "SIM" if bool(b) else "NAO"

    def _get_storage_from_servidor(self, db_conn_kwargs: dict) -> dict:
        """
        Lê tabela Servidor e retorna config de storage.
        - Se connstringstorage tiver accessKey/secretKey/bucket/region => backend = 's3'
        - Se connstringstorage for Azure => backend = 'azure'
        - Caso contrário => backend = 'none'
        """
        out = {
            "tipostorage": 0,
            "backend": "none",
            "azure_connection_string": "",
            "s3": {},
            "raw": {},
        }

        def _is_azure_connstr(s: str) -> bool:
            s = (s or "").strip()
            return ("DefaultEndpointsProtocol=" in s and "AccountName=" in s and "AccountKey=" in s)

        try:
            with psycopg2.connect(**db_conn_kwargs) as conn:
                with conn.cursor() as cur:
                    t_srv = self._find_table(cur, ["Servidor", "servidor", "SERVIDOR"])
                    if not t_srv:
                        out["raw"]["error"] = "Tabela Servidor não encontrada."
                        return out

                    # tenta id para ordenar
                    col_id = None
                    for cand in ("id", "ID", "id_servidor", "ID_Servidor"):
                        if self._has_col(cur, t_srv, cand):
                            col_id = self._pick_col(cur, t_srv, [cand], cand)
                            break

                    col_tip = self._pick_col(
                        cur, t_srv,
                        ["tipostorage", "tipoStorage", "tipo_storage", "TIPOSTORAGE"],
                        "tipostorage"
                    )
                    col_conn = self._pick_col(
                        cur, t_srv,
                        ["connstringstorage", "connStringStorage", "connstring_storage", "CONNSTRINGSTORAGE"],
                        "connstringstorage"
                    )

                    if col_id:
                        q = sql.SQL("SELECT {idc}, {tip}, {conn} FROM {t} ORDER BY {idc} DESC LIMIT 1").format(
                            idc=sql.Identifier(col_id),
                            tip=sql.Identifier(col_tip),
                            conn=sql.Identifier(col_conn),
                            t=sql.Identifier(t_srv),
                        )
                        cur.execute(q)
                        row = cur.fetchone()
                        if not row:
                            out["raw"]["error"] = "Tabela Servidor está vazia."
                            return out
                        out["raw"]["id"] = row[0]
                        tipostorage = row[1]
                        connstringstorage = row[2]
                    else:
                        q = sql.SQL("SELECT {tip}, {conn} FROM {t} LIMIT 1").format(
                            tip=sql.Identifier(col_tip),
                            conn=sql.Identifier(col_conn),
                            t=sql.Identifier(t_srv),
                        )
                        cur.execute(q)
                        row = cur.fetchone()
                        if not row:
                            out["raw"]["error"] = "Tabela Servidor está vazia."
                            return out
                        tipostorage = row[0]
                        connstringstorage = row[1]

                    try:
                        out["tipostorage"] = int(tipostorage or 0)
                    except Exception:
                        out["tipostorage"] = 0

                    conn_str = (connstringstorage or "").strip()
                    out["raw"]["connstringstorage_len"] = len(conn_str)

                    # ✅ Azure?
                    if _is_azure_connstr(conn_str):
                        out["backend"] = "azure"
                        out["azure_connection_string"] = conn_str
                        return out

                    # ✅ S3 no formato accessKey=...;secretKey=...;bucket=...;region=...
                    s3 = self._parse_connstringstorage(conn_str)
                    if s3.get("access_key") and s3.get("secret_key") and s3.get("bucket") and s3.get("region"):
                        out["backend"] = "s3"
                        out["s3"] = s3
                        out["raw"]["diag"] = "S3 detectado via connstringstorage (kv ';')."
                        return out

                    out["backend"] = "none"
                    out["raw"]["diag"] = "connstringstorage não reconhecido (nem Azure, nem S3 kv)."
                    out["raw"]["preview"] = conn_str[:120]
                    return out

        except Exception as e:
            out["backend"] = "none"
            out["raw"]["error"] = str(e)
            return out
                
        
    def _checkpoint_txt_path(self, caminho_planilha: str, sheet=None) -> str:
        """
        Salva o checkpoint TXT no MESMO diretório da planilha, com nome:
        Empresa - Projeto - Processo.txt
        """
        # pasta da planilha
        base_dir = os.path.dirname(caminho_planilha or "") or "."

        empresa = (self.current_banco_name or "").strip() or "Empresa"
        projeto = (self.dd_projetos.get() or "").strip() or "Projeto"
        processo = (self.dd_processos.get() or "").strip() or "Processo"

        # se o projeto vier "SIGLA - Nome", pode deixar assim ou só SIGLA (opcional)
        # projeto = projeto.split("-", 1)[0].strip() if "-" in projeto else projeto

        def _safe_filename(s: str) -> str:
            s = str(s or "").strip()
            # remove caracteres inválidos no Windows: \ / : * ? " < > |
            s = re.sub(r'[\\/:*?"<>|]+', "-", s)
            # normaliza espaços e hífens
            s = re.sub(r"\s+", " ", s).strip()
            return s[:180] if len(s) > 180 else s  # evita nome gigante

        nome_txt = f"{_safe_filename(empresa)} - {_safe_filename(projeto)} - {_safe_filename(processo)}.txt"
        return os.path.join(base_dir, nome_txt)

    def _parse_s3_connstring(self, connstring: str) -> dict | None:
        """
        Tenta interpretar connstringstorage para S3.
        Aceita:
        1) JSON: {"access_key":"...","secret_key":"...","bucket":"...","region":"...","session_token":""}
        2) key=value;key=value;...
            Ex: AWS_ACCESS_KEY_ID=...;AWS_SECRET_ACCESS_KEY=...;AWS_REGION=sa-east-1;AWS_BUCKET=meubucket;
        """
        s = (connstring or "").strip()
        if not s:
            return None

        # 1) JSON
        if s.startswith("{") and s.endswith("}"):
            try:
                obj = json.loads(s)
                return {
                    "access_key": (obj.get("access_key") or obj.get("AWS_ACCESS_KEY_ID") or "").strip(),
                    "secret_key": (obj.get("secret_key") or obj.get("AWS_SECRET_ACCESS_KEY") or "").strip(),
                    "bucket":     (obj.get("bucket") or obj.get("AWS_BUCKET") or obj.get("S3_BUCKET") or "").strip(),
                    "region":     (obj.get("region") or obj.get("AWS_REGION") or obj.get("S3_REGION") or "").strip(),
                    "session_token": (obj.get("session_token") or obj.get("AWS_SESSION_TOKEN") or None),
                }
            except Exception:
                return None

        # 2) key=value;key=value
        pairs = {}
        for part in s.split(";"):
            part = part.strip()
            if not part or "=" not in part:
                continue
            k, v = part.split("=", 1)
            pairs[k.strip().casefold()] = v.strip()

        if not pairs:
            return None

        def pick(*keys):
            for k in keys:
                v = pairs.get(k.casefold())
                if v:
                    return v.strip()
            return ""

        return {
            "access_key": pick("aws_access_key_id", "s3_access_key", "access_key", "accesskey"),
            "secret_key": pick("aws_secret_access_key", "s3_secret_access_key", "secret_key", "secretaccesskey"),
            "bucket":     pick("aws_bucket", "s3_bucket", "bucket"),
            "region":     pick("aws_region", "s3_region", "region"),
            "session_token": pick("aws_session_token", "s3_session_token", "session_token") or None,
        }
        
    def _load_checkpoint_txt_keys(self, txt_path: str) -> set[str]:
        """
        Retorna um set com chaves "NomeDocumento (Rev XX)" já registradas.
        """
        keys = set()
        if not txt_path or not os.path.exists(txt_path):
            return keys

        try:
            with open(txt_path, "r", encoding="utf-8", errors="ignore") as f:
                for line in f:
                    line = line.strip()
                    if not line or line.lower().startswith("nome documento"):
                        continue
                    parts = [p.strip() for p in line.split("|")]
                    if len(parts) >= 1 and parts[0]:
                        keys.add(parts[0])
        except Exception:
            pass
        return keys
# =================== Paralelismo Migração + Excel Writer ===================

    _STOP = object()

    def _txt_writer_thread(
        self,
        *,
        txt_path: str,
        q_txt: "queue.Queue",
        checkpoint_every: int,
        win_parent,
    ):
        """
        ÚNICA thread que abre/escreve no TXT.
        Recebe msgs:
        {"type":"MARK","key":str,"status":str,"dt":str}
        {"type":"STOP"}
        Escreve:
        Nome documento | Importacao | Importacao_DataHora
        """
        def log(msg, tag="warn"):
            self._ui_log(msg, tag)

        try:
            os.makedirs(os.path.dirname(txt_path) or ".", exist_ok=True)

            is_new = (not os.path.exists(txt_path)) or (os.path.getsize(txt_path) == 0)

            # abre UMA vez e mantém aberto
            with open(txt_path, "a", encoding="utf-8", buffering=1) as f:
                if is_new:
                    f.write("Nome documento | Importacao | Importacao_DataHora\n")

                pendentes = 0

                while True:
                    msg = q_txt.get()
                    if msg is self._STOP or (isinstance(msg, dict) and msg.get("type") == "STOP"):
                        break
                    if not isinstance(msg, dict) or msg.get("type") != "MARK":
                        continue

                    key = (msg.get("key") or "").strip()
                    status = (msg.get("status") or "").strip()
                    dt_str = (msg.get("dt") or self._agora_str()).strip()
                    if not key:
                        continue

                    # escreve linha
                    f.write(f"{key} | {status} | {dt_str}\n")

                    pendentes += 1
                    if pendentes >= checkpoint_every:
                        try:
                            f.flush()
                        except Exception:
                            pass
                        pendentes = 0
                        log(f"📝 Checkpoint TXT: flush (a cada {checkpoint_every})", "warn")

                # flush final
                try:
                    f.flush()
                except Exception:
                    pass
                log("📝 Checkpoint TXT final: flush.", "warn")

        except Exception as e:
            tb = traceback.format_exc()
            log(f"❌ TXT writer falhou: {e}\n{tb}", "error")
            try:
                self._ui_errorbox("TXT", f"Falha ao salvar TXT:\n{e}", parent=win_parent)
            except Exception:
                pass

    def _ui_log(self, msg, tag="warn"):
        self._ui_q.put(("log", msg, tag))

    def _ui_errorbox(self, title, msg, parent=None):
        self._ui_q.put(("msgbox", "error", title, msg, parent))
        
    def _ui_warnbox(self, title, msg, parent=None):
        self._ui_q.put(("msgbox", "warning", title, msg, parent))

    def _ui_infobox(self, title, msg, parent=None):
        self._ui_q.put(("msgbox", "info", title, msg, parent))

    def _ui_call(self, fn):
        """Agenda execução de uma função na thread do Tk."""
        self._ui_q.put(("call", fn))
        
    def _ui_barrier(self, timeout=10):
        """
        Bloqueia a thread atual até o Tk processar tudo que estava na fila antes.
        Útil para garantir que logs e updates de UI foram renderizados antes de mostrar "Concluído".
        """
        ev = threading.Event()
        self._ui_call(lambda: ev.set())
        ev.wait(timeout)

    def _resolve_s3_prefix(self, cfg: dict, id_projeto: int) -> str:
        """
        Resolve o prefixo/pasta do S3.
        Regra:
        - Usa CONTAINER_BASE/container_base se existir.
        - Senão usa AZURE_CONTAINER/azure_container (compat).
        - Se o valor já vier como "container2" (já com o id), mantém.
        - Se vier só "container", concatena id => "container2".
        """
        base = self._cfg_get_any(cfg, "CONTAINER_BASE", "container_base", "AZURE_CONTAINER", "azure_container").strip()
        if not base:
            return ""

        # Se já terminou com o id_projeto, assume que já está resolvido (ex: "container2")
        suf = str(int(id_projeto))
        if base.endswith(suf):
            return base

        # Caso contrário, concatena (ex: "container" + 2 => "container2")
        return f"{base}{int(id_projeto)}"

    def _drain_ui_queue(self):
        try:
            while True:
                item = self._ui_q.get_nowait()
                kind = item[0]

                if kind == "log":
                    _, msg, tag = item
                    text_log_insert(self.text_output, msg, tag)

                elif kind == "msgbox":
                    # ("msgbox", level, title, msg, parent)
                    _, level, title, msg, parent = item
                    parent = parent or self
                    try:
                        if level == "error":
                            messagebox.showerror(title, msg, parent=parent)
                        elif level == "warning":
                            messagebox.showwarning(title, msg, parent=parent)
                        else:
                            messagebox.showinfo(title, msg, parent=parent)
                    except Exception:
                        # fallback sem parent
                        if level == "error":
                            messagebox.showerror(title, msg)
                        elif level == "warning":
                            messagebox.showwarning(title, msg)
                        else:
                            messagebox.showinfo(title, msg)

                elif kind == "call":
                    # ("call", callable)
                    _, fn = item
                    try:
                        fn()
                    except Exception:
                        pass

        except queue.Empty:
            pass

        self.after(100, self._drain_ui_queue)


    def _fmt_hms(self, seconds: float | int) -> str:
        try:
            s = int(max(0, round(float(seconds))))
        except Exception:
            s = 0
        h, rem = divmod(s, 3600)
        m, s2 = divmod(rem, 60)
        return f"{h:02d}:{m:02d}:{s2:02d}"

    def _update_migration_perf_ui(
        self,
        *,
        done: int,
        total: int,
        docs_per_min: float | None,
        elapsed_s: float,
        eta_s: float | None,
        finish_dt: datetime | None,
    ):
        def _apply():
                try:
                    if not (hasattr(self, "lbl_mig_rate_val") and self.lbl_mig_rate_val.winfo_exists()):
                        return

                    # ✅ NOVO: migrados
                    if hasattr(self, "lbl_mig_done_val") and self.lbl_mig_done_val.winfo_exists():
                        self.lbl_mig_done_val.configure(text=f"{int(done)}/{int(total)}")

                    rate_txt = "--" if not docs_per_min or docs_per_min <= 0 else f"{docs_per_min:.1f}"
                    elapsed_txt = self._fmt_hms(elapsed_s)

                    if eta_s is None or eta_s <= 0 or finish_dt is None:
                        concl_txt = "--"
                        eta_txt = "--"
                    else:
                        concl_txt = finish_dt.strftime("%d/%m %H:%M:%S")
                        eta_txt = self._fmt_hms(eta_s)

                    self.lbl_mig_rate_val.configure(text=rate_txt)
                    self.lbl_mig_elapsed_val.configure(text=elapsed_txt)
                    self.lbl_mig_eta_val.configure(text=f"{concl_txt}\nETA {eta_txt}")
                except Exception:
                    pass

        try:
            self._ui_call(_apply)
        except Exception:
            pass


    def _set_mig_controls(self, running: bool):
        """Habilita/Desabilita botões de Migração (UI thread)."""
        def _apply():
            try:
                if hasattr(self, "btn_mig_start") and self.btn_mig_start.winfo_exists():
                    self.btn_mig_start.configure(state=("disabled" if running else "normal"))
                if hasattr(self, "btn_mig_stop") and self.btn_mig_stop.winfo_exists():
                    self.btn_mig_stop.configure(state=("normal" if running else "disabled"))
                    self.btn_mig_stop.configure(text=("Parar (cancelando…)" if (running and self._mig_cancel_event.is_set()) else "Parar"))
            except Exception:
                pass
        self._ui_call(_apply)

    def _cancel_migration(self):
        """Solicita cancelamento (soft-cancel)."""
        if not getattr(self, "_mig_is_running", False):
            self._ui_log("⚠️ Não há migração em andamento para cancelar.", "warn")
            return

        if self._mig_cancel_event.is_set():
            self._ui_log("⚠️ Cancelamento já solicitado…", "warn")
            return

        self._mig_cancel_event.set()
        self._ui_log("⛔ Cancelamento solicitado. Finalizando a linha atual e parando…", "warn")
        self._set_mig_controls(True)  # atualiza texto do botão

        # ✅ acorda workers se algum estiver travado no q_work.get()
        rt = getattr(self, "_mig_runtime", None)
        if isinstance(rt, dict):
            q_work = rt.get("q_work")
            workers_n = int(rt.get("workers_n") or 3)
            try:
                for _ in range(workers_n):
                    q_work.put_nowait(self._STOP)
            except Exception:
                pass
            
        
    def _reset_migration_perf_ui(self):
        self._update_migration_perf_ui(
            done=0,
            total=0,
            docs_per_min=None,
            elapsed_s=0,
            eta_s=None,
            finish_dt=None,
        )
        try:
            self._ui_call(lambda: self.lbl_mig_done_val.configure(text="0/--"))
        except Exception:
            pass
        
    def _mig_worker_thread(
        self,
        *,
        worker_id: int,
        q_work: "queue.Queue",
        q_txt: "queue.Queue",
        q_progress: "queue.Queue",
        db_conn_kwargs: dict,

        storage_backend: str,  # "s3" | "azure" | "none"

        # Azure
        azure_conn_str: str,
        azure_container_resolved: str,

        # S3
        s3_access_key: str,
        s3_secret_key: str,
        s3_bucket: str,
        s3_region: str,
        s3_prefix_container: str,

        col_path_name: str,
        col_nome: str,
        col_rev: str,
        col_data,
        col_ind,
        mapping_ok: dict,
        meta_by_nomeinterno: dict,
        config_ids: dict,
        usuario_login: str,
        projeto_str: str,
        processo_nome: str,
        atividade_nome: str,
        caminho_planilha: str,

        # ✅ NOVO: log forense por arquivo
        debug_upload_log: str,
    ):
        def log(msg, tag="warn"):
            self._ui_log(f"[W{worker_id}] {msg}", tag)

        nome = ""
        numRev = ""
        dt_conf = ""

        try:
            conn = psycopg2.connect(**db_conn_kwargs)
            cur = conn.cursor()

            while True:
                item = q_work.get()
                if item is self._STOP:
                    break

                if self._mig_cancel_event.is_set():
                    log("⛔ Cancelado: worker encerrando sem iniciar nova linha.", "warn")
                    break

                excel_line, row = item
                ts_linha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                dt_conf = self._agora_str()

                # helper de log em arquivo (não depende de UI)
                def flog(msg: str):
                    try:
                        keyctx = f"W{worker_id}|Linha {excel_line}|Doc='{nome}'|Rev='{numRev}'"
                    except Exception:
                        keyctx = f"W{worker_id}"
                    self._file_debug_log(debug_upload_log, f"[{self._agora_str()}] {keyctx} | {msg}")

                storage_flag = "OFF" if storage_backend == "none" else "NA"

                azure_flag = ""
                azure_blob_name = ""
                container_final_for_report = ""

                s3_flag = ""
                s3_bucket_for_report = ""
                s3_key_name = ""

                hash_md5 = ""
                file_size = ""
                path_local_for_report = ""
                id_arquivo_db = None
                up_reason = ""

                try:
                    cur.execute("SAVEPOINT sp_linha")

                    # ========= Nome / Rev =========
                    nome = self._to_json_value(row.get(col_nome))
                    nome = (str(nome).strip() if nome is not None else "")
                    if not nome:
                        with self._report_lock:
                            self._import_report_rows.append({
                                "data_hora": ts_linha,
                                "status": "SKIP",
                                "linha_excel": excel_line,
                                "nome_documento": "",
                                "revisao": "",
                                "mensagem": "NomeDocumento vazio",
                                "usuario": usuario_login,
                                "projeto": projeto_str,
                                "processo": processo_nome,
                                "atividade": atividade_nome,
                                "storage_backend": storage_backend,
                                "storage_flag": "SKIP",
                            })
                        cur.execute("RELEASE SAVEPOINT sp_linha")
                        q_progress.put(("DONE", 1))
                        continue

                    numRev = self._to_json_value(row.get(col_rev)) if col_rev else None
                    numRev = (str(numRev).strip() if numRev not in (None, "") else "00")

                    # ========= Data =========
                    dtv = self._to_json_value(row.get(col_data)) if col_data else None
                    if dtv:
                        try:
                            dataCriacao_dt = pd.to_datetime(dtv, errors="coerce")
                            dataCriacao_dt = dataCriacao_dt.to_pydatetime() if not pd.isna(dataCriacao_dt) else datetime.now()
                        except Exception:
                            dataCriacao_dt = datetime.now()
                    else:
                        dataCriacao_dt = datetime.now()

                    valorIndice = self._to_json_value(row.get(col_ind)) if col_ind else None

                    # ========= Campos =========
                    campos = {}
                    for col_planilha, nomeinterno_banco in (mapping_ok or {}).items():
                        ni_norm = str(nomeinterno_banco).strip().casefold()
                        if ni_norm in ("nomedocumento","revisão","revisao","datarevisão","datarevisao","indice","arquivo","path_name","importacao"):
                            continue
                        if col_planilha in row.index:
                            campos[str(nomeinterno_banco).strip()] = self._to_json_value(row.get(col_planilha))

                    # =========================================================
                    # ✅ LOG: backend efetivo
                    # =========================================================
                    flog(f"BACKEND backend={storage_backend}")

                    # =========================================================
                    # ✅ Upload: S3 / Azure / none (com DEBUG)
                    # =========================================================
                    if storage_backend == "none":
                        flog("UPLOAD_DISABLED backend=none (nenhum upload será tentado)")

                    if storage_backend in ("azure", "s3"):
                        path_local = self._to_json_value(row.get(col_path_name))
                        path_local = (str(path_local).strip().strip('"') if path_local not in (None, "") else "")
                        path_local_for_report = path_local

                        container_final_for_report = (s3_prefix_container or azure_container_resolved or "").strip()

                        flog(f"UPLOAD_START backend={storage_backend} container={container_final_for_report} path='{path_local}'")

                        if not path_local:
                            storage_flag = "SKIP"
                            flog("UPLOAD_SKIP reason=path_name_vazio")
                        else:
                            exists = os.path.exists(path_local)
                            isfile = os.path.isfile(path_local) if exists else False
                            flog(f"PATH_CHECK exists={self._fmt_bool(exists)} isfile={self._fmt_bool(isfile)}")

                            if (not exists) or (not isfile):
                                storage_flag = "FALHA"
                                flog("UPLOAD_FAIL reason=arquivo_nao_encontrado_ou_nao_arquivo")
                                raise Exception(f"Arquivo não encontrado: {path_local}")

                            ext = ext_from_path(path_local)
                            if not ext:
                                storage_flag = "SKIP"
                                flog("UPLOAD_SKIP reason=extensao_vazia")
                            else:
                                try:
                                    size_bytes = os.path.getsize(path_local)
                                except Exception:
                                    size_bytes = None
                                flog(f"FILE_INFO ext='{ext}' size={size_bytes}")

                                with open(path_local, "rb") as f:
                                    file_bytes = f.read()

                                file_size = len(file_bytes)
                                md5_hex = hashlib.md5(file_bytes).hexdigest().upper()
                                hash_md5 = "-".join(md5_hex[i:i+2] for i in range(0, len(md5_hex), 2))
                                nome_base = os.path.basename(path_local)

                                flog(f"MD5 size={file_size} md5={hash_md5} nome_base='{nome_base}'")

                                # cria Arquivos no banco
                                id_arquivo_db = self._criar_arquivo_no_banco_pg(
                                    cur,
                                    nome_arquivo=nome_base,
                                    extensao=ext,
                                    data_criacao_dt=dataCriacao_dt,
                                    id_usuario=int(config_ids["IdUsuario"]),
                                    valido=False,
                                    hash=hash_md5,
                                    tamanho=file_size,
                                    nome_container=container_final_for_report,
                                    descricao=nome_base,
                                    id_bpmelemento=int(config_ids["IdAtividade"]),
                                )
                                flog(f"DB_ARQUIVO_CREATED id_arquivo={id_arquivo_db}")

                                storage_obj_rel = blob_name_por_regra(id_arquivo_db, ext)

                                if storage_backend == "azure":
                                    azure_blob_name = storage_obj_rel
                                    flog(f"AZURE_PUT container='{azure_container_resolved}' blob='{azure_blob_name}'")

                                    up = upload_file_to_azure(
                                        connection_string=azure_conn_str,
                                        container_name=azure_container_resolved,
                                        local_path=path_local,
                                        blob_name=azure_blob_name,
                                        overwrite=True,
                                    )

                                    if not up["ok"]:
                                        storage_flag = "FALHA"
                                        azure_flag = "FALHA"
                                        up_reason = str(up.get("reason") or "")
                                        flog(f"AZURE_FAIL reason={up_reason}")
                                        raise Exception(up_reason or "Falha no upload Azure")
                                    else:
                                        storage_flag = "OK"
                                        azure_flag = "OK"
                                        flog("AZURE_OK")

                                elif storage_backend == "s3":
                                    s3_bucket_for_report = s3_bucket
                                    s3_key_name = build_s3_key(s3_prefix_container, id_arquivo_db, ext)

                                    flog(f"S3_PUT bucket='{s3_bucket}' region='{s3_region}' key='{s3_key_name}'")

                                    up = upload_file_to_s3(
                                        access_key=s3_access_key,
                                        secret_access_key=s3_secret_key,
                                        bucket_name=s3_bucket,
                                        region_name=s3_region,
                                        local_path=path_local,
                                        key_name=s3_key_name,
                                        verify=True,
                                    )

                                    if not up["ok"]:
                                        storage_flag = "FALHA"
                                        s3_flag = "FALHA"
                                        up_reason = str(up.get("reason") or "")
                                        flog(f"S3_FAIL reason={up_reason}")
                                        raise Exception(up_reason or "Falha no upload S3")
                                    else:
                                        storage_flag = "OK"
                                        s3_flag = "OK"
                                        flog(f"S3_OK etag={up.get('etag')} size={up.get('size')} last={up.get('last_modified')}")

                    # =========================================================
                    # ✅ Banco: documento/revisão/metadados
                    # Lock garante atomicidade entre threads: apenas uma thread por
                    # vez executa o bloco SELECT+INSERT para o mesmo documento.
                    # Isso evita race conditions (TOCTOU) que causavam duplicação.
                    # =========================================================
                    flog("LOCK_ACQUIRE aguardando _doc_rev_lock...")
                    with self._doc_rev_lock:
                        flog("LOCK_ACQUIRED executando criação doc/rev")
                        ret = self._criar_documento_no_banco_por_linha_pg(
                            cur,
                            nome=nome,
                            numRev=numRev,
                            dataCriacao_dt=dataCriacao_dt,
                            valorIndice=valorIndice,
                            campos_dict=campos,
                            meta_by_nomeinterno=meta_by_nomeinterno,
                            config_ids=config_ids,
                            excel_line=excel_line,
                        )

                        if id_arquivo_db:
                            self._vincular_arquivo_revisao_pg(cur, id_arquivo=int(id_arquivo_db), id_revisao=int(ret["idRevisao"]))
                            self._set_revisao_arquivo_atualizado(cur, id_revisao=int(ret["idRevisao"]), flag=True)

                        cur.execute("RELEASE SAVEPOINT sp_linha")
                        conn.commit()
                    flog("LOCK_RELEASED doc/rev criado com sucesso")

                    key = f"{str(nome).strip()} (Rev {str(numRev).strip()})"
                    if ret.get("doc_existed") and ret.get("rev_existed"):
                        # Documento e revisão já existiam → apenas arquivo adicionado
                        status_txt = "Atualizado"
                        status_report = "FILE_ONLY"
                        flog("RESULT modo=FILE_ONLY (doc+rev existiam, apenas arquivo adicionado)")
                    elif ret.get("doc_existed") and not ret.get("rev_existed"):
                        # Documento já existia, revisão foi criada agora
                        status_txt = "Atualizado rev"
                        status_report = "NOVA_REVISAO"
                        flog("RESULT modo=NOVA_REVISAO (doc existia, revisão criada)")
                    else:
                        # Documento e revisão criados agora
                        status_txt = "Sim"
                        status_report = "OK"
                        flog("RESULT modo=NOVO (doc+rev criados)")

                    q_txt.put({"type": "MARK", "key": key, "status": status_txt, "dt": dt_conf})

                    with self._report_lock:
                        self._import_report_rows.append({
                            "data_hora": ts_linha,
                            "status": status_report,
                            "linha_excel": excel_line,
                            "nome_documento": str(nome),
                            "revisao": str(numRev),
                            "id_documento": int(ret["idDocumento"]) if ret.get("idDocumento") else None,
                            "id_revisao": int(ret["idRevisao"]) if ret.get("idRevisao") else None,
                            "id_arquivo": int(id_arquivo_db) if id_arquivo_db else None,

                            "storage_backend": storage_backend,
                            "storage_flag": storage_flag,

                            "azure": azure_flag,
                            "container": container_final_for_report,
                            "blob_name": azure_blob_name,

                            "s3": s3_flag,
                            "s3_bucket": s3_bucket_for_report,
                            "s3_key": s3_key_name,

                            "hash_md5": hash_md5,
                            "tamanho_bytes": file_size,
                            "path_name": path_local_for_report,
                            "mensagem": up_reason or "",

                            "usuario": usuario_login,
                            "projeto": projeto_str,
                            "processo": processo_nome,
                            "atividade": atividade_nome,
                        })

                    if ret.get("doc_existed") and ret.get("rev_existed"):
                        log(f"✓ Linha {excel_line}: '{nome}' (Rev {numRev}) — [ARQUIVO ADICIONADO]", "warn")
                    elif ret.get("doc_existed") and not ret.get("rev_existed"):
                        log(f"✓ Linha {excel_line}: '{nome}' (Rev {numRev}) — [NOVA REVISÃO CRIADA]", "warn")
                    else:
                        log(f"✓ Linha {excel_line}: '{nome}' (Rev {numRev}) — [DOCUMENTO CRIADO]", "warn")

                except Exception as e:
                    try:
                        cur.execute("ROLLBACK TO SAVEPOINT sp_linha")
                        cur.execute("RELEASE SAVEPOINT sp_linha")
                        conn.rollback()
                    except Exception:
                        pass

                    key = f"{str(nome).strip()} (Rev {str(numRev).strip()})" if nome else ""
                    q_txt.put({"type": "MARK", "key": key, "status": "erro", "dt": dt_conf})

                    flog(f"LINE_FAIL error={e}")

                    with self._report_lock:
                        self._import_report_rows.append({
                            "data_hora": ts_linha,
                            "status": "ERRO",
                            "linha_excel": excel_line,
                            "nome_documento": str(nome) if nome else "",
                            "revisao": str(numRev) if numRev else "",
                            "id_documento": None,
                            "id_revisao": None,
                            "id_arquivo": int(id_arquivo_db) if id_arquivo_db else None,

                            "storage_backend": storage_backend,
                            "storage_flag": storage_flag,

                            "azure": azure_flag,
                            "container": container_final_for_report,
                            "blob_name": azure_blob_name,

                            "s3": s3_flag,
                            "s3_bucket": s3_bucket_for_report,
                            "s3_key": s3_key_name,

                            "hash_md5": hash_md5,
                            "tamanho_bytes": file_size,
                            "path_name": path_local_for_report,
                            "mensagem": f"{e} | storage_flag={storage_flag}",

                            "usuario": usuario_login,
                            "projeto": projeto_str,
                            "processo": processo_nome,
                            "atividade": atividade_nome,
                        })

                    log(f"❌ Linha {excel_line}: '{nome}' → {e}", "error")

                finally:
                    q_progress.put(("DONE", 1))

                if self._mig_cancel_event.is_set():
                    log("⛔ Cancelado: worker parando após finalizar a linha atual.", "warn")
                    break

        except Exception as e:
            tb = traceback.format_exc()
            self._ui_log(f"❌ Worker {worker_id} falhou: {e}\n{tb}", "error")
            key = f"{str(nome).strip()} (Rev {str(numRev).strip()})" if nome else ""
            if dt_conf:
                q_txt.put({"type": "MARK", "key": key, "status": "erro", "dt": dt_conf})

            try:
                self._file_debug_log(debug_upload_log, f"[{self._agora_str()}] W{worker_id} | WORKER_FATAL | {e}\n{tb}")
            except Exception:
                pass

        finally:
            try:
                cur.close()
            except Exception:
                pass
            try:
                conn.close()
            except Exception:
                pass
                
    def _exportar_relatorio_importacao(self):
        rows = getattr(self, "_import_report_rows", None) or []
        exportar_relatorio_importacao_excel(rows, self)
        
    def _update_migration_progress(self, done: int, total: int):
        def _apply():
            try:
                total2 = max(1, int(total))
                done2 = max(0, min(int(done), total2))
                pct = int(round((done2 / total2) * 100))

                if hasattr(self, "mig_progress") and self.mig_progress.winfo_exists():
                    self.mig_progress.set(done2 / total2)

                if hasattr(self, "lbl_mig_pct") and self.lbl_mig_pct.winfo_exists():
                    self.lbl_mig_pct.configure(text=f"{pct}%")
            except Exception:
                pass

        # ✅ SEM mexer no Tk fora da thread principal
        try:
            self._ui_call(_apply)
        except Exception:
            pass
    
    def _abrir_planilha_para_checkpoint(
        self,
        caminho_planilha: str,
        sheet_name,
        header_row: int,
        *,
        col_importacao_nome: str = "Importacao",
        col_datahora_nome: str = "Importacao_DataHora",
    ):
        """
        Abre workbook/worksheet e garante:
        - col_importacao_nome
        - col_datahora_nome
        no header_row.

        Retorna (wb, ws, col_importacao_idx, col_datahora_idx).
        """
        if not caminho_planilha or not os.path.exists(caminho_planilha):
            raise Exception("Planilha inválida para checkpoint (caminho inexistente).")

        try:
            wb = load_workbook(caminho_planilha)
        except PermissionError:
            raise Exception(
                "Não foi possível abrir a planilha para marcar progresso (arquivo está aberto/OneDrive travando). "
                "Feche no Excel e tente novamente."
            )

        # resolve aba
        if isinstance(sheet_name, int):
            ws = wb.worksheets[sheet_name]
        else:
            sname = str(sheet_name).strip()
            ws = wb[sname] if sname in wb.sheetnames else wb.worksheets[0]

        def _ensure_col(col_name: str) -> int:
            target_norm = normalizar(col_name)
            max_col = ws.max_column or 1
            found = None
            for c in range(1, max_col + 1):
                v = ws.cell(row=header_row, column=c).value
                if normalizar(v) == target_norm:
                    found = c
                    break
            if found is None:
                found = (ws.max_column or 1) + 1
                ws.cell(row=header_row, column=found).value = col_name
            return int(found)

        col_importacao_idx = _ensure_col(col_importacao_nome)
        col_datahora_idx   = _ensure_col(col_datahora_nome)

        return wb, ws, col_importacao_idx, col_datahora_idx


    def _get_cell_str(self, ws, row: int, col: int) -> str:
        v = ws.cell(row=int(row), column=int(col)).value
        if v is None:
            return ""
        try:
            if pd.isna(v):
                return ""
        except Exception:
            pass
        return str(v).strip()

    def _is_sim(self, value: str) -> bool:
        v = normalizar(value)
        return v in (
            normalizar("sim"),
            normalizar("atualizado"),
            normalizar("atualizado rev"),
        )

    def _set_cell(self, ws, row: int, col: int, value):
        ws.cell(row=int(row), column=int(col)).value = value

    def _checkpoint_planilha(
        self,
        wb,
        ws,
        *,
        col_idx: int,
        excel_line: int,
        dt_str: str,
        caminho_planilha: str,
        save: bool = False,
    ):
        """
        Marca a linha e opcionalmente salva (checkpoint real em disco).
        """
        ws.cell(row=int(excel_line), column=int(col_idx)).value = str(dt_str)
        if save:
            wb.save(caminho_planilha)

    def _get_fixed_columns(self, df_local):
        """
        Padronização:
        - 1ª coluna: NomeDocumento
        - 2ª coluna: path_name
        - 3ª coluna: Revisão
        """
        if df_local is None or df_local.empty:
            raise Exception("DataFrame vazio (sem dados validados).")

        cols = list(df_local.columns)
        if len(cols) < 3:
            raise Exception(
                "A planilha precisa ter pelo menos 3 colunas: "
                "1) NomeDocumento, 2) path_name, 3) Revisão."
            )

        col_nome = cols[0]
        col_path = cols[1]
        col_rev  = cols[2]
        return col_nome, col_path, col_rev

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

        ctk.CTkLabel(side, text="Processo").grid(row=5, column=0, sticky="w", padx=14, pady=(8, 0))
        self.dd_processos = ctk.CTkComboBox(side, values=["Selecione um projeto"], state="readonly",
                                            command=lambda v: self._on_processo_selected())
        self.dd_processos.set("Selecione um projeto")
        self.dd_processos.grid(row=6, column=0, sticky="ew", padx=14)

        ctk.CTkButton(side, text="Recarregar Processos", command=self._carregar_processos)\
            .grid(row=7, column=0, sticky="ew", padx=14, pady=(8, 8))

        ctk.CTkLabel(side, text="Atividade").grid(row=8, column=0, sticky="w", padx=14, pady=(8, 0))
        self.dd_atividades = ctk.CTkComboBox(side, values=["Selecione um processo"], state="readonly",
                                             command=lambda v: self._on_atividade_selected())
        self.dd_atividades.set("Selecione um processo")
        self.dd_atividades.grid(row=9, column=0, sticky="ew", padx=14)

        ctk.CTkButton(side, text="Recarregar Atividades", command=self._carregar_atividades)\
            .grid(row=10, column=0, sticky="ew", padx=14, pady=(8, 8))

        ctk.CTkButton(side, text="Configurações", command=self._abrir_configuracoes)\
            .grid(row=11, column=0, sticky="ew", padx=14, pady=(8, 8))

        return side

    def _atualizar_hash_arquivo_pg(self, cur, *, id_arquivo: int, hash_val: str):
        from psycopg2 import sql

        t_arquivos = self._find_table(cur, ["Arquivos", "arquivos", "Arquivo", "arquivo"])
        if not t_arquivos:
            raise Exception("Tabela 'Arquivos' não encontrada no banco.")

        col_id = self._pick_col(cur, t_arquivos, ["id_arquivo", "ID_Arquivo", "arquivo_id", "id"], "ID_Arquivo")
        col_hash = self._pick_col(cur, t_arquivos, ["hash", "Hash", "md5", "MD5"], "hash")

        q = sql.SQL("UPDATE {t} SET {h}=%s WHERE {idc}=%s").format(
            t=sql.Identifier(t_arquivos),
            h=sql.Identifier(col_hash),
            idc=sql.Identifier(col_id),
        )
        cur.execute(q, (str(hash_val), int(id_arquivo)))

    def _criar_arquivo_no_banco_pg(
        self,
        cur,
        *,
        nome_arquivo: str,
        extensao: str,
        data_criacao_dt: datetime,
        id_usuario: int,
        valido: bool = False,

        # ✅ novos campos solicitados
        nome_container: str | None = None,   # nomecontainer / nome_container
        descricao: str | None = None,        # descricao / descrição
        id_bpmelemento: int | None = None,   # id_bpmelemento
        hash: str | None = None,             # hash (MD5 com hífens)
        tamanho: int | None = None,          # tamanho (bytes)
        path: str | None = None,             # path
    ):
        """
        Insere em Arquivos e retorna id_arquivo (Postgres).
        Preenche automaticamente colunas NOT NULL sem default.
        Também grava (se existir no schema): nomecontainer, descricao, id_bpmelemento, hash, tamanho, path.
        """
        import uuid
        from psycopg2 import sql
        from datetime import datetime as _dt

        t_arquivos = self._find_table(cur, ["Arquivos", "arquivos", "Arquivo", "arquivo"])
        if not t_arquivos:
            raise Exception("Tabela 'Arquivos' não encontrada no banco.")

        # Helper: coluna real (case-insensitive)
        def pick(col_candidates, label):
            return self._pick_col(cur, t_arquivos, col_candidates, label)

        # Lê metadados de colunas para descobrir NOT NULL sem default
        cur.execute("""
            SELECT column_name, is_nullable, column_default, data_type, udt_name
            FROM information_schema.columns
            WHERE table_schema='public' AND table_name=%s
        """, (t_arquivos,))
        cols_info = {}
        for (cn, is_nullable, col_default, data_type, udt_name) in cur.fetchall():
            cols_info[cn.casefold()] = {
                "name": cn,
                "nullable": (str(is_nullable).upper() == "YES"),
                "default": col_default,
                "data_type": (data_type or ""),
                "udt_name": (udt_name or ""),
            }

        def _has(col: str) -> bool:
            return (col or "").casefold() in cols_info

        def _real(col: str) -> str:
            return cols_info[col.casefold()]["name"]

        def _needs_value(col_cf: str) -> bool:
            info = cols_info.get(col_cf.casefold())
            if not info:
                return False
            return (not info["nullable"]) and (info["default"] is None)

        def _default_for_col(col_cf: str):
            """Heurística de default seguro por tipo."""
            info = cols_info.get(col_cf.casefold(), {})
            dt = (info.get("data_type") or "").lower()
            udt = (info.get("udt_name") or "").lower()

            # override conhecido (erro que você já teve)
            if col_cf.casefold() == "statusvisualizador":
                return 0

            if dt == "boolean" or udt == "bool":
                return False

            if dt in ("integer", "bigint", "smallint", "numeric", "double precision", "real") or udt in ("int2", "int4", "int8", "numeric", "float4", "float8"):
                return 0

            if dt in ("character varying", "character", "text") or udt in ("varchar", "bpchar", "text"):
                return ""

            if dt in ("timestamp without time zone", "timestamp with time zone", "date") or udt in ("timestamp", "timestamptz", "date"):
                return _dt.now()

            if dt == "uuid" or udt == "uuid":
                return str(uuid.uuid4())

            return ""

        # Colunas principais (as mínimas pra criar o arquivo)
        col_id     = pick(["id_arquivo", "ID_Arquivo", "arquivo_id", "id"], "ID_Arquivo")
        col_nome   = pick(["nome", "Nome", "nomearquivo", "nome_arquivo"], "Nome")
        col_ext    = pick(["extensao", "Extensao", "ext", "Ext"], "Extensao")
        col_data   = pick(["data", "Data", "datacriacao", "data_criacao"], "Data")
        col_user   = pick(["id_usuario", "ID_Usuario", "usuario", "usuario_id"], "ID_Usuario")
        col_fid    = pick(["fid", "FID", "fileid", "file_id"], "FID")
        col_valido = pick(["valido", "Valido", "isvalid", "is_valid"], "Valido")

        fid_uuid = uuid.uuid4()

        insert_cols = [col_nome, col_ext, col_data, col_user, col_fid, col_valido]
        insert_vals = [nome_arquivo, extensao, data_criacao_dt, int(id_usuario), str(fid_uuid), bool(valido)]

        # ✅ adiciona campos extras se as colunas existirem
        # nomecontainer
        if nome_container is not None:
            if _has("nomecontainer"):
                insert_cols.append(_real("nomecontainer"))
                insert_vals.append(str(nome_container))
            elif _has("nome_container"):
                insert_cols.append(_real("nome_container"))
                insert_vals.append(str(nome_container))

        # descricao / descrição
        if descricao is not None:
            if _has("descricao"):
                insert_cols.append(_real("descricao"))
                insert_vals.append(str(descricao))
            elif _has("descrição"):
                insert_cols.append(_real("descrição"))
                insert_vals.append(str(descricao))
            elif _has("descricaoarquivo"):
                insert_cols.append(_real("descricaoarquivo"))
                insert_vals.append(str(descricao))

        # id_bpmelemento
        if id_bpmelemento is not None:
            if _has("id_bpmelemento"):
                insert_cols.append(_real("id_bpmelemento"))
                insert_vals.append(int(id_bpmelemento))
            elif _has("idbpmelemento"):
                insert_cols.append(_real("idbpmelemento"))
                insert_vals.append(int(id_bpmelemento))

        # hash
        if hash is not None:
            if _has("hash"):
                insert_cols.append(_real("hash"))
                insert_vals.append(str(hash))

        # tamanho
        if tamanho is not None:
            if _has("tamanho"):
                insert_cols.append(_real("tamanho"))
                insert_vals.append(int(tamanho))

        # path
        # if path is not None:
        #     if _has("path"):
        #         insert_cols.append(_real("path"))
        #         insert_vals.append(str(path))

        # ✅ Injeta colunas NOT NULL sem default que não estão no INSERT
        already = {c.casefold() for c in insert_cols}
        for col_cf, info in cols_info.items():
            col_real = info["name"]
            if col_real.casefold() in already:
                continue
            if _needs_value(col_cf):
                insert_cols.append(col_real)
                insert_vals.append(_default_for_col(col_cf))

        q = sql.SQL("""
            INSERT INTO {tab} ({cols})
            VALUES ({vals})
            RETURNING {idcol}
        """).format(
            tab=sql.Identifier(t_arquivos),
            cols=sql.SQL(", ").join(map(sql.Identifier, insert_cols)),
            vals=sql.SQL(", ").join(sql.Placeholder() * len(insert_cols)),
            idcol=sql.Identifier(col_id),
        )

        cur.execute(q, insert_vals)
        r = cur.fetchone()
        if not r or r[0] is None:
            raise Exception("Falha ao inserir em Arquivos: ID_Arquivo não retornou.")
        return int(r[0])


    def _vincular_arquivo_revisao_pg(self, cur, *, id_arquivo: int, id_revisao: int):
        """
        Insere (id_arquivo, id_revisao) em ArquivosRevisoes, evitando duplicidade.
        Resolve tabela/colunas case-insensitive.
        """
        from psycopg2 import sql

        t_ar = self._find_table(cur, ["ArquivosRevisoes", "arquivosrevisoes", "Arquivos_Revisoes", "arquivos_revisoes"])
        if not t_ar:
            raise Exception("Tabela 'ArquivosRevisoes' não encontrada no banco.")

        col_arq = self._pick_col(cur, t_ar, ["id_arquivo", "ID_Arquivo", "arquivo_id"], "id_arquivo")
        col_rev = self._pick_col(cur, t_ar, ["id_revisao", "ID_Revisao", "revisao_id"], "id_revisao")

        # evita duplicar vínculo
        q_exists = sql.SQL("""
            SELECT 1
            FROM {tab}
            WHERE {c_arq} = %s AND {c_rev} = %s
            LIMIT 1
        """).format(
            tab=sql.Identifier(t_ar),
            c_arq=sql.Identifier(col_arq),
            c_rev=sql.Identifier(col_rev),
        )
        cur.execute(q_exists, (int(id_arquivo), int(id_revisao)))
        if cur.fetchone():
            return False  # já existia

        q_ins = sql.SQL("""
            INSERT INTO {tab} ({c_arq}, {c_rev})
            VALUES (%s, %s)
        """).format(
            tab=sql.Identifier(t_ar),
            c_arq=sql.Identifier(col_arq),
            c_rev=sql.Identifier(col_rev),
        )
        cur.execute(q_ins, (int(id_arquivo), int(id_revisao)))
        return True


    def _resolve_project_container_prefix(self, id_projeto: int) -> str:
        # ✅ regra fixa: "container" + id_projeto
        return f"container{int(id_projeto)}"

    def _build_main(self):
        # ✅ garante defaults pedidos (caso venham diferente do __init__)
        try:
            self.var_header_row.set(1)
        except Exception:
            pass
        try:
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

        ctk.CTkButton(
            sel,
            text="Selecionar…",
            command=self._selecionar_arquivo,
            width=150
        ).grid(row=0, column=1, padx=(8, 0), sticky="e")

        sheet_row = ctk.CTkFrame(main, fg_color="transparent")
        sheet_row.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 8))
        sheet_row.grid_columnconfigure(3, weight=1)

        ctk.CTkLabel(sheet_row, text="Aba:").grid(row=0, column=0, sticky="w")

        self.dd_sheets = ctk.CTkComboBox(sheet_row, values=[], state="readonly", width=240)
        self.dd_sheets.grid(row=0, column=1, padx=(8, 16), sticky="w")

        ctk.CTkButton(
            sheet_row,
            text="Recarregar abas",
            command=self._recarregar_abas,
            width=150
        ).grid(row=0, column=2, sticky="w")

        self.input_font = tkfont.Font(family="Segoe UI", size=12)

        row_a = ctk.CTkFrame(main, fg_color="transparent")
        row_a.grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 8))
        ctk.CTkLabel(row_a, text="Linha do cabeçalho (nomeinterno):").grid(row=0, column=0, sticky="w")

        self.spin_header = tk.Spinbox(
            row_a,
            from_=1,
            to=1000000,
            width=8,
            textvariable=self.var_header_row,
            font=self.input_font
        )
        self.spin_header.grid(row=0, column=1, padx=(8, 16))

        row_b = ctk.CTkFrame(main, fg_color="transparent")
        row_b.grid(row=4, column=0, sticky="ew", padx=14, pady=(0, 8))

        # colunas: label | spin | hint | spacer | label chk | option | hint chk
        row_b.grid_columnconfigure(3, weight=1)  # spacer cresce e empurra o resto pra direita

        ctk.CTkLabel(row_b, text="Linha inicial (dados):").grid(row=0, column=0, sticky="w")

        self.spin_start = tk.Spinbox(
            row_b,
            from_=2,
            to=1000000,
            width=8,
            textvariable=self.var_start_row,
            font=self.input_font
        )
        self.spin_start.grid(row=0, column=1, padx=(8, 16), sticky="w")

        ctk.CTkLabel(row_b, text="(deve ser ≥ cabeçalho+1)").grid(row=0, column=2, sticky="w")

        # ✅ spacer
        ctk.CTkLabel(row_b, text="").grid(row=0, column=3, sticky="ew")

        # ✅ Flag: salvar planilha a cada N documentos OK
        ctk.CTkLabel(row_b, text="Salvar planilha a cada:").grid(row=0, column=4, sticky="e", padx=(12, 6))

        self.opt_checkpoint = ctk.CTkOptionMenu(
            row_b,
            values=["1", "3", "5", "10"],
            width=80,
            command=lambda v: self.var_checkpoint_every.set(int(v))
        )
        self.opt_checkpoint.grid(row=0, column=5, sticky="e")

        ctk.CTkLabel(row_b, text="OK").grid(row=0, column=6, sticky="w", padx=(6, 0))

        # valor inicial
        self.opt_checkpoint.set(str(int(self.var_checkpoint_every.get() or 5)))


        ctk.CTkLabel(main, text="Log de Execução (somente erros/avisos)").grid(row=5, column=0, sticky="w", padx=14)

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

        # ---- AÇÕES (largura menor p/ caber)
        BTN_W = 150

        actions = ctk.CTkFrame(main, fg_color="transparent")
        actions.grid(row=8, column=0, sticky="ew", padx=14, pady=(8, 12))

        # ✅ agora são 3 colunas: progress | validar | limpar
        actions.grid_columnconfigure(0, weight=1)   # progress cresce
        actions.grid_columnconfigure(1, weight=0)   # validar fixo
        actions.grid_columnconfigure(2, weight=0)   # limpar fixo
        actions.grid_columnconfigure(3, weight=0)   # checkpoint fixo

        # Linha 0: progress + validar + limpar
        self.progress = ctk.CTkProgressBar(actions, height=12)
        self.progress.grid(row=0, column=0, sticky="ew", padx=(0, 8), pady=(0, 6))
        self.progress.set(0.0)

        ctk.CTkButton(
            actions,
            text="Iniciar Validação (F5)",
            command=self._iniciar_validacao,
            width=BTN_W
        ).grid(row=0, column=1, sticky="e", padx=(0, 8), pady=(0, 6))

        # ✅ Limpar na mesma linha do Validar
        self.btn_clear = ctk.CTkButton(
            actions,
            text="Limpar",
            command=self._limpar_formulario,
            width=BTN_W
        )
        self.btn_clear.grid(row=0, column=2, sticky="e", pady=(0, 6))
  

        # Linha 1: botões
        row2 = ctk.CTkFrame(actions, fg_color="transparent")
        row2.grid(row=1, column=0, columnspan=3, sticky="ew")  # ✅ agora ocupa 3 colunas

        for c in range(6):
            row2.grid_columnconfigure(c, weight=0)

        self.btn_export_log = ctk.CTkButton(
            row2,
            text="Exportar Log (TXT)",
            command=lambda: exportar_log(self.text_output, self),
            width=BTN_W
        )
        self.btn_export_log.grid(row=0, column=0, sticky="w", padx=(0, 8))

        self.btn_export_erros = ctk.CTkButton(
            row2,
            text="Exportar Erros",
            state="disabled",
            command=self._exportar_erros_da_memoria,
            width=BTN_W
        )
        self.btn_export_erros.grid(row=0, column=1, sticky="w", padx=(0, 8))

        self.btn_mapear = ctk.CTkButton(
            row2,
            text="Mapear colunas",
            state="disabled",
            command=self._abrir_mapeamento,
            width=BTN_W
        )
        self.btn_mapear.grid(row=0, column=2, sticky="w", padx=(0, 8))

        self.btn_export_relatorio = ctk.CTkButton(
            row2,
            text="Exportar Relatório",
            command=self._exportar_relatorio_importacao,
            width=BTN_W
        )
        self.btn_export_relatorio.grid(row=0, column=3, sticky="w", padx=(0, 8))

        # ✅ mantém regra de esconder log/erros até validar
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


    def _cfg_get_any(self, cfg_dict, *keys):
        """Pega a primeira chave não vazia do cfg, retornando '' se nenhuma existir."""
        cfg_dict = cfg_dict or {}
        for k in keys:
            v = cfg_dict.get(k)
            if v is not None and str(v).strip():
                return str(v).strip()
        return ""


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

    def _pg_conn(self):
        cfg = self._obter_config_atual() or {}
        db_config = {
            "host": cfg.get("host"),
            "port": cfg.get("port"),
            "user": cfg.get("user"),
            "password": cfg.get("password"),
            "dbname": cfg.get("dbname"),
        }
        return psycopg2.connect(**db_config)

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

    # =================== LOGIN (POSTGRES) - SEM SENHA ===================
    def _validar_login_services_pg(self, login: str):
        login = (login or "").strip()
        if not login:
            raise Exception("Informe o login.")

        with self._pg_conn() as conn:
            with conn.cursor() as cur:
                tab = self._find_table(cur, ["usuario", "usuarios", "Usuário", "Usuários", "user", "users"])
                if not tab:
                    raise Exception("Tabela de usuário não encontrada no Postgres (esperado: usuario/usuarios).")

                col_id = self._pick_col(cur, tab, ["id_usuario", "id", "usuario_id"], "id_usuario")
                col_login = self._pick_col(cur, tab, ["login", "email", "usuario", "user"], "login")
                col_ativo = self._pick_col(cur, tab, ["ativo", "active", "isactive"], "ativo")
                col_services = self._pick_col(cur, tab, ["services", "service", "servicos", "serviço"], "services")

                q = sql.SQL("""
                    SELECT {idcol}, {logcol}, {ativocol}, {servcol}
                    FROM {tab}
                    WHERE {logcol} = %s
                    LIMIT 1
                """).format(
                    idcol=sql.Identifier(col_id),
                    logcol=sql.Identifier(col_login),
                    ativocol=sql.Identifier(col_ativo),
                    servcol=sql.Identifier(col_services),
                    tab=sql.Identifier(tab),
                )
                cur.execute(q, (login,))
                r = cur.fetchone()
                if not r:
                    raise Exception("Usuário não encontrado.")

                id_usuario = r[0]
                ativo = bool(r[2]) if r[2] is not None else False
                services = bool(r[3]) if r[3] is not None else False

                if not ativo:
                    raise Exception("Usuário inativo.")
                if not services:
                    raise Exception("Acesso negado: usuário não possui permissão de services.")
                if id_usuario is None:
                    raise Exception("ID do usuário está nulo.")

                return {"id_usuario": int(id_usuario), "login": login}

    def _prompt_login_only(self, parent_win=None, default_user=""):
        parent = parent_win or self

        win = ctk.CTkToplevel(parent)
        win.title("Login - GreenDocs")
        win.resizable(False, False)
        win.geometry("420x210")
        _fix_to_front(win, parent)

        frm = ctk.CTkFrame(win)
        frm.pack(fill="both", expand=True, padx=16, pady=16)
        frm.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(frm, text="Informe seu login (sem senha)",
                     font=ctk.CTkFont(size=14, weight="bold")).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        ctk.CTkLabel(frm, text="Login:").grid(row=1, column=0, sticky="w", padx=(0, 10))
        ent_user = ctk.CTkEntry(frm, width=260)
        ent_user.grid(row=1, column=1, sticky="ew")
        if default_user:
            ent_user.insert(0, str(default_user))

        result = {"ok": False, "user": "", "id_usuario": None}

        def confirmar():
            u = ent_user.get().strip()
            if not u:
                messagebox.showwarning("Atenção", "Informe o login.", parent=win)
                return
            try:
                auth = self._validar_login_services_pg(u)
            except Exception as e:
                messagebox.showerror("Login inválido", str(e), parent=win)
                return

            result["ok"] = True
            result["user"] = auth["login"]
            result["id_usuario"] = auth["id_usuario"]
            win.destroy()

        def cancelar():
            win.destroy()

        btns = ctk.CTkFrame(frm, fg_color="transparent")
        btns.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(18, 0))
        btns.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkButton(btns, text="Cancelar", fg_color=("gray80", "gray25"), command=cancelar)\
            .grid(row=0, column=0, sticky="ew", padx=(0, 8))
        ctk.CTkButton(btns, text="Entrar", command=confirmar)\
            .grid(row=0, column=1, sticky="ew")

        win.bind("<Return>", lambda e: confirmar())
        win.bind("<Escape>", lambda e: cancelar())

        try:
            ent_user.focus_force()
        except Exception:
            pass

        win.wait_window()

        if not result["ok"]:
            return None
        return (result["user"], int(result["id_usuario"]))

    # =================== Botões helpers ===================
    def _hide_export_buttons(self):
        if hasattr(self, "btn_export_log"):
            self.btn_export_log.grid_remove()
        if hasattr(self, "btn_export_erros"):
            self.btn_export_erros.grid_remove()

    def _show_export_buttons(self):
        if hasattr(self, "btn_export_log"):
            self.btn_export_log.grid()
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
            self._carregar_atividades()
        except Exception:
            pass
        try:
            self._set_status(f"Processo selecionado: {self.dd_processos.get()}")
        except Exception:
            pass

    def _on_atividade_selected(self):
        if self.current_banco_name:
            cfg = self._obter_config_atual() or {}
            cfg["atividade"] = self.dd_atividades.get()
            self.bancos_salvos[self.current_banco_name] = cfg
            salvar_bancos(self.bancos_salvos)
        try:
            self._set_status(f"Atividade selecionada: {self.dd_atividades.get()}")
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
            try:
                self._carregar_atividades()
            except Exception:
                pass

        except Exception as e:
            self.dd_processos.configure(values=[f"Erro: {e}"])
            self.dd_processos.set(f"Erro: {e}")

    def _carregar_atividades(self):
        config = self._obter_config_atual()
        if not config:
            try:
                self.dd_atividades.configure(values=["Selecione uma conexão"])
                self.dd_atividades.set("Selecione uma conexão")
            except Exception:
                pass
            return

        processo_nome = self.dd_processos.get()
        processo_id = processos_dict.get(processo_nome)
        if not processo_id:
            try:
                self.dd_atividades.configure(values=["Selecione um processo"])
                self.dd_atividades.set("Selecione um processo")
            except Exception:
                pass
            return

        db_config = {k: config.get(k) for k in ("host", "port", "user", "password", "dbname")}
        try:
            with psycopg2.connect(**db_config) as conn:
                df = pd.read_sql(
                    """
                    SELECT DISTINCT
                      bpe.id_bpmelemento,
                      bpe.nometela,
                      bpe.nomeinterno
                    FROM "BPMElementos" bpe
                    JOIN "BPMAtividades" bpa
                      ON bpa.id_bpmelemento = bpe.id_bpmelemento
                    WHERE bpe.id_processo = %s
                      AND (bpe.excluido IS NULL OR bpe.excluido = false)
                    ORDER BY
                      bpe.nometela NULLS LAST,
                      bpe.nomeinterno;
                    """,
                    conn,
                    params=(processo_id,),
                )

            valores = []
            atividades_dict.clear()
            for _, row in df.iterrows():
                nome_tela = row.get("nometela") or row.get("nomeinterno") or str(row.get("id_bpmelemento"))
                id_ativ = int(row.get("id_bpmelemento"))
                valores.append(nome_tela)
                atividades_dict[nome_tela] = id_ativ

            if not valores:
                self.dd_atividades.configure(values=["Nenhuma atividade encontrada"])
                self.dd_atividades.set("Nenhuma atividade encontrada")
                self._set_status("Nenhuma atividade encontrada para o processo selecionado.")
                return

            self.dd_atividades.configure(values=valores)
            cfg = self._obter_config_atual() or {}
            saved = cfg.get("atividade")
            if saved and saved in valores:
                self.dd_atividades.set(saved)
            else:
                self.dd_atividades.set(valores[0])
                if self.current_banco_name:
                    cfg["atividade"] = valores[0]
                    self.bancos_salvos[self.current_banco_name] = cfg
                    salvar_bancos(self.bancos_salvos)

            self._set_status(f"{len(valores)} atividade(s) carregada(s) para o processo selecionado.")
        except Exception as e:
            self.dd_atividades.configure(values=[f"Erro: {e}"])
            self.dd_atividades.set(f"Erro: {e}")

    def _buscar_id_tipoitem_por_processo(self, processo_id: int):
        config = self._obter_config_atual()
        if not config:
            return None
        db_config = {k: config.get(k) for k in ("host", "port", "user", "password", "dbname")}
        try:
            with psycopg2.connect(**db_config) as conn:
                with conn.cursor() as cur:
                    cur.execute(
                        'SELECT id_tipoitem FROM "TiposItemProcessos" WHERE id_processo = %s LIMIT 1;',
                        (int(processo_id),)
                    )
                    row = cur.fetchone()
                    if not row:
                        return None
                    return int(row[0]) if row[0] is not None else None
        except Exception:
            return None

    # =================== Cache de ListasMetadados (id por sigla/valor) ===================
    def _resolve_usuario_id(self, cur, raw_value):
        if raw_value is None:
            return (None, "raw=None")
        try:
            if pd.isna(raw_value):
                return (None, "raw=NaN")
        except Exception:
            pass

        txt = str(raw_value).strip()
        if not txt:
            return (None, "raw=''")

        if not hasattr(self, "_usuarios_cache"):
            self._usuarios_cache = None

        if self._usuarios_cache is None:
            cur.execute("""
                SELECT table_name
                FROM information_schema.tables
                WHERE table_schema='public'
            """)
            all_tables = [r[0] for r in cur.fetchall()]
            lookup = {t.lower(): t for t in all_tables}
            tab = (
                lookup.get("usuarios")
                or lookup.get("usuario")
                or lookup.get("users")
                or lookup.get("user")
            )
            if not tab:
                return (None, "Tabela de usuários não encontrada (usuarios/usuario/users/user).")

            cur.execute("""
                SELECT column_name
                FROM information_schema.columns
                WHERE table_schema='public' AND table_name=%s
            """, (tab,))
            cols = [r[0] for r in cur.fetchall()]
            cols_l = {c.lower(): c for c in cols}

            col_id = cols_l.get("id_usuario") or cols_l.get("id") or cols_l.get("usuario_id")
            col_nome = cols_l.get("nome") or cols_l.get("name") or cols_l.get("nomecompleto") or cols_l.get("full_name")
            col_login = cols_l.get("login") or cols_l.get("email") or cols_l.get("usuario") or cols_l.get("user")

            if not col_id:
                return (None, f"Coluna id de usuários não encontrada em {tab}.")

            sel_cols = [col_id]
            if col_nome: sel_cols.append(col_nome)
            if col_login: sel_cols.append(col_login)

            cur.execute(sql.SQL("SELECT {} FROM {}").format(
                sql.SQL(", ").join(map(sql.Identifier, sel_cols)),
                sql.Identifier(tab),
            ))
            rows = cur.fetchall()

            by_any = {}
            for r in rows:
                rid = int(r[0])
                nome = r[1] if len(r) > 1 else None
                login = r[2] if len(r) > 2 else None

                if nome:
                    by_any[normalizar(nome)] = rid
                if login:
                    by_any[normalizar(login)] = rid

            self._usuarios_cache = {"by_any": by_any}

        key = normalizar(txt)
        rid = self._usuarios_cache["by_any"].get(key)
        if rid:
            return (int(rid), None)

        return (None, f"Usuário não encontrado para '{txt}' (comparação normalizada).")

    def _resolve_grupo_id(self, cur, raw_value):
        if raw_value is None:
            return (None, "raw=None")
        try:
            if pd.isna(raw_value):
                return (None, "raw=NaN")
        except Exception:
            pass

        txt = str(raw_value).strip()
        if not txt:
            return (None, "raw=''")

        # cache
        if not hasattr(self, "_grupos_cache"):
            self._grupos_cache = None

        if self._grupos_cache is None:
            tab = self._find_table(cur, ["Grupos", "grupos", "Grupo", "grupo"])
            if not tab:
                return (None, "Tabela 'Grupos' não encontrada.")

            col_id = self._pick_col(cur, tab, ["id_grupo", "ID_Grupo", "id", "grupo_id"], "id_grupo")
            col_nome = self._pick_col(cur, tab, ["nome", "Nome"], "nome")

            # opcional (se existir) para ajudar: guid
            col_guid = None
            try:
                if self._has_col(cur, tab, "guid"):
                    col_guid = self._pick_col(cur, tab, ["guid", "GUID"], "guid")
            except Exception:
                col_guid = None

            sel_cols = [col_id, col_nome]
            if col_guid:
                sel_cols.append(col_guid)

            cur.execute(sql.SQL("SELECT {} FROM {}").format(
                sql.SQL(", ").join(map(sql.Identifier, sel_cols)),
                sql.Identifier(tab),
            ))
            rows = cur.fetchall()

            by_nome = {}
            by_guid = {}
            for r in rows:
                gid = int(r[0])
                nome = r[1] if len(r) > 1 else None
                guid = r[2] if (col_guid and len(r) > 2) else None

                if nome:
                    by_nome[normalizar(nome)] = gid
                if guid:
                    by_guid[normalizar(guid)] = gid

            self._grupos_cache = {"by_nome": by_nome, "by_guid": by_guid}

        key = normalizar(txt)

        gid = self._grupos_cache["by_nome"].get(key)
        if gid:
            return (int(gid), None)

        gid = self._grupos_cache["by_guid"].get(key)
        if gid:
            return (int(gid), None)

        return (None, f"Grupo não encontrado para '{txt}' (comparação normalizada em Grupos.nome).")


    def _resolve_area_id(self, cur, raw_value):
        if raw_value is None:
            return (None, "raw=None")
        try:
            if pd.isna(raw_value):
                return (None, "raw=NaN")
        except Exception:
            pass

        txt = str(raw_value).strip()
        if not txt:
            return (None, "raw=''")

        # cache
        if not hasattr(self, "_areas_cache"):
            self._areas_cache = None

        if self._areas_cache is None:
            tab = self._find_table(cur, ["BPMAreas", "bpmareas", "BPM_Areas", "bpm_areas", "Areas", "areas"])
            if not tab:
                return (None, "Tabela 'BPMAreas' não encontrada.")

            # colunas mais comuns
            col_id = self._pick_col(cur, tab, ["id_area", "ID_Area", "id", "area_id"], "id_area")

            # normalmente existe sigla e nome/descricao
            col_sigla = None
            for cand in ("sigla", "Sigla", "codigo", "Codigo", "abreviacao", "Abreviacao"):
                if self._has_col(cur, tab, cand):
                    col_sigla = self._pick_col(cur, tab, [cand], cand)
                    break

            col_nome = None
            for cand in ("nome", "Nome", "descricao", "Descricao", "descrição", "nometela", "NomeTela"):
                if self._has_col(cur, tab, cand):
                    col_nome = self._pick_col(cur, tab, [cand], cand)
                    break

            sel_cols = [col_id]
            if col_sigla:
                sel_cols.append(col_sigla)
            if col_nome:
                sel_cols.append(col_nome)

            cur.execute(sql.SQL("SELECT {} FROM {}").format(
                sql.SQL(", ").join(map(sql.Identifier, sel_cols)),
                sql.Identifier(tab),
            ))
            rows = cur.fetchall()

            by_sigla = {}
            by_nome = {}
            by_pair = {}

            for r in rows:
                rid = int(r[0])
                sigla = r[1] if (col_sigla and len(r) > 1) else None
                nome  = r[2] if (col_nome and len(r) > 2) else (r[1] if (col_nome and not col_sigla and len(r) > 1) else None)

                if sigla:
                    by_sigla[normalizar(sigla)] = rid
                if nome:
                    by_nome[normalizar(nome)] = rid
                if sigla and nome:
                    pair = f"{str(sigla).strip()} - {str(nome).strip()}"
                    by_pair[normalizar(pair)] = rid

            self._areas_cache = {"by_sigla": by_sigla, "by_nome": by_nome, "by_pair": by_pair}

        key_full = normalizar(txt)

        # 1) tenta "SIGLA - Nome"
        rid = self._areas_cache["by_pair"].get(key_full)
        if rid:
            return (int(rid), None)

        # 2) se vier com "-", tenta cada lado
        if "-" in txt:
            left, right = txt.split("-", 1)
            sig = normalizar(left.strip())
            nm  = normalizar(right.strip())

            if sig:
                rid = self._areas_cache["by_sigla"].get(sig)
                if rid:
                    return (int(rid), None)
            if nm:
                rid = self._areas_cache["by_nome"].get(nm)
                if rid:
                    return (int(rid), None)

        # 3) tenta só sigla
        rid = self._areas_cache["by_sigla"].get(key_full)
        if rid:
            return (int(rid), None)

        # 4) tenta só nome
        rid = self._areas_cache["by_nome"].get(key_full)
        if rid:
            return (int(rid), None)

        return (None, f"Área não encontrada para '{txt}' (comparação normalizada em {('BPMAreas')}).")



    def _resolve_lista_id(self, cur, id_metadado: int, raw_value):
        if raw_value is None:
            return (None, "raw=None")
        try:
            if pd.isna(raw_value):
                return (None, "raw=NaN")
        except Exception:
            pass

        txt = str(raw_value).strip()
        if not txt:
            return (None, "raw=''")

        if not hasattr(self, "_listas_cache"):
            self._listas_cache = {}
        if id_metadado not in self._listas_cache:
            cur.execute(
                """
                SELECT id, valor, sigla
                FROM "ListasMetadados"
                WHERE id_metadado = %s
                AND (desabilitado IS NULL OR desabilitado = FALSE)
                """,
                (int(id_metadado),),
            )
            rows = cur.fetchall()
            by_sigla = {}
            by_valor = {}
            by_pair = {}
            for rid, valor, sigla in rows:
                rid = int(rid)
                if sigla:
                    by_sigla[normalizar(sigla)] = rid
                if valor:
                    by_valor[normalizar(valor)] = rid
                if sigla and valor:
                    pair = f"{str(sigla).strip()} - {str(valor).strip()}"
                    by_pair[normalizar(pair)] = rid

            self._listas_cache[id_metadado] = {
                "by_sigla": by_sigla,
                "by_valor": by_valor,
                "by_pair": by_pair,
            }

        cache = self._listas_cache[id_metadado]
        key_full = normalizar(txt)

        rid = cache["by_pair"].get(key_full)
        if rid:
            return (int(rid), None)

        if "-" in txt:
            left, right = txt.split("-", 1)
            sig = normalizar(left.strip())
            val = normalizar(right.strip())

            if sig:
                rid = cache["by_sigla"].get(sig)
                if rid:
                    return (int(rid), None)

            if val:
                rid = cache["by_valor"].get(val)
                if rid:
                    return (int(rid), None)

        rid = cache["by_sigla"].get(key_full)
        if rid:
            return (int(rid), None)

        rid = cache["by_valor"].get(key_full)
        if rid:
            return (int(rid), None)

        return (None, f"Não encontrado em ListasMetadados (id_metadado={id_metadado}) para '{txt}'")

    # =================== Coerção (Metadados) ===================
    def _coerce_metadado_value(self, cur, meta: dict, valor):
        bool_default = False

        if valor is None:
            return []
        try:
            if pd.isna(valor):
                return []
        except Exception:
            pass
        if isinstance(valor, str) and valor.strip() == "":
            return []

        meta_tipo = str(meta.get("tipo") or "").strip().casefold()
        tipolista = str(meta.get("tipolista") or "").strip().casefold()
        id_metadado = int(meta.get("id_metadado") or 0)
        
        # ✅ suporta "lista grupo" vindo no campo tipo (sem tipolista)
        tipo_norm = meta_tipo.replace("_", " ").replace("-", " ")
        tipo_norm = " ".join(tipo_norm.split())

        if tipo_norm.startswith("lista") and ("grupo" in tipo_norm or "grupos" in tipo_norm):
            meta_tipo = "lista"
            if not tipolista:
                tipolista = "grupos"
                
        # ✅ NOVO: áreas vem de "BPMAreas" (sigla/nome), não de ListasMetadados
        if tipolista in ("areas", "area", "áreas", "área"):
            aid, motivo = self._resolve_area_id(cur, valor)
            if not aid:
                raise Exception(f"Área inválida: {motivo}")
            return [(None, int(aid), None, bool_default)]

        if meta_tipo in ("lista", "lista_sigla"):
            if tipolista == "usuarios":
                uid, motivo = self._resolve_usuario_id(cur, valor)
                if not uid:
                    raise Exception(f"Usuário inválido: {motivo}")
                return [(None, int(uid), None, bool_default)]

            # ✅ NOVO: grupos vem de "Grupos" (coluna nome), não de ListasMetadados
            if tipolista in ("grupos", "grupo"):
                gid, motivo = self._resolve_grupo_id(cur, valor)
                if not gid:
                    raise Exception(f"Grupo inválido: {motivo}")
                return [(None, int(gid), None, bool_default)]

            # padrão: ListasMetadados
            lid, motivo = self._resolve_lista_id(cur, id_metadado, valor)
            if not lid:
                raise Exception(f"Valor de lista inválido: {motivo}")
            return [(None, int(lid), None, bool_default)]

        if meta_tipo in ("multi-valor", "multivalor", "multi_valor"):
            parts = [p.strip() for p in str(valor).split(",") if p.strip()]
            if not parts:
                return []
            out = []
            for p in parts:
                if tipolista == "usuarios":
                    uid, motivo = self._resolve_usuario_id(cur, p)
                    if not uid:
                        raise Exception(f"Usuário inválido: {motivo}")
                    out.append((None, int(uid), None, bool_default))

                elif tipolista in ("grupos", "grupo"):
                    gid, motivo = self._resolve_grupo_id(cur, p)
                    if not gid:
                        raise Exception(f"Grupo inválido: {motivo}")
                    out.append((None, int(gid), None, bool_default))
                    
                elif tipolista in ("areas", "area", "áreas", "área"):
                    aid, motivo = self._resolve_area_id(cur, p)
                    if not aid:
                        raise Exception(f"Área inválida: {motivo}")
                    out.append((None, int(aid), None, bool_default))

                else:
                    lid, motivo = self._resolve_lista_id(cur, id_metadado, p)
                    if not lid:
                        raise Exception(f"Valor de multi-valor inválido: {motivo}")
                    out.append((None, int(lid), None, bool_default))

            return out

        if meta_tipo in ("string", "texto", "memo", "varchar", "nvarchar"):
            return [(str(valor), None, None, bool_default)]

        if meta_tipo in ("int", "inteiro", "number", "numeric"):
            try:
                return [(None, int(float(valor)), None, bool_default)]
            except Exception:
                return [(str(valor), None, None, bool_default)]

        if meta_tipo in ("data", "date", "datetime"):
            try:
                if isinstance(valor, datetime):
                    return [(None, None, valor, bool_default)]
                dt = pd.to_datetime(valor, errors="coerce")
                if pd.isna(dt):
                    return [(str(valor), None, None, bool_default)]
                return [(None, None, dt.to_pydatetime(), bool_default)]
            except Exception:
                return [(str(valor), None, None, bool_default)]

        if meta_tipo in ("bool", "boolean", "logico", "lógico"):
            if isinstance(valor, bool):
                b = valor
            else:
                s = str(valor).strip().casefold()
                b = s in ("1", "true", "sim", "yes", "y")
            return [(None, None, None, True if b else False)]

        return [(str(valor), None, None, bool_default)]

    # =================== Migração (POSTGRES) ===================

    def _verificar_doc_rev_pg(
        self,
        cur,
        *,
        nome: str,
        numRev: str,
        config_ids: dict,
    ) -> dict:
        """
        Consulta (somente leitura) se o documento e a revisão já existem no banco.

        Retorna:
            {
                "doc_existed": bool,
                "rev_existed": bool,
                "id_documento": int | None,
                "id_revisao": int | None,
            }

        Regras:
        - Documento NÃO existe → doc_existed=False, rev_existed=False
        - Documento existe, revisão NÃO existe → doc_existed=True, rev_existed=False
        - Documento existe e revisão existe → doc_existed=True, rev_existed=True
        """
        from psycopg2 import sql as _sql

        idProjeto  = int(config_ids["IdProjeto"])
        idTipoItem = int(config_ids["IdTipoItem"])

        t_docs = "Documentos"
        t_revs = "Revisoes"

        def _cols_dict(table_name: str) -> dict:
            cur.execute(
                """
                SELECT column_name
                FROM information_schema.columns
                WHERE table_schema = 'public' AND table_name = %s
                """,
                (table_name,),
            )
            return {r[0].casefold(): r[0] for r in cur.fetchall()}

        def _pick(table_name: str, candidates: list, fallback: str | None = None) -> str:
            cols = _cols_dict(table_name)
            for c in candidates:
                if c and c.casefold() in cols:
                    return cols[c.casefold()]
            if fallback and fallback.casefold() in cols:
                return cols[fallback.casefold()]
            return candidates[0]

        # --- Documentos ---
        col_doc_id   = _pick(t_docs, ["id_documento", "ID_Documento"])
        col_doc_nome = _pick(t_docs, ["nome", "Nome"])
        col_doc_proj = _pick(t_docs, ["id_projeto", "ID_Projeto"])
        col_doc_tipo = _pick(t_docs, ["id_tipoitem", "id_tipo_item", "ID_TipoItem"])
        col_doc_exc  = _pick(t_docs, ["excluido", "Excluido"], "excluido")

        cur.execute(
            _sql.SQL("""
                SELECT {doc_id}
                FROM {docs}
                WHERE {nome} = %s
                  AND {proj} = %s
                  AND {tipo} = %s
                  AND ({excluido} = FALSE)
                LIMIT 1
            """).format(
                doc_id=_sql.Identifier(col_doc_id),
                docs=_sql.Identifier(t_docs),
                nome=_sql.Identifier(col_doc_nome),
                proj=_sql.Identifier(col_doc_proj),
                tipo=_sql.Identifier(col_doc_tipo),
                excluido=_sql.Identifier(col_doc_exc),
            ),
            (nome, idProjeto, idTipoItem),
        )
        row_doc = cur.fetchone()

        if not row_doc:
            return {"doc_existed": False, "rev_existed": False, "id_documento": None, "id_revisao": None}

        id_documento = int(row_doc[0])

        # --- Revisoes ---
        col_rev_id  = _pick(t_revs, ["id_revisao", "ID_Revisao"])
        col_rev_doc = _pick(t_revs, ["id_documento", "ID_Documento"])
        col_rev_num = _pick(t_revs, ["numero", "Numero"])

        cur.execute(
            _sql.SQL("""
                SELECT {rev_id}
                FROM {revs}
                WHERE {rev_doc} = %s AND {rev_num} = %s
                LIMIT 1
            """).format(
                rev_id=_sql.Identifier(col_rev_id),
                revs=_sql.Identifier(t_revs),
                rev_doc=_sql.Identifier(col_rev_doc),
                rev_num=_sql.Identifier(col_rev_num),
            ),
            (id_documento, str(numRev)),
        )
        row_rev = cur.fetchone()

        if not row_rev:
            return {"doc_existed": True, "rev_existed": False, "id_documento": id_documento, "id_revisao": None}

        return {"doc_existed": True, "rev_existed": True, "id_documento": id_documento, "id_revisao": int(row_rev[0])}

    def _criar_documento_no_banco_por_linha_pg(
        self,
        cur,
        *,
        nome: str,
        numRev: str,
        dataCriacao_dt,
        valorIndice,
        campos_dict: dict,
        meta_by_nomeinterno: dict,
        config_ids: dict,
        excel_line: int | None = None,
        logger=None,
    ):
        from psycopg2 import sql
        from datetime import datetime

        def _log(etapa: str, detalhe: str, tag="warn"):
            if callable(logger):
                try:
                    hdr = f"Linha {excel_line} | Doc='{nome}' | Rev='{numRev}'" if excel_line else f"Doc='{nome}' | Rev='{numRev}'"
                    logger(etapa, f"{hdr}\n{detalhe}", tag)
                except Exception:
                    pass

        def _cols_dict(table_name: str) -> dict:
            cur.execute(
                """
                SELECT column_name
                FROM information_schema.columns
                WHERE table_schema = 'public' AND table_name = %s
                """,
                (table_name,),
            )
            return {r[0].casefold(): r[0] for r in cur.fetchall()}

        def _pick_col(table_name: str, candidates: list, fallback: str | None = None) -> str:
            cols = _cols_dict(table_name)
            for c in candidates:
                if c and c.casefold() in cols:
                    return cols[c.casefold()]
            if fallback and fallback.casefold() in cols:
                return cols[fallback.casefold()]
            return candidates[0]

        def _exec_returning_int(query_sql, params):
            cur.execute(query_sql, params)
            r = cur.fetchone()
            return int(r[0]) if r and r[0] is not None else None

        def _is_not_null(table_name: str, col_name_real: str) -> bool:
            cur.execute(
                """
                SELECT is_nullable
                FROM information_schema.columns
                WHERE table_schema='public' AND table_name=%s AND column_name=%s
                """,
                (table_name, col_name_real),
            )
            r = cur.fetchone()
            return bool(r and str(r[0]).upper() == "NO")

        idProjeto = int(config_ids["IdProjeto"])
        idTipoItem = int(config_ids["IdTipoItem"])
        idProcesso = int(config_ids["IdProcesso"])
        idUsuario = int(config_ids["IdUsuario"])
        idAtividade = int(config_ids["IdAtividade"])

        t_docs = "Documentos"
        t_revs = "Revisoes"
        t_bpm = "BPMInstancias"
        t_vals = "ValoresMetadados"
        t_ind = "IndiceDocumentos"

        # 1) Documentos
        col_doc_id = _pick_col(t_docs, ["id_documento", "ID_Documento"])
        col_doc_nome = _pick_col(t_docs, ["nome", "Nome"])
        col_doc_proj = _pick_col(t_docs, ["id_projeto", "ID_Projeto"])
        col_doc_tipo = _pick_col(t_docs, ["id_tipoitem", "id_tipo_item", "ID_TipoItem"])
        col_doc_proc = _pick_col(t_docs, ["id_processoorigem", "id_processo_origem", "ID_ProcessoOrigem"])
        col_doc_data = _pick_col(t_docs, ["datacriacao", "data_criacao", "DataCriacao"])
        col_doc_cri = _pick_col(t_docs, ["criadopor", "criado_por", "CriadoPor"])
        col_doc_rev_atual = _pick_col(t_docs, ["id_revisaoatual", "id_revisao_atual", "ID_RevisaoAtual"])
        col_doc_exc = _pick_col(t_docs, ["excluido", "Excluido"], "excluido")

        q_sel_doc = sql.SQL("""
            SELECT {doc_id}
            FROM {docs}
            WHERE {nome} = %s
            AND {proj} = %s
            AND {tipo} = %s
            AND ({excluido} = FALSE)
            LIMIT 1
        """).format(
            doc_id=sql.Identifier(col_doc_id),
            docs=sql.Identifier(t_docs),
            nome=sql.Identifier(col_doc_nome),
            proj=sql.Identifier(col_doc_proj),
            tipo=sql.Identifier(col_doc_tipo),
            excluido=sql.Identifier(col_doc_exc),
        )

        cur.execute(q_sel_doc, (nome, idProjeto, idTipoItem))
        row = cur.fetchone()
        doc_existed = False
        
        if row:
            idDocumento = int(row[0])
            doc_existed = True
                        
        else:
            insert_cols = [col_doc_nome, col_doc_proj, col_doc_tipo, col_doc_proc, col_doc_data, col_doc_cri]
            insert_vals = [nome, idProjeto, idTipoItem, idProcesso, dataCriacao_dt, idUsuario]

            cur.execute(
                """
                SELECT column_name, is_nullable, column_default
                FROM information_schema.columns
                WHERE table_schema='public' AND table_name=%s
                """,
                (t_docs,),
            )
            docs_cols_info = {
                r[0].casefold(): {"name": r[0], "nullable": (r[1] == "YES"), "default": r[2]}
                for r in cur.fetchall()
            }

            def _docs_has(col: str) -> bool:
                return col and col.casefold() in docs_cols_info

            def _docs_col(col: str) -> str:
                return docs_cols_info[col.casefold()]["name"]

            def _docs_needs_value(col: str) -> bool:
                info = docs_cols_info.get(col.casefold())
                if not info:
                    return False
                return (not info["nullable"]) and (info["default"] is None)

            for col in ("excluido", "cancelado", "template", "multiarquivo", "concluido", "modelo"):
                if _docs_has(col) and _docs_needs_value(col):
                    insert_cols.insert(0, _docs_col(col))
                    insert_vals.insert(0, False)

            q_ins_doc = sql.SQL("""
                INSERT INTO {docs} ({cols})
                VALUES ({vals})
                RETURNING {doc_id}
            """).format(
                docs=sql.Identifier(t_docs),
                cols=sql.SQL(", ").join(map(sql.Identifier, insert_cols)),
                vals=sql.SQL(", ").join(sql.Placeholder() * len(insert_cols)),
                doc_id=sql.Identifier(col_doc_id),
            )
            idDocumento = _exec_returning_int(q_ins_doc, insert_vals)
            doc_existed = False

        # 2) Revisoes
        col_rev_id = _pick_col(t_revs, ["id_revisao", "ID_Revisao"])
        col_rev_doc = _pick_col(t_revs, ["id_documento", "ID_Documento"])
        col_rev_nome = _pick_col(t_revs, ["nomedocumento", "nome_documento", "NomeDocumento"])
        col_rev_num = _pick_col(t_revs, ["numero", "Numero"])
        col_rev_data = _pick_col(t_revs, ["data", "Data"])
        col_rev_revis = _pick_col(t_revs, ["revisadopor", "revisado_por", "RevisadoPor"])
        col_rev_modif = _pick_col(t_revs, ["modificadopor", "modificado_por", "ModificadoPor"])
        col_rev_arq = _pick_col(t_revs, ["arquivoatualizado", "arquivo_atualizado", "ArquivoAtualizado"])

        q_sel_rev = sql.SQL("""
            SELECT {rev_id}
            FROM {revs}
            WHERE {rev_doc} = %s AND {rev_num} = %s
            LIMIT 1
        """).format(
            rev_id=sql.Identifier(col_rev_id),
            revs=sql.Identifier(t_revs),
            rev_doc=sql.Identifier(col_rev_doc),
            rev_num=sql.Identifier(col_rev_num),
        )
        cur.execute(q_sel_rev, (idDocumento, str(numRev)))
        rrev = cur.fetchone()

        rev_existed = False     
        if rrev:
            idRevisao = int(rrev[0])
            rev_existed = True
        else:
            q_ins_rev = sql.SQL("""
                INSERT INTO {revs}
                ({rev_doc}, {rev_nome}, {rev_num}, {rev_data}, {rev_revis}, {rev_modif}, {rev_arq})
                VALUES (%s, %s, %s, %s, %s, %s, %s)
                RETURNING {rev_id}
            """).format(
                revs=sql.Identifier(t_revs),
                rev_doc=sql.Identifier(col_rev_doc),
                rev_nome=sql.Identifier(col_rev_nome),
                rev_num=sql.Identifier(col_rev_num),
                rev_data=sql.Identifier(col_rev_data),
                rev_revis=sql.Identifier(col_rev_revis),
                rev_modif=sql.Identifier(col_rev_modif),
                rev_arq=sql.Identifier(col_rev_arq),
                rev_id=sql.Identifier(col_rev_id),
            )
            idRevisao = _exec_returning_int(
                q_ins_rev,
                (idDocumento, nome, str(numRev), dataCriacao_dt, idUsuario, idUsuario, False),
            )
            rev_existed = False
        # ✅ Só atualiza id_revisaoatual se a revisão foi CRIADA agora
        if not rev_existed:
            q_upd_doc = sql.SQL("""
                UPDATE {docs}
                SET {rev_atual} = %s
                WHERE {doc_id} = %s
            """).format(
                docs=sql.Identifier(t_docs),
                rev_atual=sql.Identifier(col_doc_rev_atual),
                doc_id=sql.Identifier(col_doc_id),
            )
            cur.execute(q_upd_doc, (idRevisao, idDocumento))

        # ✅ CASO 1: documento já existia e a revisão também -> "atualiza somente arquivo"
        # Não cria BPM, não mexe em metadados/índice, não encerra instâncias
        if doc_existed and rev_existed:
            return {
                "idDocumento": idDocumento,
                "idRevisao": idRevisao,
                "doc_existed": True,
                "rev_existed": True,
                "mode": "FILE_ONLY",  # opcional (ajuda no log)
            }

        # Se chegou aqui:
        # - ou documento é novo
        # - ou documento existe mas revisão é nova
        # => segue fluxo normal (BPM + metadados + índice)

        # 3) BPMInstancias
        col_bpm_elem = _pick_col(t_bpm, ["id_bpmelemento", "ID_BPMElemento", "id_bpmelemento".upper()])
        col_bpm_doc = _pick_col(t_bpm, ["id_documento", "ID_Documento"])
        col_bpm_rev = _pick_col(t_bpm, ["id_revisao", "ID_Revisao"])
        col_bpm_ini = _pick_col(t_bpm, ["datainicio", "data_inicio", "DataInicio"])
        col_bpm_fim = _pick_col(t_bpm, ["datafim", "data_fim", "DataFim"])
        col_bpm_conc = _pick_col(t_bpm, ["concluido", "Concluido"])

        q_upd_bpm = sql.SQL("""
            UPDATE {bpm}
            SET {conc} = TRUE,
                {fim}  = COALESCE({fim}, NOW())
            WHERE {doc} = %s AND {conc} = FALSE
        """).format(
            bpm=sql.Identifier(t_bpm),
            conc=sql.Identifier(col_bpm_conc),
            fim=sql.Identifier(col_bpm_fim),
            doc=sql.Identifier(col_bpm_doc),
        )
        cur.execute(q_upd_bpm, (idDocumento,))

        ini_not_null = _is_not_null(t_bpm, col_bpm_ini)
        fim_not_null = _is_not_null(t_bpm, col_bpm_fim)

        bpm_cols = [col_bpm_elem, col_bpm_doc, col_bpm_rev, col_bpm_conc]
        bpm_vals = [idAtividade, idDocumento, idRevisao, False]

        if ini_not_null:
            bpm_cols.insert(3, col_bpm_ini)
            bpm_vals.insert(3, datetime.now())
        if fim_not_null:
            bpm_cols.insert(4 if ini_not_null else 3, col_bpm_fim)
            bpm_vals.insert(4 if ini_not_null else 3, datetime.now())

        q_ins_bpm = sql.SQL("""
            INSERT INTO {bpm} ({cols})
            VALUES ({vals})
        """).format(
            bpm=sql.Identifier(t_bpm),
            cols=sql.SQL(", ").join(map(sql.Identifier, bpm_cols)),
            vals=sql.SQL(", ").join(sql.Placeholder() * len(bpm_cols)),
        )
        cur.execute(q_ins_bpm, bpm_vals)

        # 4) ValoresMetadados
        col_vm_met  = _pick_col(t_vals, ["id_metadado", "ID_Metadado"])
        col_vm_rev  = _pick_col(t_vals, ["id_revisao", "ID_Revisao"])
        col_vm_str  = _pick_col(t_vals, ["string", "String"])
        col_vm_int  = _pick_col(t_vals, ["inteiro", "Inteiro"])
        col_vm_dat  = _pick_col(t_vals, ["data", "Data"])
        col_vm_bool = _pick_col(t_vals, ["bool", "Bool"])

        valores = []
        for nomeinterno, valor in (campos_dict or {}).items():
            meta = meta_by_nomeinterno.get(str(nomeinterno).strip())
            if not meta:
                continue

            id_metadado = int(meta["id_metadado"])

            coerced_rows = self._coerce_metadado_value(cur, meta, valor)
            if not coerced_rows:
                continue

            for (s, i, d, b) in coerced_rows:
                if b is None:
                    b = False
                if s is None and i is None and d is None:
                    continue
                valores.append((int(id_metadado), int(idRevisao), s, i, d, bool(b)))
                
        # ✅ se a revisão já existia, evita duplicar valores
        if rev_existed:
            cur.execute(
                sql.SQL("DELETE FROM {vals} WHERE {r} = %s").format(
                    vals=sql.Identifier(t_vals),
                    r=sql.Identifier(col_vm_rev),
                ),
                (int(idRevisao),)
            )
        if valores:
            placeholders = sql.SQL(", ").join([sql.SQL("(%s,%s,%s,%s,%s,%s)")] * len(valores))
            flat = []
            for t in valores:
                flat.extend(list(t))

            q_ins_vals = sql.SQL("""
                INSERT INTO {vals} ({m},{r},{s},{i},{d},{b})
                VALUES {ph}
            """).format(
                vals=sql.Identifier(t_vals),
                m=sql.Identifier(col_vm_met),
                r=sql.Identifier(col_vm_rev),
                s=sql.Identifier(col_vm_str),
                i=sql.Identifier(col_vm_int),
                d=sql.Identifier(col_vm_dat),
                b=sql.Identifier(col_vm_bool),
                ph=placeholders,
            )
            cur.execute(q_ins_vals, flat)

        # 5) IndiceDocumentos
        if valorIndice is not None and str(valorIndice).strip() != "":
            col_ind_doc = _pick_col(t_ind, ["id_documento", "ID_Documento"])
            col_ind_val = _pick_col(t_ind, ["indice", "Indice"])

            cur.execute(
                sql.SQL("""SELECT 1 FROM {ind} WHERE {doc} = %s LIMIT 1""").format(
                    ind=sql.Identifier(t_ind), doc=sql.Identifier(col_ind_doc)
                ),
                (idDocumento,),
            )
            exists = cur.fetchone() is not None

            if not exists:
                cur.execute(
                    sql.SQL("""INSERT INTO {ind} ({doc},{val}) VALUES (%s,%s)""").format(
                        ind=sql.Identifier(t_ind),
                        doc=sql.Identifier(col_ind_doc),
                        val=sql.Identifier(col_ind_val),
                    ),
                    (idDocumento, str(valorIndice)),
                )
            else:
                cur.execute(
                    sql.SQL("""UPDATE {ind} SET {val}=%s WHERE {doc}=%s""").format(
                        ind=sql.Identifier(t_ind),
                        val=sql.Identifier(col_ind_val),
                        doc=sql.Identifier(col_ind_doc),
                    ),
                    (str(valorIndice), idDocumento),
                )

        return {
            "idDocumento": idDocumento,
            "idRevisao": idRevisao,
            "doc_existed": bool(doc_existed),
            "rev_existed": bool(rev_existed),
        }

    # =================== AUTO MAP ===================
    def _auto_map_columns(self, df_cols, metas_banco):
        self._mapping = {}

        builtins_alias = {
            "nomedocumento": ["nomedocumento", "nome_documento", "nome documento", "documento", "nome"],
            "revisao": ["revisao", "revisão", "numero", "número", "rev", "numrev", "numerorevisao", "numero_revisao"],
            "datarevisao": ["datarevisao", "data revisão", "data_revisao", "datarev", "data_rev"],
            "indice": ["indice", "índice"],
        }

        meta_by_nomeinterno = {}
        for m in metas_banco or []:
            ni = (m.get("nomeinterno") or "").strip()
            if ni:
                meta_by_nomeinterno[normalizar(ni)] = ni

        for col in df_cols:
            c_norm = normalizar(col)

            builtin_target = None
            for builtin_key, aliases in builtins_alias.items():
                if c_norm in [normalizar(a) for a in aliases]:
                    if builtin_key == "nomedocumento":
                        builtin_target = "NomeDocumento"
                    elif builtin_key == "revisao":
                        builtin_target = "Revisão"
                    elif builtin_key == "datarevisao":
                        builtin_target = "DataRevisão"
                    elif builtin_key == "indice":
                        builtin_target = "Indice"
                    break

            if builtin_target:
                self._mapping[str(col)] = builtin_target
                continue

            if c_norm in meta_by_nomeinterno:
                self._mapping[str(col)] = meta_by_nomeinterno[c_norm]
                continue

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
        caminho = (self.entry_path.get() or "").strip().strip('"')

        if not caminho or not os.path.exists(caminho):
            messagebox.showwarning("Atenção", "Selecione um arquivo de planilha primeiro.", parent=self)
            return

        ext = os.path.splitext(caminho)[1].lower()

        try:
            sheet_names = []

            # =========================
            # XLSX (OpenXML / ZIP)
            # =========================
            if ext == ".xlsx":
                try:
                    from openpyxl import load_workbook
                    wb = load_workbook(caminho, read_only=True, data_only=True)
                    sheet_names = list(wb.sheetnames)

                except Exception as e:
                    # Erro clássico: arquivo não é um XLSX válido (não é zip)
                    msg = str(e).lower()
                    if "not a zip file" in msg or "file is not a zip file" in msg:
                        # fallback: tratar como XLS (arquivo antigo renomeado)
                        try:
                            import xlrd  # precisa: pip install xlrd==2.0.1
                        except ModuleNotFoundError:
                            messagebox.showerror(
                                "Dependência ausente (xlrd)",
                                "Este arquivo parece NÃO ser um .xlsx válido (não é ZIP).\n"
                                "Provavelmente é um .xls antigo renomeado para .xlsx.\n\n"
                                "Soluções:\n"
                                "1) Abra no Excel e salve como .xlsx (recomendado), OU\n"
                                "2) Instale o xlrd: pip install xlrd==2.0.1",
                                parent=self
                            )
                            return

                        wb = xlrd.open_workbook(caminho)
                        sheet_names = wb.sheet_names()
                    else:
                        # outro erro (arquivo corrompido, permissão, etc.)
                        raise

            # =========================
            # XLS (Excel antigo)
            # =========================
            elif ext == ".xls":
                try:
                    import xlrd  # precisa: pip install xlrd==2.0.1
                except ModuleNotFoundError:
                    messagebox.showerror(
                        "Dependência ausente (xlrd)",
                        "Para abrir arquivos .xls (Excel antigo), é necessário instalar o xlrd.\n\n"
                        "Execute:\n"
                        "pip install xlrd==2.0.1",
                        parent=self
                    )
                    return

                wb = xlrd.open_workbook(caminho)
                sheet_names = wb.sheet_names()

            else:
                messagebox.showerror(
                    "Arquivo inválido",
                    "Extensão inválida.\n\nSelecione um arquivo .xlsx ou .xls.",
                    parent=self
                )
                return

            # =========================
            # Atualiza UI
            # =========================
            self.sheet_names = sheet_names or []
            self.dd_sheets.configure(values=self.sheet_names)

            if self.sheet_names:
                # se nada estiver selecionado, escolhe a primeira
                if not (self.dd_sheets.get() or "").strip():
                    self.dd_sheets.set(self.sheet_names[0])
                self._set_status(f"{len(self.sheet_names)} aba(s) encontrada(s).")
            else:
                self.dd_sheets.set("")
                self._set_status("Nenhuma aba encontrada.")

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
        self.var_header_row.set(2)
        self.var_start_row.set(3)
        text_log_delete(self.text_output)
        self.progress.set(0.0)

        self._last_errors = []
        self.btn_export_erros.configure(state="disabled")
        self.btn_mapear.configure(state="disabled")

        self._hide_export_buttons()

        self._validated_df = None
        self._validated_db_config = None
        self._validated_projeto = None
        self._validated_start_row = None
        self._validated_header_row = None

        self._mapping = {}
        self.metas_banco = []

        self._set_status("Pronto.")

    # =================== VALIDACAO ===================
    def _iniciar_validacao(self):
        self.progress.set(0.10)
        self._set_status("Iniciando validação…")
        self._hide_export_buttons()
        self.btn_mapear.configure(state="disabled")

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

            text_log_delete(self.text_output)

            # 1) valida
            if validate_planilha:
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
                    start_row=start_row,
                    header_row=header_row,
                    sheet_name=sheet
                )

            # 2) Built-ins + colunas técnicas que NÃO viram aviso
            builtin_norm = {normalizar(x) for x in [
                "Revisão", "Revisao",
                "NomeDocumento",
                "DataRevisão", "DataRevisao",
                "Indice",
                "Arquivo",
                "path_name",
                "importacao",
                "importacao_datahora",
            ]}

            # 3) LOG: avisos (filtrados)
            avisos_filtrados = []
            for a in list(getattr(result, "avisos", []) or []):
                col = getattr(a, "coluna", "")
                if normalizar(col) in builtin_norm:
                    continue

                avisos_filtrados.append(a)

                linha = getattr(a, "linha", None)
                msg   = getattr(a, "mensagem", "")
                if linha:
                    text_log_insert(self.text_output, f"⚠️ Linha {linha}, Coluna '{col}': {msg}", "warn")
                else:
                    text_log_insert(self.text_output, f"⚠️ Coluna '{col}': {msg}", "warn")

            # 4) LOG: erros
            erros_list = list(getattr(result, "erros", []) or [])
            for e in erros_list:
                text_log_insert(
                    self.text_output,
                    f"❌ Linha {getattr(e,'linha',None)}, Coluna '{getattr(e,'coluna','')}': "
                    f"Valor '{getattr(e,'valor','')}' → {getattr(e,'mensagem','')}",
                    "error"
                )

            # 5) Exportação: mantém ERROS + AVISOS juntos (para o botão Exportar Erros)
            export_items = erros_list + avisos_filtrados
            self._last_errors = [
                {
                    "Tipo": getattr(i, "tipo", ""),
                    "Linha": getattr(i, "linha", None),
                    "Coluna": getattr(i, "coluna", ""),
                    "Valor": getattr(i, "valor", ""),
                    "Erro": getattr(i, "mensagem", ""),
                }
                for i in export_items
            ]
            self.btn_export_erros.configure(state=("normal" if export_items else "disabled"))

            # ✅ 6) BLOQUEIO: SOMENTE ERROS
            has_errors = len(erros_list) > 0

            if not has_errors:
                # libera para migração (mesmo com warning)
                self._validated_df = getattr(result, "df_dados", None)
                self._validated_db_config = db_config
                self._validated_projeto = projeto_id
                self._validated_header_row = header_row
                self._validated_start_row = start_row

                mostrar_imagem_sucesso(self)

                if avisos_filtrados:
                    text_log_insert(
                        self.text_output,
                        f"⚠️ Validação OK com {len(avisos_filtrados)} aviso(s). Migração PERMITIDA.",
                        "warn"
                    )
                else:
                    text_log_insert(
                        self.text_output,
                        "✓ Validação concluída sem erros. Mapeamento será aberto automaticamente.",
                        "ok"
                    )

                self.btn_mapear.configure(state="normal")
                self.after(200, self._abrir_mapeamento)
            else:
                # bloqueia apenas se houver erro
                mostrar_imagem_erro(self, self._last_errors, text_log_widget=self.text_output)

            self._show_export_buttons()
            self.progress.set(1.0)
            self._set_status("Validação concluída.")

        except Exception as e:
            self.progress.set(0.0)
            messagebox.showerror("Erro", f"Erro ao iniciar validação:\n{e}", parent=self)
            self._set_status("Erro na validação.")

    # =================== Metadados do banco por Processo ===================
    def _carregar_metadados_do_processo(self, processo_id: int):
        config = self._obter_config_atual()
        if not config:
            return []

        db_config = {k: config.get(k) for k in ("host", "port", "user", "password", "dbname")}
        with psycopg2.connect(**db_config) as conn:
            df = pd.read_sql(
                """
                SELECT DISTINCT
                m.id_metadado,
                m.nome,
                m.nomeinterno,
                m.tipo,
                m.tipolista,
                m.tamanho
                FROM "BPMElementos" bpe
                JOIN "BPMAtividadesPropriedades" bpa
                ON bpa.id_bpmelemento = bpe.id_bpmelemento
                JOIN "Metadados" m
                ON m.id_metadado = bpa.id_metadado
                WHERE bpe.id_processo = %s
                AND (bpe.excluido IS NULL OR bpe.excluido = false)
                AND bpa.id_metadado IS NOT NULL
                ORDER BY
                m.nome NULLS LAST,
                m.nomeinterno;
                """,
                conn,
                params=(processo_id,)
            )

        metas = []
        for _, r in df.iterrows():
            metas.append({
                "id_metadado": int(r.get("id_metadado")) if r.get("id_metadado") is not None else None,
                "nome": (r.get("nome") or ""),
                "nomeinterno": (r.get("nomeinterno") or ""),
                "tipo": (r.get("tipo") or ""),
                "tipolista": (r.get("tipolista") or ""),
                "tamanho": r.get("tamanho"),
            })
        return metas

    # =================== JSON / cast helpers ===================
    def _to_json_value(self, v):
        if v is None:
            return None
        try:
            if pd.isna(v):
                return None
        except Exception:
            pass

        if isinstance(v, (pd.Timestamp, datetime)):
            try:
                return v.isoformat()
            except Exception:
                return str(v)

        try:
            import numpy as np
            if isinstance(v, (np.integer,)):
                return int(v)
            if isinstance(v, (np.floating,)):
                return float(v)
            if isinstance(v, (np.bool_,)):
                return bool(v)
        except Exception:
            pass

        if isinstance(v, (bool, int, float, str)):
            return v.strip() if isinstance(v, str) else v

        return str(v)

    # =================== Migração: método (não nested) ===================
    def _migrar_no_banco_pg(self, parent_win):
        win = parent_win

        def log(msg, tag="warn"):
            self._ui_log(msg, tag)

        try:
            log("▶ Clique em MIGRAR recebido. Iniciando rotina...", "warn")
            self._import_report_rows = []

            # =========================
            # Pré-checks
            # =========================
            if not getattr(self, "_mapping", None):
                self._ui_warnbox("Migração", "Nenhum mapeamento foi definido.", parent=win)
                return

            df_local = getattr(self, "_validated_df", None)
            start_row = getattr(self, "_validated_start_row", None)
            if df_local is None or start_row is None:
                self._ui_errorbox("Migração", "Não há dados validados disponíveis.", parent=win)
                return

            total_rows = int(len(df_local))
            self._update_migration_progress(0, total_rows)

            caminho_planilha = self.entry_path.get().strip()
            sheet = self.dd_sheets.get() if self.dd_sheets.get() else 0

            # ✅ cria arquivo de debug do upload
            debug_upload_log = self._file_debug_log_path(caminho_planilha)
            log(f"🧾 Debug upload log: {debug_upload_log}", "warn")

            try:
                CHECKPOINT_EVERY_OK = int(self.var_checkpoint_every.get() or 5)
            except Exception:
                CHECKPOINT_EVERY_OK = 5
            if CHECKPOINT_EVERY_OK not in (1, 3, 5, 10):
                CHECKPOINT_EVERY_OK = 5

            # =========================
            # meta_by_nomeinterno
            # =========================
            meta_by_nomeinterno = {}
            for m in (self.metas_banco or []):
                ni = (m.get("nomeinterno") or "").strip()
                if ni:
                    meta_by_nomeinterno[ni] = m

            projeto_str = self.dd_projetos.get()
            processo_nome = self.dd_processos.get()
            atividade_nome = self.dd_atividades.get()

            if projeto_str not in projetos_dict:
                self._ui_errorbox(
                    "Migração",
                    "Projeto inválido. Clique em 'Buscar Projetos' e selecione novamente.",
                    parent=win,
                )
                return

            processo_id = processos_dict.get(processo_nome)
            atividade_id = atividades_dict.get(atividade_nome)
            if not processo_id or not atividade_id:
                self._ui_errorbox("Migração", "Selecione processo e atividade válidos.", parent=win)
                return

            cfg = self._obter_config_atual() or {}
            log(f"🔎 CFG carregado | keys={list(cfg.keys())}", "warn")

            # =========================
            # Resolve IdTipoItem
            # =========================
            tipo_item_cfg = cfg.get("id_tipoitem") or cfg.get("idTipoItem") or cfg.get("tipo_item") or 0
            try:
                idTipoItem = int(tipo_item_cfg) if str(tipo_item_cfg).strip() else 0
            except Exception:
                idTipoItem = 0

            if not idTipoItem:
                try:
                    idTipoItem = int(self._buscar_id_tipoitem_por_processo(int(processo_id)) or 0)
                except Exception:
                    idTipoItem = 0

            if not idTipoItem:
                self._ui_errorbox("Migração", "Não foi possível resolver o IdTipoItem.", parent=win)
                return

            # =========================
            # Login (UI) - sem senha
            # =========================
            result = {"auth": None}
            ev = threading.Event()

            def _ask_login():
                try:
                    result["auth"] = self._prompt_login_only(win, default_user=(cfg.get("usuario") or ""))
                finally:
                    ev.set()

            self._ui_call(_ask_login)
            ev.wait()

            auth = result["auth"]
            if not auth:
                log("⚠️ Migração cancelada pelo usuário na tela de login.", "warn")
                return

            usuario_login, idUsuario = auth
            log(f"🔐 Login OK: {usuario_login} (id={idUsuario})", "warn")

            config_ids = {
                "IdProjeto": int(projetos_dict[projeto_str]),
                "IdTipoItem": int(idTipoItem),
                "IdProcesso": int(processo_id),
                "IdUsuario": int(idUsuario),
                "IdAtividade": int(atividade_id),
            }

            # =========================
            # Colunas fixas
            # =========================
            col_nome, col_path_name_fixed, col_rev = self._get_fixed_columns(df_local)
            mapping_ok = {k: v for k, v in (self._mapping or {}).items() if v and v != "__SEP__"}

            def find_col(target_nomeinterno: str):
                t = str(target_nomeinterno).strip().casefold()
                for col_plan, ni in mapping_ok.items():
                    if str(ni).strip().casefold() == t:
                        return col_plan
                return None

            col_data = find_col("DataRevisão") or find_col("DataRevisao")
            col_ind = find_col("Indice")

            # =========================================================
            # ✅ STORAGE: vem do banco (Servidor)
            # =========================================================
            col_path_name = col_path_name_fixed
            id_projeto = int(projetos_dict[projeto_str])
            container_resolved = f"container{int(id_projeto)}"

            db_conn_kwargs = {
                "host": cfg.get("host"),
                "port": cfg.get("port"),
                "user": cfg.get("user"),
                "password": cfg.get("password"),
                "dbname": cfg.get("dbname"),
            }

            storage_info = self._get_storage_from_servidor(db_conn_kwargs)
            storage_backend = (storage_info.get("backend") or "none").strip().casefold()
            tipostorage = int(storage_info.get("tipostorage") or 0)

            azure_conn_str = (storage_info.get("azure_connection_string") or "").strip()

            s3_access_key = (storage_info.get("s3", {}) or {}).get("access_key", "").strip()
            s3_secret_key = (storage_info.get("s3", {}) or {}).get("secret_key", "").strip()
            s3_bucket     = (storage_info.get("s3", {}) or {}).get("bucket", "").strip()
            s3_region     = (storage_info.get("s3", {}) or {}).get("region", "").strip()

            log(
                "☁️ Storage (Servidor): "
                f"tipostorage={tipostorage} | backend='{storage_backend}' | "
                f"id_projeto={id_projeto} | CONTAINER_RESOLVED='{container_resolved}' | "
                f"azure_cs={'OK' if azure_conn_str else 'VAZIO'} | "
                f"s3_access={'OK' if s3_access_key else 'VAZIO'} | s3_secret={'OK' if s3_secret_key else 'VAZIO'} | "
                f"s3_bucket='{s3_bucket}' | s3_region='{s3_region}'",
                "warn",
            )

            # =========================================================
            # ✅ CHECKPOINT: TXT
            # =========================================================
            txt_path = self._checkpoint_txt_path(caminho_planilha, sheet)
            processed_keys = self._load_checkpoint_txt_keys(txt_path)

            pendentes = []
            for idx, row in df_local.iterrows():
                excel_line = int(start_row) + int(idx)

                nome_tmp = str(self._to_json_value(row.get(col_nome)) or "").strip()
                rev_tmp  = str(self._to_json_value(row.get(col_rev)) or "").strip() or "00"
                key = f"{nome_tmp} (Rev {rev_tmp})"

                if key in processed_keys:
                    with self._report_lock:
                        self._import_report_rows.append({
                            "data_hora": self._agora_str(),
                            "status": "SKIP",
                            "linha_excel": excel_line,
                            "nome_documento": nome_tmp,
                            "revisao": rev_tmp,
                            "mensagem": "Já processado (checkpoint TXT)",
                            "usuario": usuario_login,
                            "projeto": projeto_str,
                            "processo": processo_nome,
                            "atividade": atividade_nome,
                            "storage_backend": storage_backend,
                            "storage_flag": "SKIP",
                        })
                    continue

                pendentes.append((excel_line, row))

            if not pendentes:
                self._ui_infobox("Migração", "Nada para migrar: todas as linhas já estão no checkpoint TXT.", parent=win)
                return

            log(f"📌 Linhas pendentes: {len(pendentes)} (workers=3, txt-writer=1)", "warn")

            # ===== Performance =====
            total = len(pendentes)
            t0 = time.monotonic()
            last_calc_t = t0
            last_calc_done = 0
            rate_ema = None
            last_ui_t = 0.0

            self._update_migration_progress(0, total)
            self._update_migration_perf_ui(
                done=0, total=total,
                docs_per_min=None,
                elapsed_s=0,
                eta_s=None,
                finish_dt=None,
            )

            # ===== filas =====
            q_work = queue.Queue()
            q_txt = queue.Queue()
            q_progress = queue.Queue()

            self._mig_runtime = {"q_work": q_work, "workers_n": 3}

            # ===== start TXT writer =====
            writer_t = threading.Thread(
                target=self._txt_writer_thread,
                kwargs=dict(
                    txt_path=txt_path,
                    q_txt=q_txt,
                    checkpoint_every=CHECKPOINT_EVERY_OK,
                    win_parent=win,
                ),
                daemon=True,
            )
            writer_t.start()

            # ===== enfileira trabalho =====
            for it in pendentes:
                q_work.put(it)
            for _ in range(3):
                q_work.put(self._STOP)

            # ===== start 3 workers =====
            workers = []
            for wid in (1, 2, 3):
                t = threading.Thread(
                    target=self._mig_worker_thread,
                    kwargs=dict(
                        worker_id=wid,
                        q_work=q_work,
                        q_txt=q_txt,
                        q_progress=q_progress,
                        db_conn_kwargs=db_conn_kwargs,

                        storage_backend=storage_backend,

                        # Azure
                        azure_conn_str=azure_conn_str,
                        azure_container_resolved=container_resolved,

                        # S3 (se existir; se não, fica vazio)
                        s3_access_key=s3_access_key,
                        s3_secret_key=s3_secret_key,
                        s3_bucket=s3_bucket,
                        s3_region=s3_region,
                        s3_prefix_container=container_resolved,

                        col_path_name=col_path_name,
                        col_nome=col_nome,
                        col_rev=col_rev,
                        col_data=col_data,
                        col_ind=col_ind,
                        mapping_ok=mapping_ok,
                        meta_by_nomeinterno=meta_by_nomeinterno,
                        config_ids=config_ids,
                        usuario_login=usuario_login,
                        projeto_str=projeto_str,
                        processo_nome=processo_nome,
                        atividade_nome=atividade_nome,
                        caminho_planilha=caminho_planilha,

                        # ✅ NOVO
                        debug_upload_log=debug_upload_log,
                    ),
                    daemon=True,
                )
                workers.append(t)
                t.start()

            # ===== acompanha progresso =====
            done = 0
            total = len(pendentes)
            cancelled = False

            while done < total:
                if self._mig_cancel_event.is_set():
                    cancelled = True
                    log("⛔ Cancelamento detectado no monitor de progresso.", "warn")
                    break

                try:
                    kind, inc = q_progress.get(timeout=2)
                except queue.Empty:
                    if self._mig_cancel_event.is_set():
                        cancelled = True
                        break
                    alive = any(t.is_alive() for t in workers)
                    if not alive:
                        break
                    continue

                if kind == "DONE":
                    done += int(inc)
                    if done > total:
                        done = total

                    now = time.monotonic()
                    elapsed = now - t0

                    if (now - last_ui_t) >= 1.0 or done == total:
                        dt = now - last_calc_t
                        dd = done - last_calc_done
                        inst_rate = (dd / dt) * 60.0 if dt > 0 else 0.0

                        if inst_rate > 0:
                            rate_ema = inst_rate if rate_ema is None else (0.25 * inst_rate + 0.75 * rate_ema)

                        avg_rate = (done / elapsed) * 60.0 if elapsed > 0 else 0.0
                        use_rate = rate_ema if (rate_ema and rate_ema > 0) else avg_rate

                        eta_s = None
                        finish_dt = None
                        if use_rate and use_rate > 0:
                            remaining = max(0, total - done)
                            eta_s = (remaining / use_rate) * 60.0
                            finish_dt = datetime.now() + timedelta(seconds=float(eta_s))

                        self._update_migration_progress(done, total)
                        self._update_migration_perf_ui(
                            done=done, total=total,
                            docs_per_min=use_rate,
                            elapsed_s=elapsed,
                            eta_s=eta_s,
                            finish_dt=finish_dt,
                        )

                        last_ui_t = now
                        last_calc_t = now
                        last_calc_done = done

            # ===== espera workers =====
            for t in workers:
                t.join()

            # encerra writer TXT
            q_txt.put(self._STOP)
            writer_t.join()

            self._ui_barrier()

            self._update_migration_progress(done, total)
            self._update_migration_perf_ui(
                done=done,
                total=total,
                docs_per_min=None,
                elapsed_s=(time.monotonic() - t0),
                eta_s=0 if done >= total else None,
                finish_dt=datetime.now() if done >= total else None,
            )

            elapsed_final = time.monotonic() - t0
            avg_rate_final = (done / elapsed_final) * 60.0 if elapsed_final > 0 else 0.0

            def _close_windows():
                try:
                    if parent_win and parent_win.winfo_exists():
                        parent_win.destroy()
                except Exception:
                    pass
                try:
                    ws = getattr(self, "_win_sucesso", None)
                    if ws and ws.winfo_exists():
                        ws.destroy()
                    self._win_sucesso = None
                except Exception:
                    pass

            if cancelled:
                self._ui_infobox(
                    "Migração",
                    f"Migração CANCELADA.\n\n"
                    f"Processados: {done}/{total}\n"
                    f"Tempo: {self._fmt_hms(elapsed_final)}\n"
                    f"Média: {avg_rate_final:.1f} doc/min\n"
                    f"Checkpoint TXT: {txt_path}\n"
                    f"Debug Upload: {debug_upload_log}",
                    parent=win,
                )
            else:
                self._update_migration_progress(total, total)
                self._ui_infobox(
                    "Migração",
                    f"Concluído.\n\n"
                    f"PENDENTES processados: {done}/{total}\n"
                    f"Tempo total: {self._fmt_hms(elapsed_final)}\n"
                    f"Média: {avg_rate_final:.1f} doc/min\n"
                    f"Relatório: {len(self._import_report_rows)} linha(s)\n"
                    f"Checkpoint TXT: {txt_path}\n"
                    f"Debug Upload: {debug_upload_log}",
                    parent=win,
                )
                self._ui_call(_close_windows)

            self._ui_call(_close_windows)

        except Exception as e:
            tb = traceback.format_exc()
            self._ui_log(f"❌ Falha geral na migração: {e}\n{tb}", "error")
            self._ui_errorbox("Migração", f"Falha geral na migração:\n{e}", parent=win)   
            
                    
    def _set_revisao_arquivo_atualizado(self, cur, *, id_revisao: int, flag: bool = True):
        from psycopg2 import sql
        t_revs = self._find_table(cur, ["Revisoes", "revisoes", "Revisão", "revisao"])
        if not t_revs:
            return

        col_id = self._pick_col(cur, t_revs, ["id_revisao", "ID_Revisao"], "id_revisao")
        # tenta achar a coluna de flag
        col_flag = None
        for cand in ("arquivoatualizado", "arquivo_atualizado", "ArquivoAtualizado"):
            if self._has_col(cur, t_revs, cand):
                col_flag = self._pick_col(cur, t_revs, [cand], cand)
                break
        if not col_flag:
            return

        q = sql.SQL("UPDATE {t} SET {f}=%s WHERE {idc}=%s").format(
            t=sql.Identifier(t_revs),
            f=sql.Identifier(col_flag),
            idc=sql.Identifier(col_id),
        )
        cur.execute(q, (bool(flag), int(id_revisao)))   
        
    # =================== MAPEAMENTO (UI) ===================
    def _abrir_mapeamento(self):
        df = getattr(self, "_validated_df", None)
        if df is None or df.empty:
            messagebox.showwarning("Mapeamento", "Não há dados validados disponíveis.", parent=self)
            return

        processo_nome = self.dd_processos.get()
        processo_id = processos_dict.get(processo_nome)
        if not processo_id:
            messagebox.showwarning("Mapeamento", "Selecione um processo para carregar os metadados.", parent=self)
            return

        try:
            self.metas_banco = self._carregar_metadados_do_processo(int(processo_id))
            self._auto_map_columns(df.columns, self.metas_banco)
        except Exception as e:
            messagebox.showerror("Mapeamento", f"Falha ao carregar metadados do processo:\n{e}", parent=self)
            return

        option_labels = []
        label_to_nomeinterno = {}

        SEP1 = "────── Built-in ──────"
        option_labels.append(SEP1)
        label_to_nomeinterno[SEP1] = "__SEP__"

        # ✅ Built-ins (NomeDocumento/Revisão/DataRevisão/Indice/Arquivo)
        BUILTINS = [
            ("NomeDocumento", "NomeDocumento"),
            ("Revisão", "Revisão"),
            ("DataRevisão", "DataRevisão"),
            ("Indice", "Indice"),
            ("Arquivo", "Arquivo"),
        ]
        for label, nomeinterno in BUILTINS:
            option_labels.append(label)
            label_to_nomeinterno[label] = nomeinterno

        SEP2 = "────── Metadados gerais ──────"
        option_labels.append(SEP2)
        label_to_nomeinterno[SEP2] = "__SEP__"

        for m in self.metas_banco:
            nomeinterno = (m.get("nomeinterno") or "").strip()
            if not nomeinterno:
                continue
            nome = (m.get("nome") or "").strip()
            tipo = (m.get("tipo") or "").strip()

            label = f"{nomeinterno} — {nome} ({tipo})" if nome else f"{nomeinterno} ({tipo})"
            option_labels.append(label)
            label_to_nomeinterno[label] = nomeinterno

        # ==========================================================
        # ✅ PADRONIZAÇÃO FIXA:
        # 1ª coluna = NomeDocumento
        # 2ª coluna = path_name (técnica, não mapeia)
        # 3ª coluna = Revisão
        # ==========================================================
        cols = list(df.columns)
        if len(cols) < 3:
            messagebox.showerror(
                "Mapeamento",
                "A planilha precisa ter pelo menos 3 colunas:\n"
                "1) NomeDocumento\n2) path_name\n3) Revisão",
                parent=self
            )
            return

        try:
            # força mapeamento fixo (independe do nome do header)
            self._mapping[str(cols[0])] = "NomeDocumento"
            self._mapping[str(cols[2])] = "Revisão"

            # garante que a coluna 2 (path_name) NÃO seja mapeada como metadado
            if str(cols[1]) in self._mapping:
                del self._mapping[str(cols[1])]
        except Exception:
            pass

        win = ctk.CTkToplevel(self)
        win.title("Mapear colunas da planilha")
        win.geometry("980x680")
        _fix_to_front(win, self)

        root = ctk.CTkFrame(win)
        root.pack(fill="both", expand=True, padx=12, pady=12)
        root.grid_columnconfigure(0, weight=1)
        root.grid_rowconfigure(1, weight=1)

        header = ctk.CTkFrame(root, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ctk.CTkLabel(header, text="Mapeamento de colunas",
                    font=ctk.CTkFont(size=16, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(header, text="Selecione o metadado do banco para cada coluna e clique em Adicionar.").pack(anchor="w")
        ctk.CTkLabel(
            header,
            text="Obs.: A 1ª coluna é NomeDocumento, a 2ª é path_name (técnica) e a 3ª é Revisão (fixas).",
        ).pack(anchor="w")

        scroll = ctk.CTkScrollableFrame(root)
        scroll.grid(row=1, column=0, sticky="nsew")
        scroll.grid_columnconfigure(0, weight=1)

        head_row = ctk.CTkFrame(scroll, fg_color=("gray92", "gray13"))
        head_row.grid(row=0, column=0, sticky="ew", padx=6, pady=(6, 6))
        head_row.grid_columnconfigure(0, weight=2)
        head_row.grid_columnconfigure(1, weight=3)
        head_row.grid_columnconfigure(2, weight=0)
        head_row.grid_columnconfigure(3, weight=0)

        ctk.CTkLabel(head_row, text="Metadado planilha", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, sticky="w", padx=10, pady=8)
        ctk.CTkLabel(head_row, text="Metadado Banco", font=ctk.CTkFont(weight="bold")).grid(row=0, column=1, sticky="w", padx=10, pady=8)
        ctk.CTkLabel(head_row, text="Adicionar", font=ctk.CTkFont(weight="bold")).grid(row=0, column=2, sticky="w", padx=10, pady=8)
        ctk.CTkLabel(head_row, text="Remover", font=ctk.CTkFont(weight="bold")).grid(row=0, column=3, sticky="w", padx=10, pady=8)

        def _refresh_row_state(col_name, label_widget):
            mapped = self._mapping.get(col_name)
            label_widget.configure(text=f"✓ {col_name}" if mapped else str(col_name))

        # ==========================================================
        # UI linha a linha
        # - Coluna 2 (path_name) fica bloqueada (não mapeia)
        # - Coluna 1 e 3 ficam fixas (não deixa remover)
        # ==========================================================
        for i, col in enumerate(cols, start=1):
            rowf = ctk.CTkFrame(scroll)
            rowf.grid(row=i, column=0, sticky="ew", padx=6, pady=4)
            rowf.grid_columnconfigure(0, weight=2)
            rowf.grid_columnconfigure(1, weight=3)

            col_label = ctk.CTkLabel(rowf, text=str(col))
            col_label.grid(row=0, column=0, sticky="w", padx=10, pady=6)

            dd = ctk.CTkComboBox(rowf, values=option_labels, state="readonly")
            dd.grid(row=0, column=1, sticky="ew", padx=10, pady=6)

            # define seleção inicial
            if col in self._mapping:
                target_nomeinterno = self._mapping[col]
                chosen_label = None
                for lab in option_labels:
                    if label_to_nomeinterno.get(lab) == target_nomeinterno:
                        chosen_label = lab
                        break
                dd.set(chosen_label or option_labels[1])
            else:
                dd.set(option_labels[1] if len(option_labels) > 1 else "")

            # regras fixas por posição
            is_fixed_nome = (i == 1)
            is_fixed_path = (i == 2)
            is_fixed_rev  = (i == 3)

            # bloqueia seleção para fixos
            if is_fixed_nome:
                dd.set("NomeDocumento")
                dd.configure(state="disabled")
            elif is_fixed_path:
                dd.set("────── Built-in ──────")
                dd.configure(state="disabled")
            elif is_fixed_rev:
                dd.set("Revisão")
                dd.configure(state="disabled")

            def make_add(c=col, d=dd, lab=col_label, pos=i):
                def _add():
                    # não permite add no path_name (2ª coluna)
                    if pos == 2:
                        messagebox.showinfo(
                            "Mapeamento",
                            "A 2ª coluna é o path_name (técnica) e não precisa/permite mapeamento.",
                            parent=win
                        )
                        return

                    # 1ª e 3ª são fixas, não precisam add
                    if pos in (1, 3):
                        messagebox.showinfo(
                            "Mapeamento",
                            "Esta coluna é fixa e já está padronizada automaticamente.",
                            parent=win
                        )
                        return

                    chosen = d.get()
                    nomeinterno = label_to_nomeinterno.get(chosen)
                    if not nomeinterno or nomeinterno == "__SEP__":
                        messagebox.showwarning("Mapeamento", "Selecione um metadado válido (não o separador).", parent=win)
                        return
                    self._mapping[c] = nomeinterno
                    _refresh_row_state(c, lab)
                return _add

            def make_remove(c=col, lab=col_label, pos=i):
                def _rm():
                    if pos == 1:
                        messagebox.showinfo("Mapeamento", "A 1ª coluna é fixa (NomeDocumento) e não pode ser removida.", parent=win)
                        return
                    if pos == 2:
                        messagebox.showinfo("Mapeamento", "A 2ª coluna é fixa (path_name) e não é mapeada.", parent=win)
                        return
                    if pos == 3:
                        messagebox.showinfo("Mapeamento", "A 3ª coluna é fixa (Revisão) e não pode ser removida.", parent=win)
                        return

                    if c in self._mapping:
                        del self._mapping[c]
                    _refresh_row_state(c, lab)
                return _rm

            btn_add = ctk.CTkButton(rowf, text="Adicionar", width=110, command=make_add())
            btn_add.grid(row=0, column=2, padx=8, pady=6)

            btn_rm = ctk.CTkButton(rowf, text="Remover", width=110, fg_color=("gray80", "gray25"), command=make_remove())
            btn_rm.grid(row=0, column=3, padx=8, pady=6)

            # desabilita botões nos fixos
            if is_fixed_nome or is_fixed_path or is_fixed_rev:
                btn_add.configure(state="disabled")
                btn_rm.configure(state="disabled")

            _refresh_row_state(col, col_label)

        footer = ctk.CTkFrame(root, fg_color="transparent")
        footer.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        footer.grid_columnconfigure(0, weight=1)

     # ✅ Progresso da migração (barra + percentual)
        prog_row = ctk.CTkFrame(footer, fg_color="transparent")
        prog_row.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        prog_row.grid_columnconfigure(0, weight=1)

        self.mig_progress = ctk.CTkProgressBar(prog_row, height=12)
        self.mig_progress.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.mig_progress.set(0.0)

        self.lbl_mig_pct = ctk.CTkLabel(prog_row, text="0%")
        self.lbl_mig_pct.grid(row=0, column=1, sticky="e")

        # ✅ PAINEL / “TELA” DE PERFORMANCE
      
        perf = ctk.CTkFrame(footer, corner_radius=12, fg_color=("gray92", "gray13"))
        perf.grid(row=1, column=0, sticky="ew", pady=(0, 10), padx=0)
        perf.grid_columnconfigure((0, 1, 2, 3), weight=1)

        def _mk_perf(col: int, title: str):
            ctk.CTkLabel(perf, text=title).grid(row=0, column=col, sticky="w", padx=12, pady=(10, 0))
            val = ctk.CTkLabel(perf, text="--", font=ctk.CTkFont(size=15, weight="bold"))
            val.grid(row=1, column=col, sticky="w", padx=12, pady=(2, 10))
            return val

        # ✅ NOVO: total migrados
        self.lbl_mig_done_val    = _mk_perf(0, "Migrados")
        self.lbl_mig_rate_val    = _mk_perf(1, "Docs/min")
        self.lbl_mig_elapsed_val = _mk_perf(2, "Tempo de migração")
        self.lbl_mig_eta_val     = _mk_perf(3, "Previsão de conclusão")

        # estado inicial
        self._reset_migration_perf_ui()

       # ✅ Linha de botões: Migrar + Parar
        btn_row = ctk.CTkFrame(footer, fg_color="transparent")
        btn_row.grid(row=2, column=0, sticky="ew")
        btn_row.grid_columnconfigure(0, weight=1)
        btn_row.grid_columnconfigure(1, weight=0)

        self.btn_mig_start = ctk.CTkButton(
            btn_row,
            text="Migrar no banco (Postgres)",
            height=40,
            command=lambda: self._migrar_no_banco_pg_async(win)
        )
        self.btn_mig_start.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.btn_mig_stop = ctk.CTkButton(
            btn_row,
            text="Parar",
            height=40,
            fg_color=("gray80", "gray25"),
            command=self._cancel_migration,
            state="disabled",
            width=140,
        )
        self.btn_mig_stop.grid(row=0, column=1, sticky="e")

        ctk.CTkLabel(
            footer,
            text="Dica: configure AZURE_CONNECTION_STRING e AZURE_CONTAINER na conexão para habilitar upload.",
        ).grid(row=3, column=0, sticky="w", pady=(6, 0))
                
    def _migrar_no_banco_pg_async(self, parent_win):
        if getattr(self, "_mig_is_running", False):
            self._ui_log("⚠️ Migração já está em andamento.", "warn")
            return

        self._mig_is_running = True
        self._mig_cancel_event.clear()      # ✅ começa sem cancelamento
        self._set_mig_controls(True)        # ✅ disable Migrar / enable Parar

        def _run():
            try:
                self._migrar_no_banco_pg(parent_win)
            finally:
                self._mig_is_running = False
                self._mig_runtime = None
                self._mig_cancel_event.clear()   # ✅ reseta para próxima execução
                self._set_mig_controls(False)    # ✅ enable Migrar / disable Parar

        threading.Thread(target=_run, daemon=True).start()
    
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
        frm.grid_columnconfigure(1, weight=1)

        def _safe_get(cfg: dict, *keys, default=""):
            cfg = cfg or {}
            for k in keys:
                v = cfg.get(k)
                if v is not None and str(v).strip():
                    return str(v).strip()
            return default

        def mk_row(i, rotulo, secret=False):
            ctk.CTkLabel(frm, text=rotulo + ":").grid(row=i, column=0, sticky="w")
            e = ctk.CTkEntry(frm, width=360, show="•" if secret else None)
            e.grid(row=i, column=1, sticky="ew", pady=(0, 8))
            return e

        # básicos
        ctk.CTkLabel(frm, text="Nome da conexão (empresa):").grid(row=0, column=0, sticky="w")
        ent_nome = ctk.CTkEntry(frm, width=360)
        ent_nome.grid(row=0, column=1, sticky="ew", pady=(0, 8))

        ent_host = mk_row(1, "Host")
        ent_port = mk_row(2, "Porta")
        ent_user = mk_row(3, "Usuário")
        ent_pass = mk_row(4, "Senha", secret=True)
        ent_db   = mk_row(5, "Banco")

        ctk.CTkLabel(frm, text="Projeto (opcional):").grid(row=6, column=0, sticky="w")
        ent_proj = ctk.CTkEntry(frm, width=360)
        ent_proj.grid(row=6, column=1, sticky="ew", pady=(0, 8))

        ctk.CTkLabel(frm, text="TipoItem (ID do GreenDocs):").grid(row=7, column=0, sticky="w")
        ent_id_tipoitem = ctk.CTkEntry(frm, width=360)
        ent_id_tipoitem.grid(row=7, column=1, sticky="ew", pady=(0, 8))

        ctk.CTkLabel(frm, text="Usuário (login padrão):").grid(row=8, column=0, sticky="w")
        ent_api_usuario = ctk.CTkEntry(frm, width=360)
        ent_api_usuario.grid(row=8, column=1, sticky="ew", pady=(0, 8))

        # ✅ seletor storage (mantido)
        ctk.CTkLabel(frm, text="Storage (S3 ou Azure):").grid(row=9, column=0, sticky="w")
        var_storage = tk.StringVar(value="Azure")
        opt_storage = ctk.CTkOptionMenu(frm, values=["Azure", "S3"], variable=var_storage)
        opt_storage.grid(row=9, column=1, sticky="ew", pady=(0, 8))

        # ✅ Azure (mantido)
        azure_frame = ctk.CTkFrame(frm, fg_color="transparent")
        azure_frame.grid(row=10, column=0, columnspan=2, sticky="ew", pady=(4, 8))
        azure_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(azure_frame, text="Azure Connection String:").grid(row=0, column=0, sticky="w")
        ent_azure_cs = ctk.CTkEntry(azure_frame, width=360)
        ent_azure_cs.grid(row=0, column=1, sticky="ew", pady=(0, 8))

        # ✅ Sem S3 frame/inputs (removidos)
        def _apply_storage_visibility(*_):
            sel = (var_storage.get() or "Azure").strip().casefold()
            if sel == "s3":
                # sem campos S3 na tela (dados vem do banco), então só esconde Azure
                try: azure_frame.grid_remove()
                except Exception: pass
            else:
                try: azure_frame.grid()
                except Exception: pass

        _apply_storage_visibility()
        opt_storage.configure(command=lambda _v: _apply_storage_visibility())

        # carregar editar
        if not novo:
            cfg = self._obter_config_atual() or {}
            ent_nome.insert(0, self.current_banco_name or "")
            ent_nome.configure(state="disabled")

            ent_host.insert(0, cfg.get("host", ""))
            ent_port.insert(0, str(cfg.get("port", "")))
            ent_user.insert(0, cfg.get("user", ""))
            ent_pass.insert(0, cfg.get("password", ""))
            ent_db.insert(0, cfg.get("dbname", ""))
            ent_proj.insert(0, cfg.get("projeto", ""))
            ent_id_tipoitem.insert(0, str(cfg.get("id_tipoitem", "")))
            ent_api_usuario.insert(0, str(cfg.get("usuario", "")))

            ent_azure_cs.insert(0, _safe_get(cfg, "AZURE_CONNECTION_STRING", "azure_connection_string"))

            backend_saved = _safe_get(cfg, "STORAGE_BACKEND", "storage_backend")
            var_storage.set("S3" if backend_saved.strip().casefold() == "s3" else "Azure")
            _apply_storage_visibility()

        # botões
        btns = ctk.CTkFrame(frm, fg_color="transparent")
        btns.grid(row=11, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        btns.grid_columnconfigure((0, 1), weight=1)

        def salvar():
            nome = ent_nome.get().strip()
            if not nome:
                messagebox.showwarning("Atenção", "Informe um nome para a conexão.", parent=win)
                return

            cfg_out = {
                "host": ent_host.get().strip(),
                "port": int(ent_port.get().strip() or 5432),
                "user": ent_user.get().strip(),
                "password": ent_pass.get().strip(),
                "dbname": ent_db.get().strip(),
                "id_tipoitem": ent_id_tipoitem.get().strip(),
                "usuario": ent_api_usuario.get().strip(),
            }
            if ent_proj.get().strip():
                cfg_out["projeto"] = ent_proj.get().strip()

            if not cfg_out["host"] or not cfg_out["user"] or not cfg_out["dbname"]:
                messagebox.showwarning("Atenção", "Host, Usuário e Banco são obrigatórios.", parent=win)
                return

            storage_sel = (var_storage.get() or "Azure").strip().casefold()
            cfg_out["STORAGE_BACKEND"] = "s3" if storage_sel == "s3" else "azure"
            cfg_out["storage_backend"] = cfg_out["STORAGE_BACKEND"]

            if storage_sel == "s3":
                # ✅ S3: dados vêm do banco (Servidor.connstringstorage). Não salvar mais nada aqui.
                cfg_out["AZURE_CONNECTION_STRING"] = ""
                cfg_out["azure_connection_string"] = ""

                # ✅ zera campos antigos do S3 por compatibilidade (se existirem no JSON)
                cfg_out["S3_ACCESS_KEY"] = ""
                cfg_out["S3_SECRET_ACCESS_KEY"] = ""
                cfg_out["S3_BUCKET"] = ""
                cfg_out["S3_REGION"] = ""
                cfg_out["s3_access_key"] = ""
                cfg_out["s3_secret_access_key"] = ""
                cfg_out["s3_bucket"] = ""
                cfg_out["s3_region"] = ""

                # ✅ container_base também não é mais necessário na tela; mantém vazio/compat
                cfg_out["CONTAINER_BASE"] = ""
                cfg_out["container_base"] = ""
            else:
                az_cs = ent_azure_cs.get().strip()
                if not az_cs:
                    messagebox.showwarning(
                        "Atenção",
                        "Para usar Azure, preencha: Connection String.",
                        parent=win
                    )
                    return

                cfg_out["AZURE_CONNECTION_STRING"] = az_cs
                cfg_out["azure_connection_string"] = az_cs

                # limpa s3 (compat)
                cfg_out["S3_ACCESS_KEY"] = ""
                cfg_out["S3_SECRET_ACCESS_KEY"] = ""
                cfg_out["S3_BUCKET"] = ""
                cfg_out["S3_REGION"] = ""
                cfg_out["s3_access_key"] = ""
                cfg_out["s3_secret_access_key"] = ""
                cfg_out["s3_bucket"] = ""
                cfg_out["s3_region"] = ""

                # container_base não está mais na tela; mantém vazio/compat
                cfg_out["CONTAINER_BASE"] = ""
                cfg_out["container_base"] = ""

            bancos = carregar_bancos_salvos()
            bancos[nome] = cfg_out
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

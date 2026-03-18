import os
import json
import pandas as pd
import psycopg2
import psycopg2.extras as pgx
import unicodedata
import tkinter as tk
import tkinter.ttk as ttk
from tkinter import messagebox, filedialog
from datetime import datetime
import customtkinter as ctk
import re
import urllib.parse
import base64
try:
    from Crypto.Cipher import AES  # pip install pycryptodome
except ImportError:
    AES = None

# Azure
from azure.storage.blob import BlobServiceClient

HYPERLINK_BASE = r"C:\Users\DouglasAzevedodeMell\OneDrive - W3K\Área de Trabalho\SUAPE - SUAPE"

# =================== Config Básica ===================
APP_TITLE = "Consulta e Exportação de Metadados"
APP_MIN_SIZE = (1080, 760)

# JSON de conexões salvas
CAMINHO_JSON = r"C:\\Users\\DouglasAzevedodeMell\\OneDrive - W3K\\Área de Trabalho\\Migracao\\dadosBanco\\dadosBanco.json"

# Config do app (apenas preferências de UI/log)
SETINGS_PATH = os.path.join(os.path.dirname(r"dadosBanco\config_exportador.json"), "config_exportador.json")
DEFAULT_SETTINGS = {
    "appearance": "Dark",
    "show_only_errors": True,
    "verbose_log": False,
    "import_table": True,
}

AZURE_LOWERCASE_BLOB = False  # True = força blob_name.lower() (cuidado: case-sensitive)
AZURE_CHUNK_SIZE = 4 * 1024 * 1024  # 4MB por chunk

# Pasta padrão para downloads manuais
DEFAULT_AZURE_DOWNLOAD_DIR = os.path.join(os.path.expanduser("~"), "Downloads", "ExportadorAzure")

# Log em arquivo (além do log visual do app)
LOG_FILE_PATH = os.path.join(os.path.expandvars(r"%TEMP%"), "exportador.log")

# --- Helpers Azure (URL) ---
def _parse_azure_for_url():
    """
    Lê AZURE_CONNECTION_STRING e devolve (account_name, endpoint_suffix).
    Usado apenas se você precisar montar URLs públicas (não obrigatório aqui).
    """
    acc = ""
    suf = "core.windows.net"
    try:
        parts = [p.strip() for p in AZURE_CONNECTION_STRING.split(";") if p.strip()]
        kv = dict(p.split("=", 1) for p in parts if "=" in p)
        acc = kv.get("AccountName", acc)
        suf = kv.get("EndpointSuffix", suf)
    except Exception:
        pass
    return acc, suf

# =================== Helpers de Settings & Conexões ===================
def load_settings():
    s = DEFAULT_SETTINGS.copy()
    try:
        if os.path.exists(SETINGS_PATH):
            with open(SETINGS_PATH, "r", encoding="utf-8") as f:
                s.update(json.load(f))
    except Exception:
        pass
    return s

def save_settings(s):
    try:
        os.makedirs(os.path.dirname(SETINGS_PATH), exist_ok=True)
        with open(SETINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(s, f, indent=2, ensure_ascii=False)
    except Exception:
        pass

def carregar_bancos_salvos():
    if os.path.exists(CAMINHO_JSON) and os.path.getsize(CAMINHO_JSON) > 0:
        with open(CAMINHO_JSON, "r", encoding="utf-8") as f:
            try:
                return json.load(f)
            except json.JSONDecodeError:
                return {}
    return {}

# ==== HELPER NOVO: escolhe o melhor nome para salvar localmente ====
def _preferred_filename(file_info: dict, blob_path: str) -> str:
    """
    Decide o nome do arquivo para salvar localmente.
    Prioriza os nomes vindos do banco (Arquivos.nome) e completa com a extensão do blob.
    - file_info: dict vindo do SQL (pode ter 'arquivo_nome' e/ou 'nome')
    - blob_path: caminho/nome do blob (usado para extrair extensão)
    """
    # 1) Nome preferido do banco
    candidate = (file_info.get("arquivo_nome") or "").strip()
    if not candidate:
        candidate = (file_info.get("nome") or "").strip()

    # 2) Extensão a partir do blob
    bn_norm = _normalize_blob_name(blob_path or "")
    blob_basename = os.path.basename(bn_norm)
    _, blob_ext = os.path.splitext(blob_basename)

    # 3) Se não há nome amigável, usa o basename (sem trocar extensão)
    if not candidate:
        candidate = os.path.splitext(blob_basename or "arquivo")[0]

    # 4) Garante extensão (se veio sem)
    if blob_ext and not candidate.lower().endswith(blob_ext.lower()):
        candidate = candidate + blob_ext

    # 5) Safe p/ filesystem
    return _fs_safe(candidate) or (blob_basename or "arquivo")


def salvar_bancos(bancos_dict):
    os.makedirs(os.path.dirname(CAMINHO_JSON), exist_ok=True)
    with open(CAMINHO_JSON, "w", encoding="utf-8") as f:
        json.dump(bancos_dict, f, indent=4, ensure_ascii=False)

# =================== Utilidades ===================
def normalizar(valor):
    if pd.isna(valor):
        return ''
    valor = str(valor).strip().casefold()
    valor = unicodedata.normalize('NFKD', valor)
    valor = ''.join([c for c in valor if not unicodedata.combining(c)])
    return ' '.join(valor.split())

def _fs_safe(name: str) -> str:
    """Deixa seguro para nome de arquivo/pasta no Windows/macOS/Linux."""
    if name is None:
        return "sem_nome"
    s = str(name).strip()
    invalid = '<>:"/\\|?*'
    s = "".join(ch for ch in s if ch not in invalid)
    reserved = {"CON","PRN","AUX","NUL"} | {f"COM{i}" for i in range(1,10)} | {f"LPT{i}" for i in range(1,10)}
    if s.upper() in reserved:
        s = f"_{s}_"
    return s or "sem_nome"

def _ensure_dir(path: str):
    try:
        os.makedirs(path, exist_ok=True)
    except Exception:
        pass


def _pkcs7_unpad(data: bytes) -> bytes:
    """Remove padding PKCS7 (igual ao PaddingMode.PKCS7 do C#)."""
    if not data:
        return data
    pad_len = data[-1]
    if pad_len < 1 or pad_len > 16:
        return data
    if data[-pad_len:] != bytes([pad_len]) * pad_len:
        return data
    return data[:-pad_len]


def _decrypt_aes_cbc_b64(cipher_bytes: bytes, cripto_key_b64: str, iv_b64: str) -> bytes:
    """
    Replica o método C#:
    Aes.Create()
    KeySize = 256, BlockSize = 128, Mode = CBC, Padding PKCS7,
    Key = Convert.FromBase64String(criptoKey),
    IV  = Convert.FromBase64String(ivKey)
    """
    if AES is None:
        raise RuntimeError(
            "Biblioteca 'pycryptodome' não encontrada. "
            "Instale com: pip install pycryptodome"
        )

    key = base64.b64decode(cripto_key_b64)
    iv = base64.b64decode(iv_b64)

    cipher = AES.new(key, AES.MODE_CBC, iv)
    decrypted = cipher.decrypt(cipher_bytes)
    return _pkcs7_unpad(decrypted)


# =================== Log (compatível com CTkTextbox) ===================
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
    if App.SHOW_ONLY_ERRORS and not App.VERBOSE_LOG and tag not in ("warn", "error"):
        return
    tw = _inner_text_widget(text_widget)
    try:
        tw.insert("end", msg, (tag,))
    except Exception:
        tw.insert("end", msg)
    if not msg.endswith("\n"):
        tw.insert("end", "\n")
    tw.see("end")

def text_log_delete(text_widget):
    _inner_text_widget(text_widget).delete("1.0", "end")

def _log_both(text_widget, msg: str, tag="info"):
    """Loga na UI e também no arquivo LOG_FILE_PATH (com timestamp)."""
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    try:
        text_log_insert(text_widget, line, tag)
    except Exception:
        pass
    try:
        _ensure_dir(os.path.dirname(LOG_FILE_PATH))
        with open(LOG_FILE_PATH, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass

# =================== Dialog helper ===================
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

# =================== Consulta de Metadados (VIEW dinâmico) ===================
# Mapas globais
projetos_dict = {}   # label -> id_projeto
tipositem_dict = {}  # nome  -> id_tipoitem

# --- SQL principal: inclui "Arquivos da Revisão" (array jsonb) ---

CONSULTA_SQL = """
  
WITH vm_outer AS (
  SELECT
      vm.id_revisao,
      m.nome,
      m.tipo AS tipo_metadado,

      CASE 
        WHEN m.tipo = 'tabela' THEN (
          SELECT jsonb_agg(linha_json ORDER BY linha_json->>'_ordemlinha')::text
          FROM (
            SELECT 
              vm_tab.id_entradatabela::text AS _ordemlinha,
              jsonb_object_agg(
                m_col.nome,
                COALESCE(
                  CASE WHEN m_col.tipo = 'arquivo' 
                       THEN ( (arq_col.id_arquivo/1000)::text || '/' || arq_col.id_arquivo::text || lower(arq_col.extensao) )
                  END,
                  CASE WHEN m_col.tipo IN ('lista','lista_sigla') THEN COALESCE(
                    CASE WHEN m_col.tipolista = 'usuarios'      THEN u_col.nome END,
                    CASE WHEN m_col.tipolista = 'valores_fixos' THEN lm_col.valor END,
                    CASE WHEN m_col.tipolista = 'unidades'      THEN bu_col.nome END,
                    CASE WHEN m_col.tipolista = 'areas'         THEN ba_col.nome END,
                    CASE WHEN m_col.tipolista = 'funcoes'       THEN fu_col.nome END,
                    CASE WHEN m_col.tipolista = 'grupos'        THEN g_col.nome END
                  ) END,
                  vm_tab.string,
                  CAST(vm_tab.data AS text),
                  CAST(vm_tab.inteiro AS text),
                  CAST(vm_tab.float  AS text),
                  CASE WHEN vm_tab.bool IS TRUE  THEN 'Sim'
                       WHEN vm_tab.bool IS FALSE THEN 'Não' END
                )
                ORDER BY mt.ordem
              ) AS linha_json
            FROM "ValoresMetadados" vm_tab
            JOIN "MetadadosTabela" mt
              ON mt.id_metadadocoluna = vm_tab.id_metadado
             AND mt.id_metadadotabela = m.id_metadado
            JOIN "Metadados" m_col
              ON m_col.id_metadado = mt.id_metadadocoluna
            LEFT JOIN "ListasMetadados" lm_col ON m_col.tipolista = 'valores_fixos' AND lm_col.id = vm_tab.inteiro
            LEFT JOIN "Usuarios"       u_col   ON m_col.tipolista = 'usuarios'      AND u_col.id_usuario::text = COALESCE(vm_tab.string, vm_tab.inteiro::text)
            LEFT JOIN "BPMUnidades"    bu_col  ON m_col.tipolista = 'unidades'      AND bu_col.id_unidades = vm_tab.inteiro
            LEFT JOIN "BPMAreas"       ba_col  ON m_col.tipolista = 'areas'         AND ba_col.id_area = vm_tab.inteiro
            LEFT JOIN "BPMFuncoes"     fu_col  ON m_col.tipolista = 'funcoes'       AND fu_col.id_funcoes = vm_tab.inteiro
            LEFT JOIN "Grupos"         g_col   ON m_col.tipolista = 'grupos'        AND g_col.id_grupo = vm_tab.inteiro
            LEFT JOIN "Arquivos"       arq_col ON arq_col.id_arquivo::text = COALESCE(vm_tab.inteiro::text, vm_tab.id_referencia::text, NULLIF(vm_tab.string,''))
            WHERE vm_tab.id_revisao = vm.id_revisao
              AND vm_tab.id_entradatabela IS NOT NULL
            GROUP BY vm_tab.id_entradatabela
          ) linhas
        )

       
        WHEN m.tipo = 'arquivo' THEN (
          (arq.id_arquivo/1000)::text || '/' || arq.id_arquivo::text || lower(arq.extensao)
        )


        WHEN m.tipo IN ('lista','lista_sigla') THEN COALESCE(
          CASE 
            WHEN m.tipolista = 'usuarios'       THEN u.nome
            WHEN m.tipolista = 'valores_fixos'  THEN lm.valor
            WHEN m.tipolista = 'unidades'       THEN bu.nome
            WHEN m.tipolista = 'areas'          THEN ba.nome
            WHEN m.tipolista = 'funcoes'        THEN fu.nome
            WHEN m.tipolista = 'grupos'         THEN g.nome
          END,
          vm.string,
          CAST(vm.data    AS text),
          CAST(vm.inteiro AS text),
          CAST(vm.float   AS text),
          CASE WHEN vm.bool IS TRUE  THEN 'Sim'
               WHEN vm.bool IS FALSE THEN 'Não' END
        )

        ELSE COALESCE(
          vm.string,
          CAST(vm.data    AS text),
          CAST(vm.inteiro AS text),
          CAST(vm.float   AS text),
          CASE WHEN vm.bool IS TRUE  THEN 'Sim'
               WHEN vm.bool IS FALSE THEN 'Não' END
        )
      END AS valor_final,

      /* Campos auxiliares quando o metadado é do tipo arquivo */
      CASE WHEN m.tipo = 'arquivo' THEN arq.id_arquivo    END AS id_documento_arquivo,
      CASE WHEN m.tipo = 'arquivo' THEN arq.nome END AS nome_arquivo,
      CASE WHEN m.tipo = 'arquivo' THEN arq.nomecontainer END AS nome_container,
      CASE WHEN m.tipo = 'arquivo' THEN arq.path          END AS caminho_local,
      CASE WHEN m.tipo = 'arquivo' THEN arq.chaveiv       END AS chaveiv_arquivo,
      CASE WHEN m.tipo = 'arquivo' THEN arq.criptografado END AS criptografado_arquivo

  FROM "ValoresMetadados" vm
  JOIN "Metadados" m ON m.id_metadado = vm.id_metadado
  LEFT JOIN "ListasMetadados" lm ON m.tipolista = 'valores_fixos' AND lm.id = vm.inteiro
  LEFT JOIN "Arquivos" arq ON arq.id_arquivo::text = COALESCE(vm.inteiro::text, vm.id_referencia::text)
  LEFT JOIN "BPMUnidades" bu ON m.tipolista = 'unidades' AND bu.id_unidades = vm.inteiro
  LEFT JOIN "BPMAreas"   ba ON m.tipolista = 'areas'    AND ba.id_area = vm.inteiro
  LEFT JOIN "BPMFuncoes" fu ON m.tipolista = 'funcoes'  AND fu.id_funcoes = vm.inteiro
  LEFT JOIN "Grupos"     g  ON m.tipolista = 'grupos'   AND g.id_grupo = vm.inteiro
  LEFT JOIN "Usuarios"   u  ON m.tipolista = 'usuarios' AND u.id_usuario = vm.inteiro

  WHERE 
      vm.id_revisao IS NOT NULL
      AND (%(incluir_tabela)s OR m.tipo <> 'tabela')
      AND m.id_projeto = %(projeto_id)s
)
SELECT
  r.id_documento,
  r.id_revisao,
  ti.nome AS tipoitem,
  d.nome AS nome_documento,
  r.numero,
  d.datacriacao,
  r.data,
  d.id_revisaoatual AS id_revisao_atual,
  r_atual.numero    AS numero_revisao_atual,

  -- Metadados "pivotados" em colunas fixas
  MAX(CASE WHEN vm_outer.nome = 'Projeto'     THEN vm_outer.valor_final END) AS "Projeto",
  MAX(CASE WHEN vm_outer.nome = 'SubProjeto'  THEN vm_outer.valor_final END) AS "SubProjeto",
  MAX(CASE WHEN vm_outer.nome = 'Disciplina'  THEN vm_outer.valor_final END) AS "Disciplina",
  MAX(CASE WHEN vm_outer.nome = 'Fornecedor'  THEN vm_outer.valor_final END) AS "Fornecedor",
  MAX(CASE WHEN vm_outer.nome = 'Nº ZCN'      THEN vm_outer.valor_final END) AS "Contrato",
  MAX(CASE WHEN vm_outer.nome = 'Data Início' THEN vm_outer.valor_final END) AS "Data Inicio RDO",
  MAX(CASE WHEN vm_outer.nome = 'Data Fim'    THEN vm_outer.valor_final END) AS "Data Final RDO",

  -- Metadados em bloco JSON, incluindo arquivos
  jsonb_object_agg(
    vm_outer.nome,
    CASE 
      WHEN vm_outer.tipo_metadado = 'tabela' THEN vm_outer.valor_final::jsonb
      WHEN vm_outer.tipo_metadado = 'arquivo' THEN
        jsonb_build_object(
          'nome',            vm_outer.nome_arquivo, 
          'valor',           vm_outer.valor_final,
          'id_documento',    vm_outer.id_documento_arquivo,
          'nome_container',  vm_outer.nome_container,
          'nome_blob',       vm_outer.valor_final,
          'caminho_local',   vm_outer.caminho_local,
          'chaveiv',         vm_outer.chaveiv_arquivo,
          'criptografado',   vm_outer.criptografado_arquivo
        )
      ELSE to_jsonb(vm_outer.valor_final)
    END
  ) AS metadados,

  /* ===== Arquivos da Revisão: MESMA LÓGICA dos metadados tipo arquivo ===== */
  COALESCE(
    (array_agg(files.arquivos) FILTER (WHERE files.arquivos IS NOT NULL))[1],
    '[]'::jsonb
  ) AS "Arquivos da Revisão"

FROM vm_outer
JOIN "Revisoes" r       ON r.id_revisao = vm_outer.id_revisao
JOIN "Documentos" d     ON d.id_documento = r.id_documento
JOIN "TiposItem"  ti    ON ti.id_tipoitem = d.id_tipoitem
LEFT JOIN "Revisoes" r_atual ON r_atual.id_revisao = d.id_revisaoatual

LEFT JOIN LATERAL (
  SELECT jsonb_agg(
           jsonb_build_object(
             'arquivo_nome',  a.nome,
             'valor',         ( (a.id_arquivo/1000)::text || '/' || a.id_arquivo::text || lower(a.extensao) ),
             'id_documento',  a.id_arquivo,
             'nome_container',a.nomecontainer,
             'nome_blob',     ( (a.id_arquivo/1000)::text || '/' || a.id_arquivo::text || lower(a.extensao) ),
             'caminho_local', a.path,
             'chaveiv',       a.chaveiv,
             'criptografado', a.criptografado
           )
           ORDER BY a.data
         ) AS arquivos
  FROM "ArquivosRevisoes" ar
  JOIN "Arquivos" a ON a.id_arquivo = ar.id_arquivo
  WHERE ar.id_revisao = r.id_revisao
) files ON TRUE

WHERE
  d.excluido = FALSE
  AND d.id_tipoitem = ANY(%(tipo_ids)s)

GROUP BY
  r.id_documento, r.id_revisao, vm_outer.id_revisao, ti.nome, d.nome,
  r.numero, d.datacriacao, r.data, d.id_revisaoatual, r_atual.numero;
"""




# =================== Azure helpers ===================
def _get_blob_service_client(conn_str: str):
    conn_str = (conn_str or "").strip()
    if not conn_str:
        raise ValueError("AZURE_CONNECTION_STRING está vazia. Configure no JSON da empresa.")
    return BlobServiceClient.from_connection_string(conn_str)

def _download_blob_to_path(blob_service_client: BlobServiceClient,
                           container: str,
                           blob_name: str,
                           dest_root: str,
                           force_lower: bool = AZURE_LOWERCASE_BLOB,
                           chunk_size: int = AZURE_CHUNK_SIZE) -> str:
    """
    Baixa um blob para dest_root/<container>/<blob_name> (replicando subpastas).
    Retorna o caminho local salvo. Pula se já existir.
    """
    if not container or not blob_name:
        raise ValueError("Container e blob_name são obrigatórios.")

    bn = blob_name.lower() if force_lower else blob_name
    local_path = os.path.join(dest_root, container, bn.replace("/", os.sep))
    _ensure_dir(os.path.dirname(local_path))

    if os.path.exists(local_path):
        return local_path  # skip

    blob_client = blob_service_client.get_blob_client(container=container, blob=bn)
    downloader = blob_client.download_blob(max_concurrency=4)
    with open(local_path, "wb") as f:
        for chunk in downloader.chunks():
            f.write(chunk)
    return local_path

# ===== Helpers JSON/Blob =====
def _jsonify(value):
    """Converte json/jsonb retornado do psycopg2 (dict/list) ou string em objeto Python."""
    if value is None:
        return None
    if isinstance(value, (dict, list)):
        return value
    if isinstance(value, str):
        s = value.strip()
        if not s:
            return None
        try:
            return json.loads(s)
        except Exception:
            return None
    return None

def _normalize_blob_name(blob: str) -> str:
    if not blob:
        return ""
    b = str(blob).replace("\\", "/")
    if len(b) >= 3 and b[1] == ':' and b[2] == '/':
        b = b[3:]
    while b.startswith("/"):
        b = b[1:]
    return b

def _best_blob_path(d: dict) -> str:
    """Escolhe o melhor caminho do blob dentro do dict retornado pela SQL."""
    if not isinstance(d, dict):
        return ""
    cand = (
        d.get("valor")
        or d.get("nome_blob")
        or d.get("arquivoValor")
        or d.get("path")             # fallback: às vezes vem path do banco
        or d.get("caminho_local")
        or ""
    )
    b = str(cand).replace("\\", "/")
    # remove "C:/" etc.
    if len(b) >= 3 and b[1] == ":" and b[2] == "/":
        b = b[3:]
    return b.lstrip("/")

# ===== Diagnóstico de variações de blob =====
def _variants_no_leading_slash(p: str) -> list[str]:
    p = p.strip()
    while p.startswith("/"):
        p = p[1:]
    return [p]

def _url_unquote(p: str) -> str:
    try:
        return urllib.parse.unquote(p)
    except Exception:
        return p

def _build_blob_variants(blob: str) -> list[str]:
    """
    Gera variações plausíveis do blob para reduzir 404:
    - normalizada (troca \ por /, remove drive, tira barra inicial)
    - URL-decoded
    - lower (opcional)
    - remove prefixo 'Arquivos/' se vier no dado
    - remove './' e '//' duplicadas
    """
    if not blob:
        return []

    base = _normalize_blob_name(blob)

    candidates = []
    def add(x):
        x = x.strip()
        if x and x not in candidates:
            candidates.append(x)

    add(base)
    for v in _variants_no_leading_slash(base):
        add(v)
    add(_url_unquote(base))
    for v in _variants_no_leading_slash(_url_unquote(base)):
        add(v)
    add(base.replace("\\", "/"))
    add(base.lower())
    for v in _variants_no_leading_slash(base.lower()):
        add(v)
    if base.lower().startswith("arquivos/"):
        add(base[len("Arquivos/"):])
        add(_url_unquote(base[len("Arquivos/"):]))
    if base.startswith("./"):
        add(base[2:])
    add(base.replace("//", "/"))

    return candidates

def _try_download_variants(bsc: BlobServiceClient, container: str, blob: str, local_path: str, log_widget) -> bool:
    """
    Tenta baixar testando variações do 'blob' até achar uma existente.
    Faz um get_blob_properties() antes para não baixar à toa.
    Retorna True se conseguiu baixar alguma variante.
    """
    variants = _build_blob_variants(blob)
    if AZURE_LOWERCASE_BLOB:
        variants = list(dict.fromkeys([v.lower() for v in variants]))

    _log_both(log_widget, f"Tentando {len(variants)} variante(s) para: {container}/{blob}", "info")

    for vb in variants:
        try:
            blob_client = bsc.get_blob_client(container=container, blob=vb)
            try:
                blob_client.get_blob_properties()
            except Exception as pe:
                _log_both(log_widget, f"  - Variante inexistente/sem acesso: {container}/{vb} ({pe})", "warn")
                continue

            _ensure_dir(os.path.dirname(local_path))
            downloader = blob_client.download_blob(max_concurrency=4)
            with open(local_path, "wb") as f:
                for chunk in downloader.chunks():
                    f.write(chunk)
            _log_both(log_widget, f"OK: {container}/{vb} -> {local_path}", "ok")
            return True

        except Exception as e:
            _log_both(log_widget, f"  - Falha na variante {container}/{vb}: {e}", "warn")

    return False

# =================== App ===================
class App(ctk.CTk):
    SHOW_ONLY_ERRORS = True
    VERBOSE_LOG = False

    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.minsize(*APP_MIN_SIZE)
        self.geometry(f"{APP_MIN_SIZE[0]}x{APP_MIN_SIZE[1]}+120+60")

        # Settings & Tema
        self.settings = load_settings()
        ctk.set_appearance_mode(self.settings.get("appearance", "Dark").lower())
        ctk.set_default_color_theme("blue")

        App.SHOW_ONLY_ERRORS = bool(self.settings.get("show_only_errors", True))
        App.VERBOSE_LOG      = bool(self.settings.get("verbose_log", False))

        # Estado
        self.bancos_salvos = carregar_bancos_salvos()
        self.current_banco_name = None
        self.current_config = None

        # Resultados da consulta
        self._consulta_df = None            # DataFrame achatado (aba Geral)
        self._consulta_raw = None           # Linhas brutas com metadados dict/list (para abas de tabela)

        # Layout
        self.grid_columnconfigure(0, weight=0, minsize=300)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=0)

        self.sidebar   = self._build_sidebar()
        self.main_area = self._build_main()
        self.statusbar = self._build_statusbar()

        # Inicializa
        self._fill_bancos_dropdown()

    # ---------- Sidebar ----------
    def _build_sidebar(self):
        side = ctk.CTkFrame(self, corner_radius=0, fg_color=("gray96", "gray10"))
        side.grid(row=0, column=0, sticky="nsew", padx=(0, 0), pady=(0, 0))
        side.grid_rowconfigure(14, weight=1)

        ctk.CTkLabel(side, text="Empresa / Conexão",
                     font=ctk.CTkFont(size=14, weight="bold")).grid(row=0, column=0, sticky="w", padx=14, pady=(14, 8))

        self.dd_bancos = ctk.CTkComboBox(side, values=[], state="readonly",
                                         command=lambda v: self._carregar_config())
        self.dd_bancos.grid(row=1, column=0, sticky="ew", padx=14)

        btns = ctk.CTkFrame(side, fg_color="transparent")
        btns.grid(row=2, column=0, sticky="ew", padx=14, pady=(10, 10))
        btns.grid_columnconfigure((0,1,2), weight=1)
        ctk.CTkButton(btns, text="Novo acesso…",
                      command=lambda: self._abrir_editor_acesso(novo=True)).grid(row=0, column=0, sticky="ew", padx=(0,6))
        ctk.CTkButton(btns, text="Editar acesso…",
                      command=lambda: self._abrir_editor_acesso()).grid(row=0, column=1, sticky="ew", padx=(0,6))
        ctk.CTkButton(btns, text="Buscar Projetos",
                      command=self._buscar_projetos).grid(row=0, column=2, sticky="ew")

        # Projeto
        ctk.CTkLabel(side, text="Projeto").grid(row=3, column=0, sticky="w", padx=14)
        self.dd_projetos = ctk.CTkComboBox(
            side,
            values=["Nenhum projeto"],
            state="readonly",
            command=self._on_projeto_selected
        )
        self.dd_projetos.set("Nenhum projeto")
        self.dd_projetos.grid(row=4, column=0, sticky="ew", padx=14)

        # Tipo de Item
        ctk.CTkLabel(side, text="Tipo de Item").grid(row=5, column=0, sticky="w", padx=14, pady=(8, 0))
        self.dd_tipositem = ctk.CTkComboBox(
            side,
            values=["Selecione um projeto"],
            state="readonly",
            command=self._on_tipositem_selected
        )
        self.dd_tipositem.set("Selecione um projeto")
        self.dd_tipositem.grid(row=6, column=0, sticky="ew", padx=14)

        ctk.CTkButton(side, text="Recarregar Tipos", command=self._carregar_tipo_itens)\
            .grid(row=7, column=0, sticky="ew", padx=14, pady=(8, 8))

        ctk.CTkButton(side, text="Configurações", command=self._abrir_configuracoes)\
            .grid(row=8, column=0, sticky="ew", padx=14, pady=(8, 8))

        return side

    def _show_detailed_error(self, title, message):
        """Mostra erros em uma janela com scroll para mensagens longas"""
        error_win = ctk.CTkToplevel(self)
        error_win.title(title)
        error_win.geometry("800x600")
        error_win.transient(self)
        error_win.grab_set()
        
        # Frame principal
        main_frame = ctk.CTkFrame(error_win)
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Label do título
        ctk.CTkLabel(main_frame, text=title, font=ctk.CTkFont(size=16, weight="bold"))\
            .pack(pady=(0, 10))
        
        # Text area com scroll
        text_frame = ctk.CTkFrame(main_frame)
        text_frame.pack(fill="both", expand=True, pady=10)
        
        text_widget = ctk.CTkTextbox(text_frame, wrap="word")
        text_widget.pack(fill="both", expand=True, padx=5, pady=5)
        
        # Insere a mensagem
        text_widget.insert("1.0", message)
        text_widget.configure(state="disabled")  # Torna read-only
        
        # Botão OK
        ctk.CTkButton(main_frame, text="Fechar", command=error_win.destroy)\
            .pack(pady=10)
        
        # Foca na janela
        error_win.focus_force()
        
        
    def _get_azure_conn_str(self) -> str:
        cfg = self._obter_config_atual() or {}
        return (
            (cfg.get("AZURE_CONNECTION_STRING") or "").strip()
            or (cfg.get("azure_connection_string") or "").strip()
        )
    
    def _apply_azure_from_config(self):
        global AZURE_CONNECTION_STRING

        conn = self._get_azure_conn_str()
        AZURE_CONNECTION_STRING = conn  # mantém compat com partes antigas, se existirem

        # opcional, mas útil se algo usa getenv()
        if conn:
            os.environ["AZURE_STORAGE_CONNECTION_STRING"] = conn
        else:
            if "AZURE_STORAGE_CONNECTION_STRING" in os.environ:
                del os.environ["AZURE_STORAGE_CONNECTION_STRING"]

        # importante: ao trocar empresa, não reutilizar chave de criptografia
        if hasattr(self, "_cripto_key"):
            delattr(self, "_cripto_key")
        
    def _get_cripto_key(self):
        """
        Lê e faz cache de Servidor.chavecriptografia (base64).
        """
        if hasattr(self, "_cripto_key"):
            return self._cripto_key

        config = self._obter_config_atual()
        self._cripto_key = None
        if not config:
            return None

        db_config = {k: config.get(k) for k in ("host", "port", "user", "password", "dbname")}
        try:
            with psycopg2.connect(**db_config) as conn:
                with conn.cursor() as cur:
                    cur.execute('SELECT chavecriptografia FROM "Servidor" LIMIT 1;')
                    row = cur.fetchone()
            if row and row[0]:
                self._cripto_key = str(row[0]).strip()
                _log_both(self.text_output, "chavecriptografia carregada da tabela \"Servidor\".", "info")
            else:
                _log_both(self.text_output, "Tabela \"Servidor\" não possui chavecriptografia (ou está nula).", "warn")
        except Exception as e:
            _log_both(self.text_output, f"Erro ao buscar chavecriptografia: {e}", "error")
            self._cripto_key = None

        return self._cripto_key

    def _decrypt_file_if_needed(self, local_path, criptografado, iv_b64, cripto_key_b64):
        """
        Se o arquivo estiver criptografado, tenta descriptografar in-place.
        """
        if not criptografado:
            return
        if not iv_b64 or not cripto_key_b64:
            _log_both(self.text_output, f"Arquivo {local_path} está criptografado mas sem chave/IV.", "warn")
            return
        if AES is None:
            _log_both(
                self.text_output,
                "PyCryptodome não instalado; não é possível descriptografar (pip install pycryptodome).",
                "error",
            )
            return

        try:
            with open(local_path, "rb") as f:
                encrypted = f.read()
            plain = _decrypt_aes_cbc_b64(encrypted, cripto_key_b64, iv_b64)
            with open(local_path, "wb") as f:
                f.write(plain)
            _log_both(self.text_output, f"Arquivo descriptografado: {local_path}", "ok")
        except Exception as e:
            _log_both(self.text_output, f"Erro ao descriptografar {local_path}: {e}", "error")

    # ======= Arquivos por linha (usa "Arquivos da Revisão" e fallback metadados 'arquivo') =======

    def _iter_row_files(self):
        """
        Para cada linha do resultado bruto, retorna tuplas:
        (item_nome, revisao, nome_container, nome_blob)
        Priorizando 'Arquivos da Revisão' e incluindo metadados 'arquivo'.
        """
        if not self._consulta_raw:
            return

        for r in self._consulta_raw:
            if not isinstance(r, dict):
                continue

            item_nome = r.get("Item Nome") or r.get("c5") or "sem_nome"
            revisao   = r.get("Revisão")   or r.get("c6") or ""

            # 1) "Arquivos da Revisão" - agora com a estrutura correta
            arqs_rev = _jsonify(r.get("Arquivos da Revisão"))
            if isinstance(arqs_rev, list):
                for f in arqs_rev:
                    if not isinstance(f, dict):
                        continue
                    cont = (f.get("nome_container") or "").strip()
                    # Usa 'valor' ou 'nome_blob' (que são idênticos pela nossa SQL)
                    blob = (f.get("valor") or f.get("nome_blob") or "").strip()
                    if cont and blob:
                        yield (_fs_safe(item_nome), str(revisao).strip(), cont, blob)

            # 2) Metadados tipo 'arquivo'
            meta = r.get("metadados") or r.get("c10") or {}
            if isinstance(meta, dict):
                for meta_nome, meta_valor in meta.items():
                    # Verifica se é um metadado do tipo arquivo (dict com estrutura específica)
                    if isinstance(meta_valor, dict) and "nome_container" in meta_valor and "valor" in meta_valor:
                        cont = (meta_valor.get("nome_container") or "").strip()
                        blob = (meta_valor.get("valor") or meta_valor.get("nome_blob") or "").strip()
                        if cont and blob:
                            yield (_fs_safe(item_nome), str(revisao).strip(), cont, blob)

    def _build_table_sheet_dfs(self):
        """
        Cria [(sheet_name, df)] somente com colunas da TABELA + 'Item Nome'.
        Não inclui metadados escalares nem 'Revisão'.
        Não gera linhas para itens sem entradas na tabela.
        """
        if not self._consulta_raw:
            return []

        # Quais metadados são tabelas?
        table_keys = set()
        for r in self._consulta_raw:
            meta = r.get("metadados") or r.get("c10") or {}
            if isinstance(meta, dict):
                for k, v in meta.items():
                    if isinstance(v, list):
                        table_keys.add(k)

        sheets = []
        for tk in sorted(table_keys, key=str.casefold):
            # União das colunas internas da tabela
            table_col_keys = set()
            for r in self._consulta_raw:
                meta = r.get("metadados") or r.get("c10") or {}
                tab = (meta or {}).get(tk, [])
                if isinstance(tab, list):
                    for entry in tab:
                        if isinstance(entry, dict):
                            table_col_keys.update(entry.keys())

            table_cols = sorted(table_col_keys, key=str.casefold)
            ordered_cols = ["Item Nome"] + table_cols

            # Linhas = apenas entradas reais da tabela
            linhas = []
            for r in self._consulta_raw:
                item_nome = r.get("Item Nome") or r.get("c5") or ""
                meta = r.get("metadados") or r.get("c10") or {}
                tab = (meta or {}).get(tk, [])

                if isinstance(tab, list) and tab:
                    for entry in tab:
                        row = {"Item Nome": item_nome}
                        for ck in table_cols:
                            cv = entry.get(ck, "")
                            if cv is None:
                                row[ck] = ""
                            elif isinstance(cv, (list, dict)):
                                row[ck] = json.dumps(cv, ensure_ascii=False)
                            else:
                                row[ck] = str(cv)
                        linhas.append(row)

            if linhas:
                df_tab = pd.DataFrame(linhas, columns=ordered_cols)
                sheets.append((self._excel_sheet_name(tk), df_tab))

        return sheets

    # ---------- Main ----------
    def _build_main(self):
        main = ctk.CTkFrame(self, corner_radius=0)
        main.grid(row=0, column=1, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(2, weight=1)  # log
        main.grid_rowconfigure(6, weight=1)  # tabela

        head = ctk.CTkFrame(main, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=14, pady=(14, 8))
        ctk.CTkLabel(
            head,
            text="Consulta de Metadados (SQLsss)",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, sticky="w")

        # ---- Log
        ctk.CTkLabel(main, text="Log de Execução").grid(row=1, column=0, sticky="w", padx=14)
        log_frame = ctk.CTkFrame(main)
        log_frame.grid(row=2, column=0, sticky="nsew", padx=14, pady=(4, 8))
        log_frame.grid_rowconfigure(0, weight=1)
        log_frame.grid_columnconfigure(0, weight=1)

        self.text_output = ctk.CTkTextbox(
            log_frame,
            wrap="word",
            font=ctk.CTkFont(family="Consolas", size=11)
        )
        self.text_output.grid(row=0, column=0, sticky="nsew")
        text_log_configure_tags(self.text_output)

        # ---- Ações (2 linhas, botões padronizados)
        BTN_W = 220   # ✅ largura padrão (px) - ajuste se quiser
        PADX  = 8
        PADY0 = (0, 6)  # linha 0
        PADY1 = (0, 0)  # linha 1

        actions = ctk.CTkFrame(main, fg_color="transparent")
        actions.grid(row=3, column=0, sticky="ew", padx=14, pady=(8, 12))

        actions.grid_rowconfigure(0, weight=0)
        actions.grid_rowconfigure(1, weight=0)

        # 4 colunas é suficiente aqui (2 botões por linha)
        for c in range(0, 4):
            actions.grid_columnconfigure(c, weight=0)

        # Linha 0
        self.btn_executar_consulta = ctk.CTkButton(
            actions,
            text="Executar Consulta (SQL)",
            command=self._executar_consulta_metadados,
            width=BTN_W
        )
        self.btn_executar_consulta.grid(row=0, column=0, sticky="w", padx=(0, PADX), pady=PADY0)

        self.btn_export_consulta = ctk.CTkButton(
            actions,
            text="Exportar Consulta",
            state="disabled",
            width=BTN_W,
            command=self._exportar_consulta_df
        )
        self.btn_export_consulta.grid(row=0, column=1, sticky="w", padx=(0, PADX), pady=PADY0)

        # Linha 1
        self.btn_salvar_estruturado = ctk.CTkButton(
            actions,
            text="Salvar Estruturado",
            state="disabled",
            width=BTN_W,
            command=self._salvar_estruturado
        )
        self.btn_salvar_estruturado.grid(row=1, column=0, sticky="w", padx=(0, PADX), pady=PADY1)

        self.btn_baixar_azure = ctk.CTkButton(
            actions,
            text="Baixar Arquivos (Azure)",
            state="disabled",
            width=BTN_W,
            command=self._baixar_arquivos_azure
        )
        self.btn_baixar_azure.grid(row=1, column=1, sticky="w", padx=(0, PADX), pady=PADY1)

        # ---- Tabela
        ctk.CTkLabel(main, text="Tabela de Metadados").grid(row=5, column=0, sticky="w", padx=14)
        table_frame = ctk.CTkFrame(main)
        table_frame.grid(row=6, column=0, sticky="nsew", padx=14, pady=(4, 12))
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        self._tree_scroll_y = tk.Scrollbar(table_frame, orient="vertical")
        self._tree_scroll_y.grid(row=0, column=1, sticky="ns")

        self._tree_scroll_x = tk.Scrollbar(table_frame, orient="horizontal")
        self._tree_scroll_x.grid(row=1, column=0, sticky="ew")

        self.tree = ttk.Treeview(
            table_frame,
            columns=[],
            show="headings",
            yscrollcommand=self._tree_scroll_y.set,
            xscrollcommand=self._tree_scroll_x.set,
            height=12
        )
        self.tree.grid(row=0, column=0, sticky="nsew")
        self._tree_scroll_y.config(command=self.tree.yview)
        self._tree_scroll_x.config(command=self.tree.xview)

        return main

    


    # ---------- Statusbar ----------
    def _build_statusbar(self):
        bar = ctk.CTkFrame(self, height=34, corner_radius=0, fg_color=("gray95", "gray12"))
        bar.grid(row=1, column=0, columnspan=2, sticky="ew")
        bar.grid_columnconfigure(0, weight=1)
        self.lbl_status = ctk.CTkLabel(bar, text="Pronto.")
        self.lbl_status.grid(row=0, column=0, sticky="w", padx=12, pady=6)
        return bar

    # ---------- Helpers ----------
    def _set_status(self, txt):
        self.lbl_status.configure(text=txt)

    def _excel_sheet_name(self, name: str) -> str:
        if not name:
            name = "Sheet"
        invalid = set(':\\/*?[]')
        cleaned = "".join(ch for ch in str(name) if ch not in invalid).strip()
        if not cleaned:
            cleaned = "Sheet"
        return cleaned[:31]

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

            # ✅ AQUI: aplica Azure da empresa selecionada
            self._apply_azure_from_config()

            # (restante igual ao seu fluxo)
            if isinstance(self.current_config, dict) and "projeto" in self.current_config:
                self.dd_projetos.set(self.current_config.get("projeto") or "Nenhum projeto")
                self._carregar_tipo_itens(restore_only=True)

            az_preview = "OK" if self._get_azure_conn_str() else "SEM"
            self._set_status(f"Conexão selecionada: {nome} | Azure: {az_preview}")
        else:
            self.current_banco_name = None
            self.current_config = None
            self._set_status("Conexão inválida.")


    # ---------- Configurações ----------
    def _abrir_configuracoes(self):
        win = ctk.CTkToplevel(self)
        win.title("Configurações")
        win.resizable(False, False)
        _fix_to_front(win, self)

        frm = ctk.CTkFrame(win)
        frm.pack(fill="both", expand=True, padx=16, pady=16)
        frm.grid_columnconfigure(1, weight=1)

        # Aparência
        ctk.CTkLabel(frm, text="Tema:").grid(row=0, column=0, sticky="w")
        opt_theme = ctk.CTkOptionMenu(frm, values=["System", "Light", "Dark"])
        opt_theme.set(self.settings.get("appearance", "Dark"))
        opt_theme.grid(row=0, column=1, sticky="ew", pady=(0, 8))

        # Flags (use master=win para ancorar ao Toplevel)
        self.var_show_only   = tk.BooleanVar(master=win, value=bool(self.settings.get("show_only_errors", True)))
        self.var_verbose     = tk.BooleanVar(master=win, value=bool(self.settings.get("verbose_log", False)))
        self.var_import_table= tk.BooleanVar(master=win, value=bool(self.settings.get("import_table", True)))

        ctk.CTkSwitch(frm, text="Mostrar somente erros/avisos no log", variable=self.var_show_only)\
            .grid(row=1, column=0, columnspan=2, sticky="w", pady=6)
        ctk.CTkSwitch(frm, text="Log verboso", variable=self.var_verbose)\
            .grid(row=2, column=0, columnspan=2, sticky="w", pady=6)
        ctk.CTkSwitch(frm, text="Importar metadados do tipo Tabela", variable=self.var_import_table)\
            .grid(row=3, column=0, columnspan=2, sticky="w", pady=6)

        # Botões
        btns = ctk.CTkFrame(frm, fg_color="transparent")
        btns.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        btns.grid_columnconfigure((0, 1), weight=1)

        def salvar():
            # aplica o tema imediatamente
            ctk.set_appearance_mode(opt_theme.get().lower())

            # persiste
            self.settings["appearance"] = opt_theme.get()
            self.settings["show_only_errors"] = bool(self.var_show_only.get())
            self.settings["verbose_log"] = bool(self.var_verbose.get())
            self.settings["import_table"] = bool(self.var_import_table.get())
            save_settings(self.settings)

            # atualiza flags globais de log
            App.SHOW_ONLY_ERRORS = self.settings["show_only_errors"]
            App.VERBOSE_LOG      = self.settings["verbose_log"]

            win.destroy()

        ctk.CTkButton(btns, text="Cancelar", command=win.destroy)\
            .grid(row=0, column=0, sticky="ew", padx=(0, 6))
        ctk.CTkButton(btns, text="Salvar", command=salvar)\
            .grid(row=0, column=1, sticky="ew")

    # ---------- Projeto / Tipo de Item ----------
    def _on_projeto_selected(self, _=None):
        # persiste escolha do projeto na conexão atual
        if self.current_banco_name:
            cfg = self._obter_config_atual() or {}
            cfg["projeto"] = self.dd_projetos.get()
            self.bancos_salvos[self.current_banco_name] = cfg
            salvar_bancos(self.bancos_salvos)
        # recarrega a lista de tipos (e tenta restaurar seleção anterior)
        self._carregar_tipo_itens()

    def _on_tipositem_selected(self, _=None):
        # persiste escolha do tipo de item na conexão atual
        if self.current_banco_name:
            cfg = self._obter_config_atual() or {}
            cfg["tipositem"] = self.dd_tipositem.get()
            self.bancos_salvos[self.current_banco_name] = cfg
            salvar_bancos(self.bancos_salvos)
        self._set_status(f"Tipo de Item selecionado: {self.dd_tipositem.get()}")

    def _carregar_tipo_itens(self, restore_only=False):
        """
        Preenche o ComboBox self.dd_tipositem com os nomes de "TiposItem" e mantém o mapa nome->id em tipositem_dict.
        Se existir coluna id_projeto, filtra pelo projeto selecionado.
        restore_only=True: apenas tenta restaurar seleção salva, sem consultar o banco (se já tiver valores).
        """
        # se só queremos restaurar e já há valores, tenta setar e sai
        if restore_only and self.dd_tipositem.cget("values"):
            cfg = self._obter_config_atual() or {}
            saved = (cfg or {}).get("tipositem")
            if saved and saved in self.dd_tipositem.cget("values"):
                self.dd_tipositem.set(saved)
            return

        config = self._obter_config_atual()
        if not config:
            self.dd_tipositem.configure(values=["Selecione uma conexão"])
            self.dd_tipositem.set("Selecione uma conexão")
            return

        projeto_str = self.dd_projetos.get()
        if projeto_str not in projetos_dict:
            self.dd_tipositem.configure(values=["Selecione um projeto"])
            self.dd_tipositem.set("Selecione um projeto")
            return
        projeto_id = projetos_dict[projeto_str]

        db_config = {k: config.get(k) for k in ("host","port","user","password","dbname")}

        try:
            with psycopg2.connect(**db_config) as conn:
                with conn.cursor() as cur:
                    # verificar se existe coluna id_projeto em "TiposItem"
                    cur.execute("""
                        SELECT 1
                        FROM information_schema.columns
                        WHERE table_name = 'TiposItem' AND column_name = 'id_projeto'
                        LIMIT 1;
                    """)
                    has_proj_col = cur.fetchone() is not None

                    if has_proj_col:
                        cur.execute('SELECT id_tipoitem, nome FROM "TiposItem" WHERE id_projeto = %s ORDER BY nome;', (projeto_id,))
                    else:
                        cur.execute('SELECT id_tipoitem, nome FROM "TiposItem" ORDER BY nome;')

                    rows = cur.fetchall()

            valores = ["Todos"]  # ✅ Adiciona opção "Todos" no início
            tipositem_dict.clear()
            tipositem_dict["Todos"] = None  # ✅ Mapeia "Todos" para None
            
            for _id, nome in rows:
                if nome is None:
                    continue
                valores.append(nome)
                tipositem_dict[nome] = _id

            if len(valores) == 1:  # Só tem "Todos"
                self.dd_tipositem.configure(values=["Nenhum tipo encontrado"])
                self.dd_tipositem.set("Nenhum tipo encontrado")
                self._set_status("Nenhum Tipo de Item encontrado.")
                return

            self.dd_tipositem.configure(values=valores)

            # tenta restaurar seleção salva; senão, seleciona "Todos"
            cfg = self._obter_config_atual() or {}
            saved = (cfg or {}).get("tipositem")
            if saved and saved in valores:
                self.dd_tipositem.set(saved)
            else:
                self.dd_tipositem.set("Todos")  # ✅ Padrão é "Todos"
                # persiste "Todos" como default
                if self.current_banco_name:
                    cfg = self._obter_config_atual() or {}
                    cfg["tipositem"] = "Todos"
                    self.bancos_salvos[self.current_banco_name] = cfg
                    salvar_bancos(self.bancos_salvos)

            self._set_status(f"{len(valores)-1} Tipo(s) de Item carregado(s) + Opção 'Todos'.")

        except Exception as e:
            self.dd_tipositem.configure(values=[f"Erro: {e}"])
            self.dd_tipositem.set(f"Erro: {e}")

    # ---------- Fluxo principal ----------
    def _buscar_projetos(self):
        config = self._obter_config_atual()
        if not config:
            messagebox.showwarning("Atenção", "Selecione ou crie uma conexão primeiro.", parent=self)
            return
        conn_cfg = {k: config.get(k) for k in ("host","port","user","password","dbname")}
        try:
            with psycopg2.connect(**conn_cfg) as conn:
                cur = conn.cursor()
                cur.execute('SELECT id_projeto, sigla, nome FROM "Projetos" ORDER BY sigla')
                projetos = cur.fetchall()

            menu_vals = []
            projetos_dict.clear()
            for id_projeto, sigla, nome in projetos:
                label = f"{sigla} - {nome}"
                projetos_dict[label] = id_projeto
                menu_vals.append(label)

            if not menu_vals:
                raise ValueError("Nenhum projeto encontrado.")

            self.dd_projetos.configure(values=menu_vals)
            self.dd_projetos.set(menu_vals[0])

            # Persistir projeto escolhido na conexão
            self.current_config = self._obter_config_atual() or {}
            self.current_config["projeto"] = self.dd_projetos.get()
            self.bancos_salvos[self.current_banco_name] = self.current_config
            salvar_bancos(self.bancos_salvos)

            self._set_status(f"{len(menu_vals)} projeto(s) carregado(s).")

            # Carrega tipos imediatamente
            self._carregar_tipo_itens()

        except Exception as e:
            messagebox.showerror("Erro ao buscar projetos", str(e), parent=self)

    # ======= Iteração de arquivos por linha (prioriza “Arquivos da Revisão”) =======
    def _iter_row_files(self):
        """
        Para cada linha do resultado bruto, retorna tuplas:
        (item_nome, revisao, nome_container, nome_blob)
        Priorizando 'Arquivos da Revisão' e incluindo metadados 'arquivo'.
        """
        if not self._consulta_raw:
            return

        for r in self._consulta_raw:
            if not isinstance(r, dict):
                continue

            item_nome = r.get("Item Nome") or r.get("c5") or "sem_nome"
            revisao   = r.get("Revisão")   or r.get("c6") or ""

            # 1) Arquivos da Revisão (lista)
            arqs_rev = r.get("Arquivos da Revisão")
            # pode vir como texto, então tenta jsonificar
            try:
                if isinstance(arqs_rev, str):
                    import json as _json
                    arqs_rev = _json.loads(arqs_rev)
            except Exception:
                pass

            if isinstance(arqs_rev, list):
                for f in arqs_rev:
                    if not isinstance(f, dict):
                        continue
                    cont = (f.get("nome_container") or f.get("nomecontainer") or "").strip()
                    blob = _best_blob_path(f)
                    if cont and blob:
                        yield (_fs_safe(item_nome), str(revisao).strip(), cont, blob)

            # 2) Metadados tipo 'arquivo'
            meta = r.get("metadados") or r.get("c10") or {}
            if isinstance(meta, dict):
                for _k, v in meta.items():
                    if isinstance(v, dict):
                        cont = (v.get("nome_container") or v.get("nomecontainer") or "").strip()
                        blob = _best_blob_path(v)
                        if cont and blob:
                            yield (_fs_safe(item_nome), str(revisao).strip(), cont, blob)

    # ======= Gera abas só das TABELAS =======
    def _build_table_sheet_dfs(self):
        """
        Cria [(sheet_name, df)] somente com colunas da TABELA + 'Item Nome'.
        Não inclui metadados escalares nem 'Revisão'.
        Não gera linhas para itens sem entradas na tabela.
        """
        if not self._consulta_raw:
            return []

        # Quais metadados são tabelas?
        table_keys = set()
        for r in self._consulta_raw:
            meta = r.get("metadados") or r.get("c10") or {}
            if isinstance(meta, dict):
                for k, v in meta.items():
                    if isinstance(v, list):
                        table_keys.add(k)

        sheets = []
        for tk in sorted(table_keys, key=str.casefold):
            # União das colunas internas da tabela
            table_col_keys = set()
            for r in self._consulta_raw:
                meta = r.get("metadados") or r.get("c10") or {}
                tab = (meta or {}).get(tk, [])
                if isinstance(tab, list):
                    for entry in tab:
                        if isinstance(entry, dict):
                            table_col_keys.update(entry.keys())

            table_cols = sorted(table_col_keys, key=str.casefold)
            ordered_cols = ["Item Nome"] + table_cols

            # Linhas = apenas entradas reais da tabela
            linhas = []
            for r in self._consulta_raw:
                item_nome = r.get("Item Nome") or r.get("c5") or ""
                meta = r.get("metadados") or r.get("c10") or {}
                tab = (meta or {}).get(tk, [])

                if isinstance(tab, list) and tab:
                    for entry in tab:
                        row = {"Item Nome": item_nome}
                        for ck in table_cols:
                            cv = entry.get(ck, "")
                            if cv is None:
                                row[ck] = ""
                            elif isinstance(cv, (list, dict)):
                                row[ck] = json.dumps(cv, ensure_ascii=False)
                            else:
                                row[ck] = str(cv)
                        linhas.append(row)

            if linhas:
                df_tab = pd.DataFrame(linhas, columns=ordered_cols)
                sheets.append((self._excel_sheet_name(tk), df_tab))

        return sheets

    # ======= Coleta pares (container, blob) para download =======
   # ======= Coleta pares (container, blob) para download =======
    def _collect_azure_pairs(self):
        """
        Coleta:
        - pares (container, blob)
        - info de criptografia associada (criptografado, chaveiv)

        Retorna: (pairs, crypto_info)
        where:
          pairs = lista ordenada de (container, blob_original)
          crypto_info[(container, blob_normalizado)] = {"iv": str, "criptografado": bool}
        """
        pairs = set()
        crypto_info = {}
        if not self._consulta_raw:
            return [], {}

        total_arqs_rev = 0
        total_meta_arq = 0

        for r in self._consulta_raw:
            # Arquivos da Revisão
            arqs_rev = r.get("Arquivos da Revisão")
            try:
                if isinstance(arqs_rev, str):
                    import json as _json
                    arqs_rev = _json.loads(arqs_rev)
            except Exception:
                pass

            if isinstance(arqs_rev, list):
                for f in arqs_rev:
                    if not isinstance(f, dict):
                        continue
                    cont = (f.get("nome_container") or f.get("nomecontainer") or "").strip()
                    blob = _best_blob_path(f)
                    if cont and blob:
                        pairs.add((cont, blob))
                        total_arqs_rev += 1

                        iv = (f.get("chaveiv") or "").strip()
                        criptografado = bool(f.get("criptografado"))
                        if iv or criptografado:
                            bn_norm = _normalize_blob_name(blob)
                            if AZURE_LOWERCASE_BLOB:
                                bn_norm = bn_norm.lower()
                            crypto_info[(cont, bn_norm)] = {
                                "iv": iv,
                                "criptografado": criptografado,
                            }

            # Metadados arquivo
            meta = r.get("metadados") or r.get("c10") or {}
            if isinstance(meta, dict):
                for _k, v in meta.items():
                    if isinstance(v, dict):
                        cont = (v.get("nome_container") or v.get("nomecontainer") or "").strip()
                        blob = _best_blob_path(v)
                        if cont and blob:
                            pairs.add((cont, blob))
                            total_meta_arq += 1

                            iv = (v.get("chaveiv") or "").strip()
                            criptografado = bool(v.get("criptografado"))
                            if iv or criptografado:
                                bn_norm = _normalize_blob_name(blob)
                                if AZURE_LOWERCASE_BLOB:
                                    bn_norm = bn_norm.lower()
                                crypto_info[(cont, bn_norm)] = {
                                    "iv": iv,
                                    "criptografado": criptografado,
                                }

        if not pairs:
            _log_both(self.text_output, "Coleta Azure: nenhum par (container, blob) foi encontrado nos resultados.", "warn")
        else:
            _log_both(self.text_output, f"Coleta Azure: {len(pairs)} par(es) único(s) coletado(s).", "info")
            _log_both(self.text_output, f"  - Arquivos da Revisão: {total_arqs_rev}", "info")
            _log_both(self.text_output, f"  - Metadados tipo arquivo: {total_meta_arq}", "info")
            for i, (c, b) in enumerate(sorted(pairs), start=1):
                _log_both(self.text_output, f"  {i:03d}. {c}/{b}", "info")

        return sorted(pairs), crypto_info

    # ======= Download com variações (usa helpers _build_blob_variants/_try_download_variants) =======
  # ======= Download com variações =======
    def _download_pairs_to(self, dest_root: str, azure_conn_str: str):
        pairs, _ = self._collect_azure_pairs()
        if not pairs:
            _log_both(self.text_output, "Nenhum metadado de arquivo com container/blob foi encontrado.", "warn")
            return 0

        bsc = _get_blob_service_client(azure_conn_str)
        _ensure_dir(dest_root)

        ok = 0
        for cont, blob in pairs:
            try:
                local_path = _download_blob_to_path(
                    bsc, cont, blob, dest_root,
                    force_lower=AZURE_LOWERCASE_BLOB
                )
                _log_both(self.text_output, f"OK: {cont}/{blob} -> {local_path}", "ok")
                ok += 1
            except Exception as e:
                _log_both(self.text_output, f"ERRO ao baixar {cont}/{blob}: {e}", "error")
        return ok



    def _baixar_arquivos_azure(self):
        if not self._consulta_raw:
            messagebox.showinfo("Azure", "Execute a consulta primeiro.", parent=self)
            return

        az = self._get_azure_conn_str()
        if not az:
            messagebox.showwarning(
                "Azure",
                "Esta empresa não possui AZURE_CONNECTION_STRING no JSON.\n"
                "Edite a conexão e informe a string do Azure.",
                parent=self
            )
            return

        base_dir = filedialog.askdirectory(
            parent=self,
            title="Escolha a pasta onde salvar os arquivos do Azure"
        )
        if not base_dir:
            base_dir = DEFAULT_AZURE_DOWNLOAD_DIR

        _ensure_dir(base_dir)
        _log_both(self.text_output, f"Iniciando download Azure para: {base_dir}", "info")

        try:
            qtd = self._download_pairs_to(base_dir, az)  # ✅ passa a string da empresa
            messagebox.showinfo("Azure", f"Download concluído. Arquivos processados: {qtd}", parent=self)
        finally:
            self._set_status("Downloads Azure finalizados.")


    # ---------- Consulta SQL (metadados dinâmicos) ----------
        # ---------- Consulta SQL (metadados dinâmicos) ----------
    def _executar_consulta_metadados(self):
        config = self._obter_config_atual()
        if not config:
            messagebox.showwarning("Atenção", "Selecione ou crie uma conexão primeiro.", parent=self)
            return

        # Limpa o log anterior
        text_log_delete(self.text_output)

        projeto_str = self.dd_projetos.get()
        if projeto_str not in projetos_dict:
            messagebox.showwarning("Atenção", "Projeto inválido. Clique em 'Buscar Projetos' e selecione novamente.", parent=self)
            return
        projeto_id = projetos_dict[projeto_str]

        tipo_nome = self.dd_tipositem.get()
        if tipo_nome not in tipositem_dict:
            messagebox.showwarning("Atenção", "Tipo de Item inválido. Recarregue os tipos.", parent=self)
            return
        
        # ✅ Se for "Todos", pega todos os IDs de tipos do projeto
        if tipo_nome == "Todos":
            tipo_ids = [id_tipo for nome, id_tipo in tipositem_dict.items() if nome != "Todos" and id_tipo is not None]
            if not tipo_ids:
                messagebox.showwarning("Atenção", "Nenhum tipo de item disponível.", parent=self)
                return
        else:
            tipo_id = tipositem_dict[tipo_nome]
            tipo_ids = [tipo_id]

        db_config = {k: config.get(k) for k in ("host","port","user","password","dbname")}

        # DEBUG: Log da consulta SQL
        _log_both(self.text_output, "=== CONSULTA SQL QUE SERÁ EXECUTADA ===", "info")
        _log_both(self.text_output, CONSULTA_SQL, "info")
        _log_both(self.text_output, "=== FIM DA CONSULTA SQL ===", "info")
        
        # DEBUG: Log dos parâmetros
        _log_both(
            self.text_output,
            f"Parâmetros: projeto_id={projeto_id}, tipo_ids={tipo_ids}, incluir_tabela={bool(self.settings.get('import_table', True))}",
            "info"
        )

        try:
            # ---------- Executa SQL ----------
            with psycopg2.connect(**db_config) as conn:
                with conn.cursor(cursor_factory=pgx.RealDictCursor) as cur:
                    _log_both(self.text_output, "Executando consulta SQL...", "info")
                    cur.execute(
                        CONSULTA_SQL,
                        {
                            'projeto_id': projeto_id,
                            'tipo_ids': tipo_ids,  # ✅ Agora pode ser lista com múltiplos IDs
                            'incluir_tabela': bool(self.settings.get("import_table", True)),
                        }
                    )
                    _log_both(self.text_output, "Consulta executada, buscando resultados...", "info")
                    rows = cur.fetchall()
                    _log_both(self.text_output, f"Resultados obtidos: {len(rows)} linhas", "info")

            # Guarda o bruto para montar abas por tabela e para o salvar estruturado
            self._consulta_raw = rows

            # --------- Helpers locais ---------
            def _local_jsonify(val):
                """Se vier string JSON, tenta carregar; caso contrário devolve original."""
                if isinstance(val, str):
                    try:
                        return json.loads(val)
                    except Exception:
                        return val
                return val

            def _get_tipo(r):
                # da SQL: ti.nome AS tipoitem
                return (
                    r.get("Tipo Item")
                    or r.get("tipoitem")
                    or ""
                )

            def _get_nome(r):
                # da SQL: d.nome AS nome_documento
                return (
                    r.get("Item Nome")
                    or r.get("nome_documento")
                    or ""
                )

            def _get_rev(r):
                # da SQL: r.numero
                return (
                    r.get("Revisão")
                    or r.get("numero")
                    or ""
                )

            # ---------- Nenhum registro ----------
            if not rows:
                text_log_insert(self.text_output, "Nenhum registro retornado pela consulta.", "warn")
                self._consulta_df = None
                self._consulta_raw = None
                self.btn_export_consulta.configure(state="disabled")
                self.btn_salvar_estruturado.configure(state="disabled")
                self.btn_baixar_azure.configure(state="disabled")
                if hasattr(self, "tree"):
                    for i in self.tree.get_children():
                        self.tree.delete(i)
                    self.tree.configure(columns=[])
                return

            # ---------- Coleta nomes de metadados ----------
            meta_keys = set()
            for r in rows:
                meta = r.get("metadados") or r.get("c10")
                if isinstance(meta, dict):
                    meta_keys.update(meta.keys())

            # Colunas fixas (COM "Arquivos da Revisão")
            base_cols = [
                ("Tipo Item", None),
                ("Item Nome", None),
                ("Revisão", None),
                ("Arquivos da Revisão", None),
            ]
            meta_cols_sorted = sorted(meta_keys, key=lambda s: s.lower())
            all_cols = [bc[0] for bc in base_cols] + meta_cols_sorted

            # ---------- Monta a Treeview ----------
            for i in self.tree.get_children():
                self.tree.delete(i)
            self.tree["columns"] = all_cols
            for col in all_cols:
                self.tree.heading(col, text=col)
                width = 400 if col == "Arquivos da Revisão" else 160
                self.tree.column(col, width=width, stretch=True, anchor="w")

            # ---------- Achata linhas para DataFrame / Treeview ----------
            flattened_records = []
            for r in rows:
                tipo = _get_tipo(r)
                nome = _get_nome(r)
                rev  = _get_rev(r)

                meta = r.get("metadados") or r.get("c10")
                meta = meta if isinstance(meta, dict) else {}

                # Processa "Arquivos da Revisão"
                arqs = _local_jsonify(r.get("Arquivos da Revisão"))
                arquivos_formatados = ""

                if isinstance(arqs, list) and arqs:
                    arquivos_objetos = []

                    for f in arqs:
                        if not isinstance(f, dict):
                            continue

                        # Nome amigável
                        nome_amigavel = (
                            (f.get("arquivo_nome") or f.get("nome") or "").strip()
                            or os.path.basename(_normalize_blob_name(_best_blob_path(f)))
                        ).strip()

                        blob = _best_blob_path(f)
                        container = (f.get("nome_container") or f.get("nomecontainer") or "").strip()
                        id_doc = f.get("id_documento") or f.get("id_arquivo")
                        caminho = f.get("caminho_local") or ""

                        if blob and container:
                            arquivo_obj = {
                                "Nome": nome_amigavel,
                                "valor": blob,
                                "id_documento": id_doc,
                                "nome_container": container,
                                "nome_blob": blob,
                                "caminho_local": caminho,
                            }
                            arquivos_objetos.append(arquivo_obj)

                    if arquivos_objetos:
                        if len(arquivos_objetos) == 1:
                            arquivos_formatados = json.dumps(arquivos_objetos[0], ensure_ascii=False)
                        else:
                            arquivos_formatados = json.dumps(arquivos_objetos, ensure_ascii=False)

                row_dict = {
                    "Tipo Item": tipo,
                    "Item Nome": nome,
                    "Revisão":  rev,
                    "Arquivos da Revisão": arquivos_formatados,
                }

                # Metadados em colunas
                for k in meta_cols_sorted:
                    v = meta.get(k, "")
                    if v is None:
                        row_dict[k] = ""
                    elif isinstance(v, (list, dict)):
                        row_dict[k] = json.dumps(v, ensure_ascii=False)
                    else:
                        row_dict[k] = str(v)

                flattened_records.append(row_dict)
                values = [row_dict.get(c, "") for c in all_cols]
                self.tree.insert("", "end", values=values)

            # DataFrame final
            self._consulta_df = pd.DataFrame(flattened_records)
            self.btn_export_consulta.configure(state="normal")
            self.btn_salvar_estruturado.configure(state="normal")
            self.btn_baixar_azure.configure(state="normal")

            text_log_insert(self.text_output, f"Consulta OK. Linhas: {len(flattened_records)}", "ok")
            try:
                preview = self._consulta_df.head(3).to_string(index=False)
                text_log_insert(self.text_output, preview, "info")
            except Exception:
                pass
            self._set_status(f"Consulta concluída. {len(flattened_records)} linha(s) retornadas.")

        except Exception as e:
            self._consulta_df = None
            self._consulta_raw = None
            self.btn_export_consulta.configure(state="disabled")
            self.btn_salvar_estruturado.configure(state="disabled")
            self.btn_baixar_azure.configure(state="disabled")
            try:
                for i in self.tree.get_children():
                    self.tree.delete(i)
                self.tree.configure(columns=[])
            except Exception:
                pass
            
            # Log detalhado no text_output
            import traceback
            full_traceback = traceback.format_exc()
            
            _log_both(self.text_output, "=== ERRO DETALHADO ===", "error")
            _log_both(self.text_output, full_traceback, "error")
            _log_both(self.text_output, "=== FIM DO ERRO ===", "error")
            
            # Mostra mensagem resumida na messagebox
            error_msg = f"Erro na consulta SQL:\n\n{str(e)}"
            formatted_msg = '\n'.join([error_msg[i:i+100] for i in range(0, len(error_msg), 100)])
            
            messagebox.showerror(
                "Erro na consulta", 
                formatted_msg, 
                parent=self
            )
            
            if len(str(e)) > 200:
                self._show_detailed_error(
                    "Erro Detalhado na Consulta",
                    f"Erro: {str(e)}\n\nTraceback completo:\n{full_traceback}"
                )

   
    def _exportar_consulta_df(self):
        if self._consulta_df is None or self._consulta_df.empty:
            messagebox.showinfo("Exportar", "Não há resultado de consulta para exportar.", parent=self)
            return
        caminho = filedialog.asksaveasfilename(
            parent=self,
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
            title="Salvar resultado da consulta"
        )
        if not caminho:
            return
        try:
            if caminho.lower().endswith(".csv"):
                self._consulta_df.to_csv(caminho, index=False, encoding="utf-8-sig")
            else:
                with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
                    self._consulta_df.to_excel(writer, sheet_name=self._excel_sheet_name("Geral"), index=False)
                    for sheet_name, df_tab in self._build_table_sheet_dfs():
                        df_tab.to_excel(writer, sheet_name=sheet_name, index=False)
            messagebox.showinfo("Exportado", f"Arquivo salvo em:\n{caminho}", parent=self)
        except Exception as e:
            messagebox.showerror("Erro ao exportar", str(e), parent=self)

    def _salvar_estruturado(self):
        """
        Estrutura:

        <Projeto>\
        <Tipo de Item>\
            Dados - <Tipo>.xlsx
            Documentos\
            <Nome_doc>\
                Rev 0\
                Rev 1\
                ...

        Regras:
        - NÃO cria pastas Rev X na fase de planejamento.
        - Só cria Rev X quando realmente for escrever um arquivo.
        - Se nenhum arquivo for gravado numa revisão, remove Rev X (cleanup).
        """
        if self._consulta_df is None or self._consulta_df.empty or not self._consulta_raw:
            messagebox.showinfo("Salvar Estruturado", "Não há dados de consulta para salvar.", parent=self)
            return

        base_dir = filedialog.askdirectory(parent=self, title="Escolha a pasta onde salvar a estrutura")
        if not base_dir:
            return

        projeto_label = self.dd_projetos.get().strip() or "Projeto"
        projeto_dir = os.path.join(base_dir, _fs_safe(projeto_label))
        _ensure_dir(projeto_dir)

        # ---------------- Helpers locais ----------------
        def _jsonify_local(val):
            if isinstance(val, (dict, list)):
                return val
            if isinstance(val, str):
                try:
                    return json.loads(val)
                except Exception:
                    return None
            return None

        def _rev_key(v):
            s = "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)
            s = s.strip()
            return s if s else "0"

        def _row_key_from_raw(raw):
            tipo = raw.get("Tipo Item") or raw.get("tipoitem") or "Sem Tipo"
            nome = _fs_safe(raw.get("Item Nome") or raw.get("nome_documento") or "sem_nome")
            rev  = _rev_key(raw.get("Revisão") or raw.get("numero"))
            return (tipo, nome, rev)

        def _row_key_from_dfrow(row):
            tipo = row.get("Tipo Item") or "Sem Tipo"
            nome = _fs_safe(row.get("Item Nome", "sem_nome"))
            rev  = _rev_key(row.get("Revisão"))
            return (tipo, nome, rev)

        def _collect_file_refs(raw_list):
            """
            Coleta referências de arquivos (não baixa).
            Retorna:
            rev_files:  list[dict]  (Arquivos da Revisão)
            meta_files: list[(meta_nome, dict)] (metadados tipo arquivo)
            Só entra se cont+blob existirem.
            """
            rev_files = []
            meta_files = []

            # dedupe por (container, blob_norm)
            seen = set()

            for raw in raw_list:
                # A) Arquivos da Revisão
                arqs_rev = _jsonify_local(raw.get("Arquivos da Revisão"))
                if isinstance(arqs_rev, list):
                    for f in arqs_rev:
                        if not isinstance(f, dict):
                            continue
                        cont = (f.get("nome_container") or f.get("nomecontainer") or "").strip()
                        blob = _best_blob_path(f)
                        if not cont or not blob:
                            continue
                        bn = _normalize_blob_name(blob)
                        if AZURE_LOWERCASE_BLOB:
                            bn = bn.lower()
                        k = (cont, bn)
                        if k in seen:
                            continue
                        seen.add(k)
                        rev_files.append(f)

                # B) Metadados tipo arquivo
                meta = raw.get("metadados") or raw.get("c10") or {}
                if isinstance(meta, dict):
                    for meta_nome, meta_valor in meta.items():
                        if not isinstance(meta_valor, dict):
                            continue
                        cont = (meta_valor.get("nome_container") or meta_valor.get("nomecontainer") or "").strip()
                        blob = _best_blob_path(meta_valor)
                        if not cont or not blob:
                            continue
                        bn = _normalize_blob_name(blob)
                        if AZURE_LOWERCASE_BLOB:
                            bn = bn.lower()
                        k = (cont, bn)
                        if k in seen:
                            # mesmo arquivo já apareceu em Arquivos da Revisão; mantém só 1 cópia
                            # (o metadado vai apontar pro mesmo caminho depois)
                            meta_files.append((meta_nome, meta_valor))
                            continue
                        seen.add(k)
                        meta_files.append((meta_nome, meta_valor))

            return rev_files, meta_files

        # ---------------- Indexa raws por chave ----------------
        raw_by_key = {}
        for raw in self._consulta_raw:
            k = _row_key_from_raw(raw)
            raw_by_key.setdefault(k, []).append(raw)

        tipos_encontrados = (
            self._consulta_df.get("Tipo Item")
            .dropna()
            .astype(str)
            .unique()
            .tolist()
        )

        # ---------------- 1) Planeja caminhos p/ Excel (SEM criar pastas Rev) ----------------
        # paths_rev_excel[(tipo,item,rev)] = [relpath1, relpath2, ...]  (relativos ao tipo_dir)
        # paths_meta_excel[(tipo,item,rev)][meta_nome] = relpath
        paths_rev_excel = {}
        paths_meta_excel = {}

        # Para garantir nomes únicos por revisão sem consultar filesystem
        name_counter = {}  # key: (tipo,item,rev, base_lower, ext_lower) -> count

        def _unique_name_planned(tipo, item, rev, preferred_filename):
            base, ext = os.path.splitext(preferred_filename)
            base_fs = _fs_safe(base)
            ext_fs = ext  # mantém extensão original
            kk = (tipo, item, rev, base_fs.lower(), ext_fs.lower())
            n = name_counter.get(kk, 0) + 1
            name_counter[kk] = n
            if n == 1:
                return f"{base_fs}{ext_fs}"
            return f"{base_fs} ({n}){ext_fs}"

        for key, raw_list in raw_by_key.items():
            tipo_item, item_nome_clean, rev = key
            rev_files, meta_files = _collect_file_refs(raw_list)

            # Se não tem referência nenhuma, não planeja nada
            if not rev_files and not meta_files:
                continue

            # Excel base (tipo_dir). O relpath não depende de criar a pasta.
            rel_rev_dir = os.path.join("Documentos", item_nome_clean or "sem_nome", f"Rev {rev}")

            paths_rev_excel.setdefault(key, [])
            paths_meta_excel.setdefault(key, {})

            # Mapeia (cont,bn) -> relpath (pra metadado reaproveitar sem duplicar)
            blob_to_rel = {}

            # A) Arquivos da Revisão (lista)
            for f in rev_files:
                cont = (f.get("nome_container") or f.get("nomecontainer") or "").strip()
                blob = _best_blob_path(f)
                bn = _normalize_blob_name(blob)
                if AZURE_LOWERCASE_BLOB:
                    bn = bn.lower()

                filename_pref = _preferred_filename(f, bn)
                filename = _unique_name_planned(tipo_item, item_nome_clean, rev, filename_pref)

                rel = os.path.join(rel_rev_dir, filename)
                paths_rev_excel[key].append(rel)
                blob_to_rel[(cont, bn)] = rel

            # B) Metadados tipo arquivo
            for meta_nome, meta_valor in meta_files:
                cont = (meta_valor.get("nome_container") or meta_valor.get("nomecontainer") or "").strip()
                blob = _best_blob_path(meta_valor)
                bn = _normalize_blob_name(blob)
                if AZURE_LOWERCASE_BLOB:
                    bn = bn.lower()

                # se esse blob já foi planejado em Arquivos da Revisão, aponta pro mesmo relpath
                rel_existing = blob_to_rel.get((cont, bn))
                if rel_existing:
                    paths_meta_excel[key][meta_nome] = rel_existing
                    continue

                filename_pref = _preferred_filename(meta_valor, bn)
                filename = _unique_name_planned(tipo_item, item_nome_clean, rev, filename_pref)

                rel = os.path.join(rel_rev_dir, filename)
                paths_meta_excel[key][meta_nome] = rel
                blob_to_rel[(cont, bn)] = rel

        # ---------------- 2) Gera Excel por Tipo (cria só pasta do tipo, não Rev) ----------------
        for tipo_item in tipos_encontrados:
            tipo_dir = os.path.join(projeto_dir, _fs_safe(tipo_item))
            _ensure_dir(tipo_dir)

            df_tipo = self._consulta_df[self._consulta_df["Tipo Item"] == tipo_item]
            if df_tipo.empty:
                continue

            df_out = df_tipo.copy().reset_index(drop=True)

            colunas_fixas = {
                "ID Documento",
                "ID Revisão",
                "Tipo Item",
                "Item Nome",
                "Revisão",
                "Arquivos da Revisão",
            }
            meta_cols = [c for c in df_out.columns if c not in colunas_fixas]

            rows_files_for_excel = {}
            rows_meta_files_for_excel = {}

            for idx, row in df_out.iterrows():
                key = _row_key_from_dfrow(row)

                rels = paths_rev_excel.get(key, [])
                rows_files_for_excel[idx] = rels
                df_out.at[idx, "Arquivos da Revisão"] = "; ".join(rels) if rels else ""

                meta_map = paths_meta_excel.get(key, {})
                for col in meta_cols:
                    rel_meta = meta_map.get(col)
                    if rel_meta:
                        df_out.at[idx, col] = rel_meta
                        rows_meta_files_for_excel.setdefault(idx, {})[col] = rel_meta

            excel_path = os.path.join(tipo_dir, f"Dados - {_fs_safe(tipo_item)}.xlsx")

            try:
                with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
                    sheet_name = self._excel_sheet_name("Geral")
                    df_out.to_excel(writer, sheet_name=sheet_name, index=False)

                    ws = writer.sheets[sheet_name]
                    col_index = {col: i + 1 for i, col in enumerate(df_out.columns)}

                    # Hyperlinks relativos ao .xlsx
                    for idx in range(len(df_out)):
                        excel_row = idx + 2

                        rels = rows_files_for_excel.get(idx, [])
                        if rels and "Arquivos da Revisão" in col_index:
                            target = rels[0].replace("\\", "/")
                            cidx = col_index["Arquivos da Revisão"]
                            cell = ws.cell(row=excel_row, column=cidx)
                            cell.hyperlink = target
                            cell.style = "Hyperlink"

                        meta_map = rows_meta_files_for_excel.get(idx, {})
                        for col, rel_meta in meta_map.items():
                            if col not in col_index:
                                continue
                            target = rel_meta.replace("\\", "/")
                            cidx = col_index[col]
                            cell = ws.cell(row=excel_row, column=cidx)
                            cell.hyperlink = target
                            cell.style = "Hyperlink"

                    # Abas de tabelas (se houver)
                    for sheet_name_tab, df_tab in self._build_table_sheet_dfs():
                        itens_tipo = df_out["Item Nome"].unique()
                        df_tab_tipo = df_tab[df_tab["Item Nome"].isin(itens_tipo)]
                        if not df_tab_tipo.empty:
                            df_tab_tipo.to_excel(writer, sheet_name=sheet_name_tab, index=False)

                _log_both(self.text_output, f"✓ Excel criado: {excel_path}", "ok")
            except Exception as e:
                _log_both(self.text_output, f"✗ Erro ao criar Excel ({tipo_item}): {e}", "error")

        # ---------------- 3) Download Azure (cria Rev SOMENTE ao gravar) + cleanup ----------------
        try:
            # ✅ agora pega a string do Azure da empresa selecionada
            azure_conn_str = (self._get_azure_conn_str() or "").strip()
            if not azure_conn_str:
                messagebox.showinfo(
                    "Estrutura criada",
                    f"Excel(s) gerados em:\n{projeto_dir}\n\n(sem download Azure: empresa sem AZURE_CONNECTION_STRING)",
                    parent=self
                )
                return

            if not messagebox.askyesno(
                "Baixar Azure?",
                "Deseja baixar os arquivos do Azure para as pastas das revisões?\n"
                "(Obs.: as pastas Rev só serão criadas quando um arquivo for gravado.)",
                parent=self
            ):
                messagebox.showinfo(
                    "Estrutura criada",
                    f"Excel(s) gerados em:\n{projeto_dir}\n\n(sem criar pastas Rev)",
                    parent=self
                )
                return

            # ✅ usa BlobServiceClient da empresa selecionada
            bsc = _get_blob_service_client(azure_conn_str)

            # chave de criptografia do banco (da empresa atual)
            cripto_key = self._get_cripto_key()

            baixados_total = 0
            rev_dirs_created = 0
            rev_dirs_removed = 0

            # Processa só chaves que têm algo planejado
            for key, raw_list in raw_by_key.items():
                tipo_item, item_nome_clean, rev = key
                planned_rels = paths_rev_excel.get(key, [])
                planned_meta = paths_meta_excel.get(key, {})

                if not planned_rels and not planned_meta:
                    continue

                # Recoleta refs para baixar (mantém cont/blob/iv)
                rev_files, meta_files = _collect_file_refs(raw_list)

                tipo_dir = os.path.join(projeto_dir, _fs_safe(tipo_item))

                # contador de gravados nessa revisão
                saved_this_rev = 0

                # A pasta Rev (absoluta) será criada SOMENTE na hora de salvar um arquivo
                rev_abs_dir = os.path.join(tipo_dir, "Documentos", item_nome_clean or "sem_nome", f"Rev {rev}")

                # --- baixa arquivos da revisão ---
                for f in rev_files:
                    cont = (f.get("nome_container") or f.get("nomecontainer") or "").strip()
                    blob = _best_blob_path(f)
                    if not cont or not blob:
                        continue
                    bn = _normalize_blob_name(blob)
                    if AZURE_LOWERCASE_BLOB:
                        bn = bn.lower()

                    # encontra o rel planejado para este blob (mesma lógica do planejamento)
                    rel_candidates = paths_rev_excel.get(key, [])
                    rel = None

                    # tenta bater pelo nome preferido (melhor esforço)
                    pref = _preferred_filename(f, bn)
                    for rrel in rel_candidates:
                        if os.path.basename(rrel).lower() == _fs_safe(pref).lower():
                            rel = rrel
                            break
                    if not rel and rel_candidates:
                        rel = rel_candidates[0]
                    if not rel:
                        rel = os.path.join("Documentos", item_nome_clean or "sem_nome", f"Rev {rev}", _fs_safe(pref))

                    local_path = os.path.join(tipo_dir, rel)
                    parent_dir = os.path.dirname(local_path)

                    try:
                        if os.path.exists(local_path):
                            continue

                        # cria a pasta só agora (antes de gravar)
                        if not os.path.exists(parent_dir):
                            _ensure_dir(parent_dir)
                            if parent_dir == rev_abs_dir:
                                rev_dirs_created += 1

                        ok = _try_download_variants(bsc, cont, blob, local_path, self.text_output)
                        if ok:
                            baixados_total += 1
                            saved_this_rev += 1

                            iv_b64 = (f.get("chaveiv") or "").strip()
                            criptografado = bool(f.get("criptografado"))
                            self._decrypt_file_if_needed(local_path, criptografado, iv_b64, cripto_key)

                    except Exception as de:
                        _log_both(self.text_output, f"✗ ERRO ao baixar {cont}/{blob}: {de}", "error")

                # --- baixa metadados tipo arquivo ---
                for meta_nome, meta_valor in meta_files:
                    cont = (meta_valor.get("nome_container") or meta_valor.get("nomecontainer") or "").strip()
                    blob = _best_blob_path(meta_valor)
                    if not cont or not blob:
                        continue
                    bn = _normalize_blob_name(blob)
                    if AZURE_LOWERCASE_BLOB:
                        bn = bn.lower()

                    rel = planned_meta.get(meta_nome)
                    if not rel:
                        pref = _preferred_filename(meta_valor, bn)
                        rel = os.path.join("Documentos", item_nome_clean or "sem_nome", f"Rev {rev}", _fs_safe(pref))

                    local_path = os.path.join(tipo_dir, rel)
                    parent_dir = os.path.dirname(local_path)

                    try:
                        if os.path.exists(local_path):
                            continue

                        if not os.path.exists(parent_dir):
                            _ensure_dir(parent_dir)
                            if parent_dir == rev_abs_dir:
                                rev_dirs_created += 1

                        ok = _try_download_variants(bsc, cont, blob, local_path, self.text_output)
                        if ok:
                            baixados_total += 1
                            saved_this_rev += 1

                            iv_b64 = (meta_valor.get("chaveiv") or "").strip()
                            criptografado = bool(meta_valor.get("criptografado"))
                            self._decrypt_file_if_needed(local_path, criptografado, iv_b64, cripto_key)

                    except Exception as de:
                        _log_both(self.text_output, f"✗ ERRO ao baixar [{meta_nome}] {cont}/{blob}: {de}", "error")

                # --- CLEANUP: se nada foi salvo, remove Rev (e sobe removendo vazios) ---
                try:
                    if saved_this_rev == 0 and os.path.isdir(rev_abs_dir) and not os.listdir(rev_abs_dir):
                        os.rmdir(rev_abs_dir)
                        rev_dirs_removed += 1

                        # tenta remover item_dir se ficou vazio
                        item_dir = os.path.dirname(rev_abs_dir)
                        if os.path.isdir(item_dir) and not os.listdir(item_dir):
                            os.rmdir(item_dir)

                        # tenta remover "Documentos" se ficou vazio
                        docs_root = os.path.dirname(item_dir)
                        if os.path.isdir(docs_root) and not os.listdir(docs_root):
                            os.rmdir(docs_root)
                except Exception:
                    pass

            messagebox.showinfo(
                "Estrutura criada",
                f"Estrutura salva em:\n{projeto_dir}\n\n"
                f"Arquivos baixados: {baixados_total}\n"
                f"Pastas Rev criadas (durante escrita): {rev_dirs_created}\n"
                f"Pastas Rev removidas (vazias): {rev_dirs_removed}",
                parent=self
            )

        except Exception as e:
            _log_both(self.text_output, f"Falha geral no fluxo de download/cleanup: {e}", "error")
            messagebox.showerror("Erro", str(e), parent=self)






    # ---------- Editor de acesso ----------
    def _abrir_editor_acesso(self, novo=False):
        win = ctk.CTkToplevel(self)
        win.title("Novo acesso" if novo else f"Editar acesso: {self.current_banco_name or ''}")
        win.resizable(False, False)
        _fix_to_front(win, self)

        frm = ctk.CTkFrame(win)
        frm.pack(fill="both", expand=True, padx=16, pady=16)
        frm.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(frm, text="Nome da conexão (empresa):").grid(row=0, column=0, sticky="w", padx=(0, 10))
        ent_nome = ctk.CTkEntry(frm, width=360)
        ent_nome.grid(row=0, column=1, sticky="ew", pady=(0, 8))

        def mk_row(i, rotulo, secret=False):
            ctk.CTkLabel(frm, text=rotulo + ":").grid(row=i, column=0, sticky="w", padx=(0, 10))
            e = ctk.CTkEntry(frm, width=360, show="•" if secret else None)
            e.grid(row=i, column=1, sticky="ew", pady=(0, 8))
            return e

        ent_host = mk_row(1, "Host")
        ent_port = mk_row(2, "Porta")
        ent_user = mk_row(3, "Usuário")
        ent_pass = mk_row(4, "Senha", secret=True)
        ent_db   = mk_row(5, "Banco")

        # Mostrar senha (toggle)
        var_show_pw = tk.BooleanVar(master=win, value=False)

        def _toggle_pw():
            ent_pass.configure(show=None if var_show_pw.get() else "•")

        ctk.CTkCheckBox(frm, text="Mostrar senha", variable=var_show_pw, command=_toggle_pw)\
            .grid(row=4, column=2, sticky="w", padx=(10, 0))

        ctk.CTkLabel(frm, text="Projeto (opcional):").grid(row=6, column=0, sticky="w", padx=(0, 10))
        ent_proj = ctk.CTkEntry(frm, width=360)
        ent_proj.grid(row=6, column=1, sticky="ew", pady=(0, 8))

        # ========= CAMPO: AZURE CONNECTION STRING =========
        ctk.CTkLabel(frm, text="AZURE_CONNECTION_STRING:").grid(row=7, column=0, sticky="nw", padx=(0, 10))
        txt_az = ctk.CTkTextbox(frm, width=360, height=90, wrap="word")
        txt_az.grid(row=7, column=1, sticky="ew", pady=(0, 8))

        # ---------- Carrega valores caso edição ----------
        if not novo:
            cfg = self._obter_config_atual() or {}
            ent_nome.insert(0, self.current_banco_name or "")
            ent_nome.configure(state="disabled")
            if cfg:
                ent_host.insert(0, cfg.get("host", ""))
                ent_port.insert(0, str(cfg.get("port", "")))
                ent_user.insert(0, cfg.get("user", ""))
                ent_pass.insert(0, cfg.get("password", ""))
                ent_db.insert(0,   cfg.get("dbname", ""))
                ent_proj.insert(0, cfg.get("projeto", ""))

                # ✅ Agora lê tanto a chave nova quanto a antiga
                az_saved = (cfg.get("AZURE_CONNECTION_STRING") or cfg.get("azure_connection_string") or "").strip()
                if az_saved:
                    txt_az.insert("1.0", az_saved)

        btns = ctk.CTkFrame(frm, fg_color="transparent")
        btns.grid(row=8, column=0, columnspan=3, sticky="ew", pady=(12, 0))
        btns.grid_columnconfigure((0, 1, 2, 3, 4), weight=1)

        def _parse_port(val: str) -> int:
            val = (val or "").strip()
            if not val:
                return 5432
            try:
                p = int(val)
                return p if p > 0 else 5432
            except Exception:
                return 5432

        def _testar_conexao_pg(cfg: dict) -> tuple[bool, str]:
            try:
                with psycopg2.connect(
                    host=cfg["host"],
                    port=_parse_port(cfg.get("port", "")),
                    user=cfg["user"],
                    password=cfg.get("password", ""),
                    dbname=cfg["dbname"],
                    connect_timeout=5
                ):
                    pass
                return True, "PostgreSQL OK!"
            except Exception as e:
                return False, str(e)

        def _testar_conexao_azure(conn_str: str) -> tuple[bool, str]:
            try:
                conn_str = (conn_str or "").strip()
                if not conn_str:
                    return False, "String vazia."
                svc = BlobServiceClient.from_connection_string(conn_str)
                _ = next(iter(svc.list_containers(name_starts_with=None)), None)  # operação leve
                return True, "Azure Blob OK!"
            except Exception as e:
                return False, str(e)

        def salvar():
            nome = ent_nome.get().strip()
            if not nome:
                messagebox.showwarning("Atenção", "Informe um nome para a conexão.", parent=win)
                return

            cfg = {
                "host": ent_host.get().strip(),
                "port": _parse_port(ent_port.get()),
                "user": ent_user.get().strip(),
                "password": ent_pass.get().strip(),
                "dbname": ent_db.get().strip(),
            }
            if not cfg["host"] or not cfg["user"] or not cfg["dbname"]:
                messagebox.showwarning("Atenção", "Host, Usuário e Banco são obrigatórios.", parent=win)
                return

            az = txt_az.get("1.0", "end").strip()
            if az:
                # ✅ Salva no padrão do seu JSON e mantém compatibilidade com versões anteriores
                cfg["AZURE_CONNECTION_STRING"] = az
                cfg["azure_connection_string"] = az  # opcional/compat

            if ent_proj.get().strip():
                cfg["projeto"] = ent_proj.get().strip()

            bancos = carregar_bancos_salvos()
            bancos[nome] = cfg
            salvar_bancos(bancos)

            self.bancos_salvos = bancos
            self.dd_bancos.configure(values=list(self.bancos_salvos.keys()))
            self.dd_bancos.set(nome)

            # ✅ ao salvar, recarrega a config (seu _carregar_config deve aplicar o azure da empresa)
            self._carregar_config()
            self._set_status(f"Conexão '{nome}' salva.")
            win.destroy()

        def testar_pg():
            nome = ent_nome.get().strip() or "(sem nome)"
            cfg = {
                "host": ent_host.get().strip(),
                "port": _parse_port(ent_port.get()),
                "user": ent_user.get().strip(),
                "password": ent_pass.get().strip(),
                "dbname": ent_db.get().strip(),
            }
            ok, msg = _testar_conexao_pg(cfg)
            (messagebox.showinfo if ok else messagebox.showerror)("Teste PostgreSQL", f"{nome}: {msg}", parent=win)

        def testar_azure():
            conn_str = txt_az.get("1.0", "end").strip()
            ok, msg = _testar_conexao_azure(conn_str)
            (messagebox.showinfo if ok else messagebox.showerror)("Teste Azure", f"{msg}", parent=win)

        def excluir():
            if novo:
                win.destroy()
                return
            nome = self.current_banco_name
            if not nome:
                return
            if not messagebox.askyesno(
                "Excluir conexão",
                f"Remover a conexão '{nome}'? Esta ação não pode ser desfeita.",
                parent=win
            ):
                return

            bancos = carregar_bancos_salvos()
            if nome in bancos:
                del bancos[nome]
                salvar_bancos(bancos)

            self.bancos_salvos = bancos
            vals = list(self.bancos_salvos.keys())
            self.dd_bancos.configure(values=vals)

            if vals:
                self.dd_bancos.set(vals[0])
                self._carregar_config()
            else:
                self.dd_bancos.set("")
                self.current_banco_name = None
                self.current_config = None
                self._set_status("Nenhuma conexão configurada.")

            win.destroy()

        ctk.CTkButton(btns, text="Cancelar", command=win.destroy).grid(row=0, column=0, sticky="ew", padx=(0, 6))
        ctk.CTkButton(btns, text="Testar PostgreSQL", command=testar_pg).grid(row=0, column=1, sticky="ew", padx=(0, 6))
        ctk.CTkButton(btns, text="Testar Azure", command=testar_azure).grid(row=0, column=2, sticky="ew", padx=(0, 6))
        ctk.CTkButton(btns, text="Salvar", command=salvar).grid(row=0, column=3, sticky="ew", padx=(0, 6))

        if not novo:
            ctk.CTkButton(
                btns, text="Excluir",
                fg_color="#8B0000", hover_color="#A40000",
                command=excluir
            ).grid(row=0, column=4, sticky="ew")


# =================== Execução ===================
if __name__ == "__main__":
    app = App()
    app.mainloop()

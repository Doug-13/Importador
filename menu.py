# menu.py — versão CustomTkinter (com Exportador)
# -*- coding: utf-8 -*-

import os
import sys
import traceback

# ============================================================
# BOOT LOG (pega erros bem no início, mesmo no --windowed)
# ============================================================
BOOT_LOG = os.path.join(os.getenv("TEMP", "."), "Migracao_BOOT.log")

def boot(msg: str):
    try:
        with open(BOOT_LOG, "a", encoding="utf-8", errors="ignore") as f:
            f.write(msg + "\n")
    except Exception:
        pass

boot("=== START menu.py ===")
boot(f"frozen={getattr(sys, 'frozen', False)} exe={getattr(sys, 'executable', '')}")
boot(f"argv={sys.argv}")
boot(f"cwd={os.getcwd()}")
boot(f"TEMP={os.getenv('TEMP')}")

# ============================================================
# FIX: PyInstaller --windowed pode deixar stdout/stderr = None
# -> manda logs para arquivo no TEMP
# ============================================================
if getattr(sys, "frozen", False):
    try:
        runtime_log = os.path.join(os.getenv("TEMP", "."), "Migracao_Runtime.log")
        f = open(runtime_log, "a", encoding="utf-8", errors="ignore")
        if sys.stdout is None:
            sys.stdout = f
        if sys.stderr is None:
            sys.stderr = f
        boot(f"stdout/stderr redirected to: {runtime_log}")
    except Exception:
        boot("stdout/stderr redirect FAILED:\n" + traceback.format_exc())

boot("before importing hidden_imports/customtkinter...")

# ============================================================
# Imports que podem falhar no onefile -> loga antes de quebrar
# ============================================================
try:
    import hidden_imports  # noqa: F401
    boot("hidden_imports OK")
except Exception:
    boot("hidden_imports FAILED:\n" + traceback.format_exc())
    raise

try:
    import customtkinter as ctk
    boot("customtkinter OK")
except Exception:
    boot("customtkinter FAILED:\n" + traceback.format_exc())
    raise

import subprocess
import platform
import runpy
import tempfile
from datetime import datetime
import tkinter.messagebox as mbox  # para mensagens de erro


# ---------- Cores (light, dark) ----------
PRIMARY      = ("#2563EB", "#3B82F6")  # azul
CARD_BG      = ("#F8FAFC", "#0F172A")  # slate-50 / slate-900
CARD_HOVER   = ("#EEF2FF", "#1F2937")  # indigo-50 / gray-800
TEXT_PRIMARY = ("#0B1B36", "#E5E7EB")  # título
TEXT_HINT    = ("#64748B", "#94A3B8")  # subtítulo
ICON_BG      = ("#E8F0FE", "#1E3A8A")  # bolha do ícone

WINDOW_W, WINDOW_H = 520, 460

# ---------- paths robustos (DEV + PyInstaller onefile) ----------
def app_base_dir() -> str:
    # No PyInstaller (onefile/onedir), os arquivos ficam em sys._MEIPASS
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))

BASE_DIR = app_base_dir()

# Garante que o diretório base esteja no sys.path (ajuda imports internos)
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

# ✅ Seus caminhos
VALIDADOR_PATH  = os.path.join(BASE_DIR, "pages", "Validador",  "validador.py")
MIGRADOR_PATH   = os.path.join(BASE_DIR, "pages", "Importador", "importador.py")
EXPORTADOR_PATH = os.path.join(BASE_DIR, "pages", "Exportador", "exportador.py")

MODULES = {
    "validador":   VALIDADOR_PATH,
    "importador":  MIGRADOR_PATH,
    "exportador":  EXPORTADOR_PATH,
}

# ---------- util ----------
def center_geometry(w, h, root) -> str:
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    x = int((sw - w) / 2)
    y = int((sh - h) / 2.3)
    return f"{w}x{h}+{x}+{y}"

def _python_no_console():
    """
    DEV: Retorna o executável Python mais adequado para abrir janelas GUI sem console.
    EXE: não usado (porque chamamos o próprio sys.executable).
    """
    exe = sys.executable or "python"
    if platform.system().lower().startswith("win"):
        base, name = os.path.split(exe)
        if name.lower() == "python.exe":
            pyw = os.path.join(base, "pythonw.exe")
            if os.path.exists(pyw):
                return pyw
    return exe

# def _popen_no_console(cmd: list[str]):
#     popen_kwargs = {}
#     if platform.system().lower().startswith("win"):
#         # CREATE_NO_WINDOW
#         popen_kwargs["creationflags"] = 0x08000000
#     return subprocess.Popen(cmd, **popen_kwargs)

def _popen_no_console(cmd: list[str], env: dict | None = None):
    popen_kwargs = {"env": env} if env is not None else {}
    if platform.system().lower().startswith("win"):
        popen_kwargs["creationflags"] = 0x08000000  # CREATE_NO_WINDOW
    return subprocess.Popen(cmd, **popen_kwargs)


# def _launch_module(module_key: str):
#     """
#     Abre o módulo em um NOVO processo, e encerra o menu.
#     - Se estiver no EXE (PyInstaller), chama o próprio menu.exe com argumento --module.
#     - Se estiver em DEV, chama pythonw.exe menu.py --module <key>.
#     """
#     if module_key not in MODULES:
#         raise ValueError(f"Módulo inválido: {module_key}")

#     if getattr(sys, "frozen", False):
#         cmd = [sys.executable, "--module", module_key]
#     else:
#         python_exec = _python_no_console()
#         cmd = [python_exec, os.path.abspath(__file__), "--module", module_key]

#     _popen_no_console(cmd)
#     os._exit(0)
def _launch_module(module_key: str):
    if module_key not in MODULES:
        raise ValueError(f"Módulo inválido: {module_key}")

    if getattr(sys, "frozen", False):
        cmd = [sys.executable, "--module", module_key]

        # ✅ CRÍTICO no onefile: force o próximo processo a extrair em outro _MEI
        env = os.environ.copy()
        env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"

        # remove variáveis herdadas do bootloader (evita reuse do _MEI do pai)
        for k in list(env.keys()):
            if k.startswith("_PYI") or k.startswith("PYI_") or k in ("_MEIPASS2",):
                env.pop(k, None)

        _popen_no_console(cmd, env=env)

        # finalize de forma limpa (evita corrida com cleanup)
        try:
            sys.exit(0)
        except SystemExit:
            os._exit(0)

    else:
        python_exec = _python_no_console()
        cmd = [python_exec, os.path.abspath(__file__), "--module", module_key]
        _popen_no_console(cmd)
        os._exit(0)

def _run_module_now(module_key: str):
    """
    Executa o script do módulo (validador/importador/exportador) DENTRO deste processo.
    Isso é chamado apenas quando o menu é iniciado com: --module <key>
    """
    script_path = MODULES.get(module_key)
    if not script_path:
        raise ValueError(f"Módulo inválido: {module_key}")

    if not os.path.exists(script_path):
        raise FileNotFoundError(
            "Arquivo não encontrado:\n"
            f"{script_path}\n\n"
            "Dica: ao gerar o EXE onefile, inclua a pasta 'pages' no build:\n"
            "--add-data \"pages;pages\""
        )

    runpy.run_path(script_path, run_name="__main__")

# ---------- app ----------
class MenuApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Escolher Módulo")
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")
        self.geometry(center_geometry(WINDOW_W, WINDOW_H, self))
        self.minsize(WINDOW_W, WINDOW_H)

        # layout base
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        container = ctk.CTkFrame(self, corner_radius=16, fg_color=("white", "#0B1220"))
        container.grid(row=0, column=0, sticky="nsew", padx=16, pady=16)
        container.grid_columnconfigure(0, weight=1)

        # header
        header = ctk.CTkFrame(container, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=16, pady=(16, 8))
        ctk.CTkLabel(
            header, text="Selecione um módulo",
            font=ctk.CTkFont(size=22, weight="bold"),
            text_color=TEXT_PRIMARY
        ).pack(anchor="w")
        ctk.CTkLabel(
            header, text="Escolha o que deseja abrir:",
            font=ctk.CTkFont(size=13),
            text_color=TEXT_HINT
        ).pack(anchor="w")

        # grid/cards
        grid = ctk.CTkFrame(container, fg_color="transparent")
        grid.grid(row=1, column=0, sticky="ew", padx=16, pady=(8, 12))
        grid.grid_columnconfigure(0, weight=1)

        self._make_card(
            parent=grid,
            title="Validador",
            subtitle="Verificar planilhas e regras do projeto",
            icon_text="📝",
            command=lambda: self._open_module("validador")
        ).grid(row=0, column=0, sticky="ew", pady=6)

        self._make_card(
            parent=grid,
            title="Importador",
            subtitle="Migrar dados validados para o sistema",
            icon_text="📥",
            command=lambda: self._open_module("importador")
        ).grid(row=1, column=0, sticky="ew", pady=6)

        self._make_card(
            parent=grid,
            title="Exportador",
            subtitle="Exportar dados do sistema",
            icon_text="📤",
            command=lambda: self._open_module("exportador")
        ).grid(row=2, column=0, sticky="ew", pady=6)

        footer = ctk.CTkFrame(container, fg_color="transparent")
        footer.grid(row=2, column=0, sticky="ew", padx=16, pady=(6, 16))
        ctk.CTkLabel(
            footer,
            text="Dicas: V=Validador • I=Importador • E=Exportador • ESC fecha",
            font=ctk.CTkFont(size=12),
            text_color=TEXT_HINT
        ).pack(anchor="w")

        self.bind("<KeyPress>", self._on_key)
        self.bind("<Escape>", lambda e: self.destroy())

    def _make_card(self, parent, title: str, subtitle: str, icon_text: str, command):
        card = ctk.CTkFrame(parent, corner_radius=14, fg_color=CARD_BG)

        def _hover_in(_e): card.configure(fg_color=CARD_HOVER)
        def _hover_out(_e): card.configure(fg_color=CARD_BG)

        card.bind("<Enter>", _hover_in)
        card.bind("<Leave>", _hover_out)
        for ev in ("<Button-1>", "<Return>"):
            card.bind(ev, lambda _e: command())

        card.grid_columnconfigure(1, weight=1)

        icon_wrap = ctk.CTkFrame(card, width=56, height=56, corner_radius=12, fg_color=ICON_BG)
        icon_wrap.grid(row=0, column=0, padx=(14, 12), pady=12)
        icon_wrap.grid_propagate(False)
        ctk.CTkLabel(icon_wrap, text=icon_text, font=ctk.CTkFont(size=28)).place(relx=0.5, rely=0.5, anchor="center")

        text_box = ctk.CTkFrame(card, fg_color="transparent")
        text_box.grid(row=0, column=1, sticky="ew", pady=12)
        ctk.CTkLabel(text_box, text=title,
                     font=ctk.CTkFont(size=18, weight="bold"),
                     text_color=TEXT_PRIMARY).pack(anchor="w")
        ctk.CTkLabel(text_box, text=subtitle,
                     font=ctk.CTkFont(size=12),
                     text_color=TEXT_HINT).pack(anchor="w")

        ctk.CTkLabel(card, text="›", font=ctk.CTkFont(size=22),
                     text_color=TEXT_HINT).grid(row=0, column=2, padx=14)

        for child in (icon_wrap, text_box):
            for ev in ("<Button-1>", "<Return>"):
                child.bind(ev, lambda _e: command())
            child.bind("<Enter>", _hover_in)
            child.bind("<Leave>", _hover_out)

        return card

    def _open_module(self, key: str):
        self.title(f"Abrindo {key}…")
        try:
            _launch_module(key)
        except Exception as e:
            self.title("Erro ao abrir módulo")
            mbox.showerror("Erro", str(e))

    def _on_key(self, e):
        k = (e.keysym or "").lower()
        if k == "v":
            self._open_module("validador")
        elif k == "i":
            self._open_module("importador")
        elif k == "e":
            self._open_module("exportador")

# ---------- util para log ----------
def _write_log(title: str, content: str) -> str:
    log_path = os.path.join(tempfile.gettempdir(), "MigracaoMenu.log")
    try:
        with open(log_path, "a", encoding="utf-8") as f:
            f.write("\n" + "=" * 90 + "\n")
            f.write(f"{datetime.now().isoformat()}  |  {title}\n")
            f.write(content + "\n")
    except Exception:
        pass
    return log_path

# ---------- run ----------
if __name__ == "__main__":
    if "--module" in sys.argv:
        try:
            idx = sys.argv.index("--module")
            key = sys.argv[idx + 1] if idx + 1 < len(sys.argv) else ""
            _run_module_now(key)
        except Exception:
            tb = traceback.format_exc()
            log = _write_log("ERRO AO ABRIR MODULO", tb)
            mbox.showerror(
                "Erro ao abrir módulo",
                f"O módulo falhou ao iniciar.\n\nLog gerado em:\n{log}\n\nDetalhes:\n{tb.splitlines()[-1]}"
            )
            sys.exit(1)
    else:
        app = MenuApp()
        app.mainloop()

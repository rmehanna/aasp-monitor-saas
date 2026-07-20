#!/usr/bin/env python3
"""
AASP Monitor — Interface Gráfica
"""

import json
import os
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import messagebox, ttk
from pathlib import Path

_home = Path.home()
if sys.platform == "win32":
    BASE_DIR = Path(os.environ.get("APPDATA", _home)) / "AASPMonitor"
    VENV_PY  = BASE_DIR / "venv" / "Scripts" / "python.exe"
else:
    BASE_DIR = _home / "Library" / "Application Support" / "AASPMonitor"
    VENV_PY  = BASE_DIR / "venv" / "bin" / "python3"
CONFIG_FILE  = BASE_DIR / "config.json"
LOG_FILE     = BASE_DIR / "aasp_monitor.log"
MAIN_SCRIPT  = BASE_DIR / "aasp_monitor.py"
OUTPUT_DIR   = _home / "Downloads"
SESSIONS_DIR = BASE_DIR / "sessions"

# ─── Serviços de IA disponíveis ───────────────────────────────────────────────
AI_SERVICES = [
    ("claude",   "Claude.ai",  "--init-claude"),
    ("chatgpt",  "ChatGPT",    "--init-chatgpt"),
    ("gemini",   "Gemini",     "--init-gemini"),
    ("deepseek", "DeepSeek",   "--init-deepseek"),
]

# ─── Cores e fontes — Paleta AASP ────────────────────────────────────────────
BG          = "#1A1A1A"
CARD        = "#2A2020"
ACCENT      = "#D9001A"
ACCENT2     = "#B5001A"
BTN         = "#D9001A"
BTN_HOVER   = "#B5001A"
DANGER      = "#FF4444"
DANGER_H    = "#CC2222"
WARNING     = "#E67E22"
WARNING_H   = "#CA6F1E"
TEXT        = "#F5F5F5"
TEXT_MUTED  = "#999999"
SUCCESS     = "#2ECC71"
FONT_MAIN   = ("SF Pro Display", 13)
FONT_BOLD   = ("SF Pro Display", 13, "bold")
FONT_TITLE  = ("SF Pro Display", 20, "bold")
FONT_SMALL  = ("SF Pro Display", 11)
FONT_MONO   = ("Menlo", 11)


def load_config():
    if CONFIG_FILE.exists():
        try:
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def save_config_fields(**fields):
    """Salva campos no config preservando os existentes."""
    cfg = load_config()
    cfg.update(fields)
    CONFIG_FILE.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")
    CONFIG_FILE.chmod(0o600)


def is_installed() -> bool:
    return VENV_PY.exists()


def is_configured() -> bool:
    cfg = load_config()
    return bool(cfg.get("chave_aasp"))


def session_exists(service: str) -> bool:
    """Verifica se a sessão do serviço já foi configurada."""
    session_path = SESSIONS_DIR / service / "Default"
    return session_path.exists()


# ─── Janela principal ──────────────────────────────────────────────────────────
class AASPApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("AASP Monitor")
        self.configure(bg=BG)
        self.resizable(False, False)
        self._running_proc = None
        self._ai_var = tk.StringVar(value=load_config().get("ai_service", "claude"))
        self._build_ui()
        self._refresh_status()
        self.update_idletasks()
        w, h = 820, 700
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

    # ── Construção da UI ──────────────────────────────────────────────────────
    def _build_ui(self):
        header = tk.Frame(self, bg=ACCENT, height=70)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(header, text="⚖  AASP Monitor",
                 font=FONT_TITLE, fg="white", bg=ACCENT).pack(side="left", padx=24, pady=14)

        self._status_dot = tk.Label(header, text="●", font=("SF Pro Display", 18),
                                    fg=SUCCESS, bg=ACCENT)
        self._status_dot.pack(side="right", padx=8)
        self._status_lbl = tk.Label(header, text="Pronto",
                                    font=FONT_MAIN, fg="white", bg=ACCENT)
        self._status_lbl.pack(side="right", padx=4)

        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TNotebook",     background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", background=CARD, foreground=TEXT_MUTED,
                        font=FONT_BOLD, padding=[18, 8])
        style.map("TNotebook.Tab",
                  background=[("selected", ACCENT)],
                  foreground=[("selected", "white")])

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True)

        self._tab_main   = self._build_tab_main(nb)
        self._tab_config = self._build_tab_config(nb)
        self._tab_prompt = self._build_tab_prompt(nb)
        self._tab_log    = self._build_tab_log(nb)

        nb.add(self._tab_main,   text="  Execução  ")
        nb.add(self._tab_config, text="  Configurações  ")
        nb.add(self._tab_prompt, text="  Prompt  ")
        nb.add(self._tab_log,    text="  Log  ")

        # Scroll global: roda do mouse rola o canvas da aba ativa
        # No macOS, e.delta pode ser pequeno (3, -3) em vez de ±120;
        # dividir por 120 arredonda para 0 → nada se move.
        self._active_canvas = None
        def _global_scroll(e):
            if self._active_canvas:
                delta = e.delta
                if abs(delta) >= 120:
                    units = -int(delta / 120)
                else:
                    units = -1 if delta > 0 else (1 if delta < 0 else 0)
                if units:
                    self._active_canvas.yview_scroll(units, "units")
        self.bind_all("<MouseWheel>", _global_scroll)

        def _on_tab_change(e):
            idx = nb.index(nb.select())
            canvases = [self._canvas_main, self._canvas_config, None]
            self._active_canvas = canvases[idx] if idx < len(canvases) else None
        nb.bind("<<NotebookTabChanged>>", _on_tab_change)
        # Define o canvas inicial (aba 0 = Execução)
        self.after(50, lambda: setattr(self, "_active_canvas", self._canvas_main))

    def _card(self, parent, title=""):
        outer = tk.Frame(parent, bg=BG)
        outer.pack(fill="x", padx=20, pady=(14, 0))
        frame = tk.Frame(outer, bg=CARD, bd=0)
        frame.pack(fill="x")
        if title:
            tk.Label(frame, text=title, font=FONT_BOLD,
                     fg=TEXT_MUTED, bg=CARD).pack(anchor="w", padx=16, pady=(12, 4))
        return frame

    # ── Aba Execução ──────────────────────────────────────────────────────────
    def _build_tab_main(self, nb):
        tab = tk.Frame(nb, bg=BG)

        canvas = tk.Canvas(tab, bg=BG, highlightthickness=0)
        self._canvas_main = canvas
        scrollbar = ttk.Scrollbar(tab, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        inner = tk.Frame(canvas, bg=BG)
        canvas_window = canvas.create_window((0, 0), window=inner, anchor="nw")

        def _on_frame_configure(e):
            canvas.configure(scrollregion=canvas.bbox("all"))
        def _on_canvas_configure(e):
            canvas.itemconfig(canvas_window, width=e.width)

        inner.bind("<Configure>", _on_frame_configure)
        canvas.bind("<Configure>", _on_canvas_configure)

        _orig_card = self._card
        def _card_inner(parent_ignored, title=""):
            return _orig_card(inner, title)

        self._alert_frame = tk.Frame(inner, bg=BG)
        self._alert_frame.pack(fill="x", padx=20, pady=(16, 0))

        # Seletor de IA
        ai_card = _card_inner(None, "SERVIÇO DE IA")
        ai_inner = tk.Frame(ai_card, bg=CARD)
        ai_inner.pack(fill="x", padx=16, pady=12)

        tk.Label(ai_inner, text="Escolha a IA para esta análise:",
                 font=FONT_SMALL, fg=TEXT_MUTED, bg=CARD).pack(anchor="w", pady=(0, 8))

        self._ai_radio_frame = tk.Frame(ai_inner, bg=CARD)
        self._ai_radio_frame.pack(anchor="w")
        self._build_ai_radios()

        # Botão de execução
        card = _card_inner(None, "EXECUÇÃO MANUAL")
        btn_frame = tk.Frame(card, bg=CARD)
        btn_frame.pack(fill="x", padx=16, pady=12)

        self._btn_run = self._big_button(
            btn_frame, "▶  Executar Análise",
            "Coleta e analisa todas as publicações do dia",
            ACCENT, lambda: self._run("morning")
        )
        self._btn_run.pack(fill="x")

        self._lbl_total = tk.Label(
            btn_frame, text="", font=FONT_SMALL,
            fg=SUCCESS, bg=CARD, anchor="e"
        )
        self._lbl_total.pack(fill="x", pady=(2, 4))

        self._btn_complement = self._big_button(
            btn_frame, "▶  Análise Complementar",
            "Envia à IA apenas as publicações não incluídas no relatório anterior",
            BTN, lambda: self._run("complement")
        )
        self._btn_complement.pack(fill="x")

        # Data da verificação
        date_row = tk.Frame(btn_frame, bg=CARD)
        date_row.pack(fill="x", pady=(10, 0))

        self._var_retro = tk.BooleanVar(value=False)
        tk.Checkbutton(
            date_row, text="Data específica:", variable=self._var_retro,
            command=self._toggle_date, font=FONT_SMALL,
            fg=TEXT, bg=CARD, activebackground=CARD, selectcolor="#1A1A1A"
        ).pack(side="left")

        self._lbl_hoje = tk.Label(
            date_row, text="Hoje", font=FONT_SMALL, fg=TEXT_MUTED, bg=CARD, padx=6
        )
        self._lbl_hoje.pack(side="left")

        self._ent_date = tk.Entry(
            date_row, font=FONT_MAIN, width=11,
            bg="#2A2A2A", fg=TEXT, insertbackground=TEXT,
            relief="flat", highlightthickness=1,
            highlightcolor=ACCENT, highlightbackground="#444",
            justify="center"
        )
        # começa escondido; _toggle_date decide o que mostrar

        # Agendamento
        sched_card = _card_inner(None, "AGENDAMENTO AUTOMÁTICO")
        sched_inner = tk.Frame(sched_card, bg=CARD)
        sched_inner.pack(fill="x", padx=16, pady=12)

        self._var_sched = tk.BooleanVar(value=False)

        row_cb = tk.Frame(sched_inner, bg=CARD)
        row_cb.pack(anchor="w", pady=3)
        tk.Checkbutton(row_cb, variable=self._var_sched,
                       font=FONT_MAIN, fg=TEXT, bg=CARD,
                       activebackground=CARD, selectcolor="#1A1A1A",
                       text="  Ativar análise automática diária"
                       ).pack(side="left")

        row_time = tk.Frame(sched_inner, bg=CARD)
        row_time.pack(anchor="w", pady=(6, 0))
        tk.Label(row_time, text="Horário:", font=FONT_MAIN, fg=TEXT, bg=CARD).pack(side="left")
        self._ent_hour = tk.Entry(row_time, font=FONT_MAIN, width=3,
                                  bg="#2A2A2A", fg=TEXT, insertbackground=TEXT,
                                  relief="flat", highlightthickness=1,
                                  highlightcolor=ACCENT, highlightbackground="#444",
                                  justify="center")
        self._ent_hour.pack(side="left", padx=(8, 2))
        tk.Label(row_time, text=":", font=FONT_BOLD, fg=TEXT, bg=CARD).pack(side="left")
        self._ent_minute = tk.Entry(row_time, font=FONT_MAIN, width=3,
                                    bg="#2A2A2A", fg=TEXT, insertbackground=TEXT,
                                    relief="flat", highlightthickness=1,
                                    highlightcolor=ACCENT, highlightbackground="#444",
                                    justify="center")
        self._ent_minute.pack(side="left", padx=(2, 8))
        tk.Label(row_time, text="(formato 24h, ex: 07 e 30)",
                 font=FONT_SMALL, fg=TEXT_MUTED, bg=CARD).pack(side="left")

        self._lbl_sched_status = tk.Label(sched_inner,
            text="", font=FONT_SMALL, fg=TEXT_MUTED, bg=CARD)
        self._lbl_sched_status.pack(anchor="w", pady=(6, 0))

        btn_sched = tk.Frame(sched_inner, bg=CARD)
        btn_sched.pack(anchor="w", pady=(10, 0))
        self._make_btn(btn_sched, "💾  Salvar Agendamento", self._save_schedule,
                       BTN, BTN_HOVER).pack(side="left")

        # Últimos relatórios
        reports_card = _card_inner(None, "ÚLTIMOS RELATÓRIOS")
        self._reports_frame = tk.Frame(reports_card, bg=CARD)
        self._reports_frame.pack(fill="x", padx=16, pady=12)
        self._refresh_reports()

        tk.Frame(inner, bg=BG, height=20).pack()
        return tab

    def _build_ai_radios(self):
        """Reconstrói os radio buttons de seleção de IA."""
        for w in self._ai_radio_frame.winfo_children():
            w.destroy()

        for key, label, _ in AI_SERVICES:
            configured = session_exists(key)
            dot_color  = SUCCESS if configured else "#555555"
            state      = "normal" if configured else "disabled"

            col = tk.Frame(self._ai_radio_frame, bg=CARD)
            col.pack(side="left", padx=(0, 20))

            tk.Label(col, text="●", font=("SF Pro Display", 10),
                     fg=dot_color, bg=CARD).pack(side="left", padx=(0, 4))

            rb = tk.Radiobutton(
                col, text=label, variable=self._ai_var, value=key,
                font=FONT_SMALL, fg=TEXT if configured else TEXT_MUTED,
                bg=CARD, activebackground=CARD,
                selectcolor=CARD, state=state,
                command=self._save_ai_choice,
            )
            rb.pack(side="left")

        # Se a IA selecionada não está mais disponível, volta para claude
        current = self._ai_var.get()
        if not session_exists(current):
            # Busca a primeira configurada
            for key, _, _ in AI_SERVICES:
                if session_exists(key):
                    self._ai_var.set(key)
                    break

    def _save_ai_choice(self):
        save_config_fields(ai_service=self._ai_var.get())

    def _big_button(self, parent, label, subtitle, color, cmd):
        frame = tk.Frame(parent, bg=color, cursor="hand2")
        frame.bind("<Button-1>", lambda e: cmd())
        tk.Label(frame, text=label, font=FONT_BOLD, fg="white",
                 bg=color).pack(anchor="w", padx=14, pady=(12, 2))
        tk.Label(frame, text=subtitle, font=FONT_SMALL, fg="white",
                 bg=color, wraplength=240, justify="left").pack(anchor="w", padx=14, pady=(0, 12))
        for w in frame.winfo_children():
            w.bind("<Button-1>", lambda e: cmd())
        return frame

    def _make_btn(self, parent, text, cmd, bg, hover):
        frame = tk.Frame(parent, bg=bg, cursor="hand2")
        lbl = tk.Label(frame, text=text, font=FONT_SMALL, fg="white",
                       bg=bg, padx=14, pady=7)
        lbl.pack()
        def on_enter(e): frame.config(bg=hover); lbl.config(bg=hover)
        def on_leave(e): frame.config(bg=bg);    lbl.config(bg=bg)
        for w in (frame, lbl):
            w.bind("<Button-1>", lambda e: cmd())
            w.bind("<Enter>", on_enter)
            w.bind("<Leave>", on_leave)
        return frame

    # ── Aba Configurações ─────────────────────────────────────────────────────
    def _build_tab_config(self, nb):
        tab = tk.Frame(nb, bg=BG)

        # Canvas com scrollbar para permitir rolagem
        canvas = tk.Canvas(tab, bg=BG, highlightthickness=0)
        self._canvas_config = canvas
        scrollbar = ttk.Scrollbar(tab, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        inner = tk.Frame(canvas, bg=BG)
        canvas_window = canvas.create_window((0, 0), window=inner, anchor="nw")

        def _on_frame_configure(e):
            canvas.configure(scrollregion=canvas.bbox("all"))
        def _on_canvas_configure(e):
            canvas.itemconfig(canvas_window, width=e.width)

        inner.bind("<Configure>", _on_frame_configure)
        canvas.bind("<Configure>", _on_canvas_configure)

        # Redireciona _card para usar inner em vez de tab
        _orig_card = self._card
        def _card_inner(parent_ignored, title=""):
            return _orig_card(inner, title)

        # Chave API AASP
        card = _card_inner(None, "ACESSO À API AASP")
        form = tk.Frame(card, bg=CARD)
        form.pack(fill="x", padx=16, pady=12)

        tk.Label(form,
                 text="Chave de acesso fornecida pela AASP ao associado.\n"
                      "Utilizada para consultar publicações via API (sem necessidade de login).",
                 font=FONT_SMALL, fg=TEXT_MUTED, bg=CARD, justify="left").pack(anchor="w", pady=(0, 10))

        row_chave = tk.Frame(form, bg=CARD)
        row_chave.pack(anchor="w")
        tk.Label(row_chave, text="Chave AASP:", font=FONT_MAIN,
                 fg=TEXT, bg=CARD).pack(side="left")
        self._ent_chave = tk.Entry(row_chave, font=FONT_MONO, width=36,
                                   bg="#3A2020", fg=TEXT, insertbackground=TEXT,
                                   relief="flat", bd=6)
        self._ent_chave.pack(side="left", padx=(12, 0))

        self._make_btn(form, "💾  Salvar Chave", self._save_chave,
                       BTN, BTN_HOVER).pack(anchor="w", pady=(12, 0))

        # Retenção de arquivos .txt
        ret_card = _card_inner(None, "ARQUIVOS DE PUBLICAÇÕES (.TXT)")
        ret_inner = tk.Frame(ret_card, bg=CARD)
        ret_inner.pack(fill="x", padx=16, pady=12)

        tk.Label(ret_inner,
                 text="A cada execução, o app salva um arquivo .txt com as publicações do dia\n"
                      "(usado para enviar à IA). Defina por quantos dias esses arquivos ficam\n"
                      "guardados antes de serem apagados automaticamente.\n"
                      "Use 0 para manter indefinidamente.",
                 font=FONT_SMALL, fg=TEXT_MUTED, bg=CARD, justify="left").pack(anchor="w", pady=(0, 10))

        ret_row = tk.Frame(ret_inner, bg=CARD)
        ret_row.pack(anchor="w")

        tk.Label(ret_row, text="Manter por", font=FONT_MAIN, fg=TEXT, bg=CARD).pack(side="left")
        self._ent_retention = tk.Entry(ret_row, font=FONT_MAIN, width=5,
                                       bg="#2A2A2A", fg=TEXT, insertbackground=TEXT,
                                       relief="flat", highlightthickness=1,
                                       highlightcolor=ACCENT, highlightbackground="#444")
        self._ent_retention.pack(side="left", padx=8)
        tk.Label(ret_row, text="dias  (0 = nunca apagar)", font=FONT_MAIN,
                 fg=TEXT_MUTED, bg=CARD).pack(side="left")

        self._make_btn(ret_inner, "💾  Salvar", self._save_retention,
                       BTN, BTN_HOVER).pack(anchor="w", pady=(10, 0))

        # Serviços de IA
        ai_card = _card_inner(None, "SERVIÇOS DE IA — CONFIGURAÇÃO DE SESSÕES")
        ai_inner = tk.Frame(ai_card, bg=CARD)
        ai_inner.pack(fill="x", padx=16, pady=12)

        tk.Label(ai_inner,
                 text="Configure cada IA que deseja usar. Após configurar, ela ficará disponível\n"
                      "para seleção na aba Execução.  ● verde = pronto  ● cinza = não configurado",
                 font=FONT_SMALL, fg=TEXT_MUTED, bg=CARD, justify="left").pack(anchor="w", pady=(0, 10))

        self._ai_status_frame = tk.Frame(ai_inner, bg=CARD)
        self._ai_status_frame.pack(fill="x")
        self._build_ai_config_rows()

        # Instalação
        inst_card = _card_inner(None, "INSTALAÇÃO DE DEPENDÊNCIAS")
        inst_inner = tk.Frame(inst_card, bg=CARD)
        inst_inner.pack(fill="x", padx=16, pady=12)

        self._lbl_install = tk.Label(inst_inner,
            text="", font=FONT_SMALL, fg=TEXT_MUTED, bg=CARD)
        self._lbl_install.pack(anchor="w")

        self._make_btn(inst_inner, "⚙  Instalar / Reinstalar Dependências",
                       self._run_install, WARNING, WARNING_H).pack(anchor="w", pady=(10, 0))

        cfg = load_config()
        if cfg.get("chave_aasp"):
            self._ent_chave.insert(0, cfg["chave_aasp"])
        self._ent_retention.insert(0, str(cfg.get("txt_retention_days", 30)))

        tk.Frame(inner, bg=BG, height=20).pack()

        return tab

    def _build_ai_config_rows(self):
        for w in self._ai_status_frame.winfo_children():
            w.destroy()

        for key, label, init_flag in AI_SERVICES:
            configured = session_exists(key)
            dot_color  = SUCCESS if configured else "#555555"
            status_txt = "Configurado" if configured else "Não configurado"

            row = tk.Frame(self._ai_status_frame, bg=CARD)
            row.pack(fill="x", pady=4)

            tk.Label(row, text="●", font=("SF Pro Display", 12),
                     fg=dot_color, bg=CARD).pack(side="left", padx=(0, 6))
            tk.Label(row, text=f"{label}  —  {status_txt}",
                     font=FONT_SMALL, fg=TEXT if configured else TEXT_MUTED,
                     bg=CARD, width=30, anchor="w").pack(side="left")

            btn_txt = "✅  OK" if configured else f"🔑  Configurar {label}"
            btn_bg  = "#2A5C2A" if configured else BTN
            btn_hov = "#1E4A1E" if configured else BTN_HOVER

            self._make_btn(row, btn_txt,
                           lambda f=init_flag, l=label: self._init_session(f, l),
                           btn_bg, btn_hov).pack(side="right")

    # ── Aba Log ───────────────────────────────────────────────────────────────
    def _build_tab_prompt(self, nb):
        tab = tk.Frame(nb, bg=BG)

        header = tk.Frame(tab, bg=BG)
        header.pack(fill="x", padx=20, pady=(14, 6))
        tk.Label(header, text="Configuração do Prompt",
                 font=FONT_BOLD, fg=TEXT_MUTED, bg=BG).pack(side="left")
        self._make_btn(header, "💾  Salvar Prompt", self._save_prompt,
                       BTN, BTN_HOVER).pack(side="right")

        body = tk.Frame(tab, bg=BG)
        body.pack(fill="both", expand=True, padx=20, pady=(0, 16))

        # ── Clientes ──────────────────────────────────────────────────────────
        tk.Label(body, text="Clientes de Rogério",
                 font=FONT_BOLD, fg=TEXT, bg=BG).pack(anchor="w", pady=(0, 4))
        tk.Label(body,
                 text="Liste um cliente por linha. O app injeta esta lista no prompt automaticamente.",
                 font=FONT_SMALL, fg=TEXT_MUTED, bg=BG).pack(anchor="w", pady=(0, 6))

        clients_frame = tk.Frame(body, bg=CARD, bd=0)
        clients_frame.pack(fill="x", pady=(0, 14))
        self._txt_clients = tk.Text(clients_frame, font=FONT_MAIN, bg="#3A2020",
                                    fg=TEXT, insertbackground=TEXT,
                                    relief="flat", bd=8, height=6, wrap="word")
        sb_c = ttk.Scrollbar(clients_frame, command=self._txt_clients.yview)
        self._txt_clients.configure(yscrollcommand=sb_c.set)
        sb_c.pack(side="right", fill="y")
        self._txt_clients.pack(fill="x")

        # ── Separador ─────────────────────────────────────────────────────────
        tk.Frame(body, bg=ACCENT, height=1).pack(fill="x", pady=(0, 14))

        # ── Prompt principal ──────────────────────────────────────────────────
        row_prompt_hdr = tk.Frame(body, bg=BG)
        row_prompt_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(row_prompt_hdr, text="Prompt de Análise",
                 font=FONT_BOLD, fg=TEXT, bg=BG).pack(side="left")
        self._make_btn(row_prompt_hdr, "↺  Restaurar padrão", self._restore_prompt,
                       "#444444", "#555555").pack(side="right")

        tk.Label(body,
                 text="Instruções enviadas à IA. Edite com cuidado — "
                      "o bloco de clientes acima é injetado automaticamente ao final.",
                 font=FONT_SMALL, fg=TEXT_MUTED, bg=BG, wraplength=520,
                 justify="left").pack(anchor="w", pady=(0, 6))

        prompt_frame = tk.Frame(body, bg=CARD, bd=0)
        prompt_frame.pack(fill="both", expand=True)
        self._txt_prompt = tk.Text(prompt_frame, font=FONT_MONO, bg="#0D0D0D",
                                   fg="#E8E8E8", insertbackground=TEXT,
                                   relief="flat", bd=8, wrap="word")
        sb_p = ttk.Scrollbar(prompt_frame, command=self._txt_prompt.yview)
        self._txt_prompt.configure(yscrollcommand=sb_p.set)
        sb_p.pack(side="right", fill="y")
        self._txt_prompt.pack(fill="both", expand=True)

        self._prompt_canvas = None  # não usa canvas/scroll global nesta aba
        self._load_prompt_fields()
        return tab

    def _load_prompt_fields(self):
        """Preenche os campos com valores do config (ou padrão do código)."""
        cfg = load_config()

        # Clientes
        self._txt_clients.delete("1.0", "end")
        clients = cfg.get("prompt_clientes", "")
        if not clients:
            clients = (
                "INSTITUTO DE PREVIDÊNCIA DOS SERVIDORES MUNICIPAIS DE SÃO VICENTE\n"
                "SUPERINTENDENTE DO INSTITUTO DE PREVIDÊNCIA DOS SERVIDORES MUNICIPAIS DE SÃO VICENTE\n"
                "ANDRÉ NOGUEIRA GOMES\n"
                "RICARDO MEHANNA KHAMIS"
            )
        self._txt_clients.insert("1.0", clients)

        # Prompt (usa o campo claude como base visível)
        self._txt_prompt.delete("1.0", "end")
        prompt = cfg.get("prompt_claude", "")
        if not prompt:
            prompt = (
                "Estou anexando um arquivo .txt com as publicações expedidas em nome de Rogério, "
                "obtidas no site da AASP. Monte um arquivo em word (arquivo .docx) no qual constem "
                "todas as publicações. Não gere documentos em outros formatos (.html, .txt etc.). "
                "\n\nLAYOUT OBRIGATÓRIO DO ARQUIVO:\n"
                "• Fonte: Tahoma, tamanho 11pt, espaçamento entre linhas 1,5.\n"
                "• Margens: 2,54 cm em todos os lados.\n"
                "• Cabeçalho do documento: texto 'PUBLICAÇÕES AASP' em Tahoma Bold 14pt, cor azul (#2E74B5).\n"
                "• Linha de data logo abaixo do cabeçalho: Tahoma 9pt, cor cinza (#595959), "
                "com a data de disponibilização e data de publicação.\n"
                "• Cada publicação começa com 'PUBLICAÇÃO N' (onde N é o número) em 13pt, cor preta.\n"
                "• Dentro de cada publicação, use EXATAMENTE estes quatro cabeçalhos de seção "
                "em Tahoma 11pt, cor azul (#2E74B5):\n"
                "  – Dados do Processo\n"
                "  – Resumo da Decisão\n"
                "  – Cliente de Rogério\n"
                "  – Providências e Prazos\n"
                "• Texto das seções: Tahoma 11pt, cor preta.\n"
                "• Rodapé do documento: 'Documento gerado automaticamente...' em Tahoma 8pt, cor cinza claro (#A0A0A0).\n"
                "• NÃO use destaque em amarelo em nenhum trecho.\n"
                "• NÃO use negrito em excesso — apenas nos cabeçalhos de seção.\n\n"
                "Analise o conteúdo de cada publicação e indique se há alguma providência a ser tomada. "
                "Indique os prazos (em dias úteis), o prazo administrativo (2 dias úteis antes do fatal) "
                "e o prazo fatal. Se não houver providências, informe. "
                "Caso não saiba alguma informação, não invente."
            )
        self._txt_prompt.insert("1.0", prompt)

    def _save_prompt(self):
        clients = self._txt_clients.get("1.0", "end").strip()
        prompt  = self._txt_prompt.get("1.0", "end").strip()
        save_config_fields(prompt_clientes=clients, prompt_claude=prompt)
        messagebox.showinfo("Salvo", "Prompt e lista de clientes salvos com sucesso.")

    def _restore_prompt(self):
        if not messagebox.askyesno("Restaurar padrão",
                                   "Isso apagará o prompt customizado e voltará ao texto original do código.\n\nContinuar?"):
            return
        save_config_fields(prompt_clientes="", prompt_claude="")
        self._load_prompt_fields()
        messagebox.showinfo("Restaurado", "Prompt restaurado para o padrão.")

    def _build_tab_log(self, nb):
        tab = tk.Frame(nb, bg=BG)

        header = tk.Frame(tab, bg=BG)
        header.pack(fill="x", padx=20, pady=(14, 6))
        tk.Label(header, text="Log de execução em tempo real",
                 font=FONT_BOLD, fg=TEXT_MUTED, bg=BG).pack(side="left")
        self._make_btn(header, "Limpar", self._clear_log,
                       DANGER, DANGER_H).pack(side="right")

        frame = tk.Frame(tab, bg=CARD)
        frame.pack(fill="both", expand=True, padx=20, pady=(0, 20))

        self._log_text = tk.Text(frame, font=FONT_MONO, bg="#0D0D0D", fg="#00FF99",
                                  insertbackground=TEXT, relief="flat", bd=0,
                                  wrap="word", state="disabled")
        scrollbar = ttk.Scrollbar(frame, command=self._log_text.yview)
        self._log_text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self._log_text.pack(fill="both", expand=True, padx=2, pady=2)

        return tab

    # ── Lógica ────────────────────────────────────────────────────────────────
    def _refresh_status(self):
        installed  = is_installed()
        configured = is_configured()

        for w in self._alert_frame.winfo_children():
            w.destroy()

        if not installed:
            self._alert(self._alert_frame, "⚠  Dependências não instaladas.",
                        "Vá em Configurações → Instalar Dependências.", WARNING)
        if not configured:
            self._alert(self._alert_frame, "⚠  Credenciais não configuradas.",
                        "Vá em Configurações e preencha CPF e senha.", DANGER)

        if hasattr(self, "_lbl_install"):
            self._lbl_install.config(
                text="✅  Dependências instaladas." if installed
                     else "❌  Dependências não instaladas. Clique abaixo para instalar.",
                fg=SUCCESS if installed else DANGER
            )

        # Atualiza indicadores de IA
        if hasattr(self, "_ai_radio_frame"):
            self._build_ai_radios()
        if hasattr(self, "_ai_status_frame"):
            self._build_ai_config_rows()

        self._check_schedule()
        self._refresh_reports()

    def _alert(self, parent, title, msg, color):
        f = tk.Frame(parent, bg=color)
        f.pack(fill="x", pady=(0, 6))
        tk.Label(f, text=title, font=FONT_BOLD, fg="white", bg=color).pack(
            anchor="w", padx=14, pady=(8, 2))
        tk.Label(f, text=msg, font=FONT_SMALL, fg="white", bg=color).pack(
            anchor="w", padx=14, pady=(0, 8))

    def _check_schedule(self):
        agents = Path.home() / "Library" / "LaunchAgents"
        sched_on = (agents / "com.aasp.monitor.daily.plist").exists()
        # Compatibilidade com plist antigo (morning)
        if not sched_on:
            sched_on = (agents / "com.aasp.monitor.morning.plist").exists()

        if hasattr(self, "_var_sched"):
            self._var_sched.set(sched_on)

        if sched_on:
            # Ler o horário do plist para mostrar no status
            plist = agents / "com.aasp.monitor.daily.plist"
            if not plist.exists():
                plist = agents / "com.aasp.monitor.morning.plist"
            hour, minute = 7, 30
            try:
                import plistlib
                data = plistlib.loads(plist.read_bytes())
                cal = data.get("StartCalendarInterval", {})
                hour   = cal.get("Hour", 7)
                minute = cal.get("Minute", 30)
            except Exception:
                pass
            txt, color = f"✅  Análise automática ativa às {hour:02d}:{minute:02d}.", SUCCESS
            if hasattr(self, "_ent_hour"):
                self._ent_hour.delete(0, "end")
                self._ent_hour.insert(0, f"{hour:02d}")
                self._ent_minute.delete(0, "end")
                self._ent_minute.insert(0, f"{minute:02d}")
        else:
            txt, color = "❌  Agendamento inativo.", DANGER
            if hasattr(self, "_ent_hour") and not self._ent_hour.get():
                self._ent_hour.insert(0, "07")
                self._ent_minute.insert(0, "30")

        self._lbl_sched_status.config(text=txt, fg=color)

    def _refresh_reports(self):
        if not hasattr(self, "_reports_frame"):
            return
        for w in self._reports_frame.winfo_children():
            w.destroy()

        reports = sorted(OUTPUT_DIR.glob("AASP_*.docx"), reverse=True)[:5]
        if not reports:
            tk.Label(self._reports_frame, text="Nenhum relatório gerado ainda.",
                     font=FONT_SMALL, fg=TEXT_MUTED, bg=CARD).pack(anchor="w")
            return

        for r in reports:
            f = tk.Frame(self._reports_frame, bg=CARD)
            f.pack(fill="x", pady=2)
            tk.Label(f, text=f"📄  {r.name}", font=FONT_SMALL,
                     fg=TEXT, bg=CARD).pack(side="left")
            self._make_btn(f, "Abrir",
                           lambda p=r: subprocess.run(["open", str(p)]),
                           BTN, BTN_HOVER).pack(side="right")

    def _toggle_date(self):
        if self._var_retro.get():
            self._lbl_hoje.pack_forget()
            self._ent_date.pack(side="left", padx=(4, 0))
            self._ent_date.delete(0, "end")
            from datetime import date as _date
            self._ent_date.insert(0, _date.today().strftime("%d/%m/%Y"))
        else:
            self._ent_date.pack_forget()
            self._lbl_hoje.pack(side="left")

    def _get_date_arg(self):
        """Retorna ['--date', 'YYYY-MM-DD'] se data específica estiver ativa, senão []."""
        if not self._var_retro.get():
            return []
        raw = self._ent_date.get().strip()
        try:
            from datetime import datetime as _dt
            d = _dt.strptime(raw, "%d/%m/%Y").date()
            return ["--date", d.isoformat()]
        except ValueError:
            messagebox.showerror("Data inválida",
                                 f"'{raw}' não é uma data válida.\nUse o formato DD/MM/AAAA.")
            return None  # sinaliza erro

    def _run(self, mode: str):
        if self._running_proc:
            messagebox.showwarning("Em execução", "O monitor já está rodando.")
            return
        if not is_installed():
            messagebox.showerror("Não instalado", "Instale as dependências primeiro.")
            return
        if not is_configured():
            messagebox.showerror("Não configurado", "Configure a chave AASP primeiro.")
            return

        date_arg = self._get_date_arg()
        if date_arg is None:  # data inválida — erro já exibido
            return

        service = self._ai_var.get()
        if not session_exists(service):
            # Tenta encontrar alguma IA configurada
            fallback = next((k for k, _, _ in AI_SERVICES if session_exists(k)), None)
            if not fallback:
                messagebox.showerror(
                    "IA não configurada",
                    "Nenhuma IA está configurada.\n"
                    "Vá em Configurações → Serviços de IA e configure ao menos uma."
                )
                return
            service = fallback
            self._ai_var.set(fallback)

        ai_label = next((l for k, l, _ in AI_SERVICES if k == service), service)
        mode_label = "Análise Complementar" if mode == "complement" else "Análise"
        self._set_status(f"Rodando — {ai_label}...", WARNING, "●")
        self._log(f"\n▶  Iniciando {mode_label} via {ai_label}\n{'─'*50}\n")

        def worker():
            try:
                proc = subprocess.Popen(
                    [str(VENV_PY), str(MAIN_SCRIPT), mode, "--ai", service] + date_arg,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True, encoding="utf-8",
                )
                self._running_proc = proc
                for line in proc.stdout:
                    if line.startswith("PUBS_TOTAL:"):
                        try:
                            n = int(line.strip().split(":", 1)[1])
                            label = f"{n} pub." if n != 1 else "1 pub."
                            self.after(0, lambda t=label: self._lbl_total.config(text=t))
                        except ValueError:
                            pass
                    else:
                        self._log(line)
                proc.wait()
                ok = proc.returncode == 0
                self.after(0, lambda: self._run_done(ok))
            except Exception as e:
                self._log(f"\n❌ Erro: {e}\n")
                self.after(0, lambda: self._run_done(False))

        threading.Thread(target=worker, daemon=True).start()

    def _run_done(self, ok: bool):
        self._running_proc = None
        if ok:
            self._set_status("Concluído ✅", SUCCESS, "●")
            self._log("\n✅  Execução concluída.\n")
            if sys.platform != "win32":
                subprocess.run(["osascript", "-e",
                    'display notification "Relatório gerado em ~/Downloads" '
                    'with title "AASP Monitor" sound name "default"'],
                    capture_output=True)
        else:
            self._set_status("Erro ❌", DANGER, "●")
            self._log("\n❌  A execução terminou com erro. Verifique o log.\n")
        self._refresh_reports()
        self.after(4000, lambda: self._set_status("Pronto", SUCCESS, "●"))

    def _set_status(self, text, color, dot):
        self._status_lbl.config(text=text)
        self._status_dot.config(fg=color)

    def _log(self, text: str):
        def _do():
            self._log_text.config(state="normal")
            self._log_text.insert("end", text)
            self._log_text.see("end")
            self._log_text.config(state="disabled")
        self.after(0, _do)

    def _clear_log(self):
        self._log_text.config(state="normal")
        self._log_text.delete("1.0", "end")
        self._log_text.config(state="disabled")

    def _save_chave(self):
        chave = self._ent_chave.get().strip()
        if not chave:
            messagebox.showerror("Erro", "Preencha a chave de acesso AASP.")
            return
        save_config_fields(chave_aasp=chave)
        messagebox.showinfo("Salvo", "Chave AASP salva com sucesso.")
        self._refresh_status()

    def _init_session(self, flag: str, label: str):
        if not is_installed():
            messagebox.showerror("Não instalado", "Instale as dependências primeiro.")
            return
        if not is_configured():
            messagebox.showerror("Não configurado", "Salve a chave AASP primeiro.")
            return
        if not messagebox.askyesno("Configurar sessão",
                f"Será aberto um browser para configurar a sessão do {label}.\n\n"
                f"1. Faça o login completo (e-mail + senha) no browser.\n"
                f"2. Aguarde carregar a tela principal do {label}.\n"
                f"3. FECHE A JANELA DO BROWSER — a sessão será salva automaticamente.\n\n"
                "Continuar?"):
            return
        self._log(f"\n▶  Configurando sessão: {label}\n")
        threading.Thread(
            target=lambda: self._run_cmd(
                [str(VENV_PY), str(MAIN_SCRIPT), flag],
                done_msg=f"Sessão {label} configurada."
            ),
            daemon=True
        ).start()

    def _run_install(self):
        if not messagebox.askyesno("Instalar dependências",
                "Isso instalará Python, Playwright e Chromium.\n"
                "Pode levar alguns minutos. Continuar?"):
            return
        self._log("\n▶  Instalando dependências...\n")
        self._set_status("Instalando...", WARNING, "●")
        if sys.platform == "win32":
            install_cmd = ["cmd", "/c", str(BASE_DIR / "install.bat")]
        else:
            install_cmd = ["bash", str(BASE_DIR / "install.sh")]
        threading.Thread(
            target=lambda: self._run_cmd(install_cmd, done_msg="Instalação concluída."),
            daemon=True
        ).start()

    def _run_cmd(self, cmd, done_msg="Concluído."):
        try:
            kwargs = dict(stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                          text=True, encoding="utf-8", errors="replace")
            if sys.platform == "win32":
                kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
            proc = subprocess.Popen(cmd, **kwargs)
            for line in proc.stdout:
                self._log(line)
            proc.wait()
            self._log(f"\n✅  {done_msg}\n")
        except Exception as e:
            self._log(f"\n❌ Erro: {e}\n")
        self.after(0, self._refresh_status)
        self.after(0, lambda: self._set_status("Pronto", SUCCESS, "●"))

    def _make_plist(self, hour: int, minute: int) -> str:
        """Gera conteúdo do plist para o LaunchAgent diário."""
        py  = str(VENV_PY)
        scr = str(MAIN_SCRIPT)
        return f"""<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
  "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>Label</key>          <string>com.aasp.monitor.daily</string>
    <key>ProgramArguments</key>
    <array>
        <string>{py}</string>
        <string>{scr}</string>
        <string>morning</string>
    </array>
    <key>StartCalendarInterval</key>
    <dict>
        <key>Hour</key>   <integer>{hour}</integer>
        <key>Minute</key> <integer>{minute}</integer>
    </dict>
    <key>StandardOutPath</key>   <string>{BASE_DIR}/daily.log</string>
    <key>StandardErrorPath</key> <string>{BASE_DIR}/daily_err.log</string>
    <key>RunAtLoad</key> <false/>
</dict>
</plist>"""

    def _make_catchup_plist(self) -> str:
        """Gera plist de catch-up que roda ao fazer login no Mac."""
        py  = str(VENV_PY)
        scr = str(MAIN_SCRIPT)
        return f"""<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
  "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>Label</key>          <string>com.aasp.monitor.catchup</string>
    <key>ProgramArguments</key>
    <array>
        <string>{py}</string>
        <string>{scr}</string>
        <string>--catchup</string>
    </array>
    <key>RunAtLoad</key> <true/>
    <key>StandardOutPath</key>   <string>{BASE_DIR}/catchup.log</string>
    <key>StandardErrorPath</key> <string>{BASE_DIR}/catchup_err.log</string>
</dict>
</plist>"""

    def _save_retention(self):
        val = self._ent_retention.get().strip()
        try:
            days = int(val)
            if days < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Valor inválido", "Digite um número inteiro maior ou igual a 0.")
            return
        save_config_fields(txt_retention_days=days)
        if days == 0:
            messagebox.showinfo("Retenção salva", "Os arquivos .txt serão mantidos indefinidamente.")
        else:
            messagebox.showinfo("Retenção salva", f"Arquivos .txt com mais de {days} dias serão apagados automaticamente na próxima execução.")

    def _save_schedule(self):
        agents = Path.home() / "Library" / "LaunchAgents"
        agents.mkdir(parents=True, exist_ok=True)
        want = self._var_sched.get()

        # Validar horário
        try:
            hour   = int(self._ent_hour.get().strip())
            minute = int(self._ent_minute.get().strip())
            if not (0 <= hour <= 23 and 0 <= minute <= 59):
                raise ValueError
        except ValueError:
            messagebox.showerror("Horário inválido",
                "Digite hora (0–23) e minuto (0–59) válidos.")
            return

        daily_path = agents / "com.aasp.monitor.daily.plist"
        # Remove plists antigos (morning/afternoon) se existirem
        for old in ["morning", "afternoon"]:
            p = agents / f"com.aasp.monitor.{old}.plist"
            if p.exists():
                subprocess.run(["launchctl", "unload", str(p)], capture_output=True)
                p.unlink()

        if want:
            daily_path.write_text(self._make_plist(hour, minute))
            subprocess.run(["launchctl", "unload", str(daily_path)], capture_output=True)
            subprocess.run(["launchctl", "load",   str(daily_path)], capture_output=True)
        else:
            if daily_path.exists():
                subprocess.run(["launchctl", "unload", str(daily_path)], capture_output=True)
                daily_path.unlink()

        # Catch-up
        catchup_path = agents / "com.aasp.monitor.catchup.plist"
        if want:
            catchup_path.write_text(self._make_catchup_plist())
            subprocess.run(["launchctl", "unload", str(catchup_path)], capture_output=True)
            subprocess.run(["launchctl", "load",   str(catchup_path)], capture_output=True)
        else:
            if catchup_path.exists():
                subprocess.run(["launchctl", "unload", str(catchup_path)], capture_output=True)
                catchup_path.unlink()

        self._check_schedule()

        if want:
            msg = (f"Análise automática ativa às {hour:02d}:{minute:02d}.\n"
                   "✅ Catch-up ativo: se o Mac estiver desligado no horário, "
                   "a análise rodará ao ligar.")
        else:
            msg = "Agendamento automático desativado."
        messagebox.showinfo("Agendamento salvo", msg)


if __name__ == "__main__":
    app = AASPApp()
    app.mainloop()

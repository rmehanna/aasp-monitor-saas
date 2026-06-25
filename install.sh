#!/bin/bash
# AASP Monitor — Instalação completa
set -euo pipefail

SCRIPT_DIR="$HOME/.aasp_monitor"
VENV="$SCRIPT_DIR/venv"
PY="$VENV/bin/python3"
AGENTS="$HOME/Library/LaunchAgents"
DESKTOP="$HOME/Desktop"

echo ""
echo "╔══════════════════════════════════════╗"
echo "║      AASP Monitor — Instalação       ║"
echo "╚══════════════════════════════════════╝"
echo ""

# ── Ambiente virtual ──────────────────────────────────────────────────────────
echo "→ Criando ambiente virtual Python..."
python3 -m venv "$VENV"

# ── Dependências Python ───────────────────────────────────────────────────────
echo "→ Instalando dependências Python..."
"$VENV/bin/pip" install --quiet --upgrade pip
"$VENV/bin/pip" install --quiet playwright "python-docx>=1.1" holidays

# ── Chromium ──────────────────────────────────────────────────────────────────
echo "→ Instalando Chromium (pode levar alguns minutos)..."
"$VENV/bin/playwright" install chromium

# ── LaunchAgents (agendamento) ────────────────────────────────────────────────
echo "→ Criando agendamentos automáticos..."
mkdir -p "$AGENTS"

cat > "$AGENTS/com.aasp.monitor.morning.plist" << PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
  "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>Label</key>          <string>com.aasp.monitor.morning</string>
    <key>ProgramArguments</key>
    <array>
        <string>$PY</string>
        <string>$SCRIPT_DIR/aasp_monitor.py</string>
        <string>morning</string>
    </array>
    <key>StartCalendarInterval</key>
    <dict>
        <key>Hour</key>   <integer>7</integer>
        <key>Minute</key> <integer>30</integer>
    </dict>
    <key>StandardOutPath</key>   <string>$SCRIPT_DIR/morning.log</string>
    <key>StandardErrorPath</key> <string>$SCRIPT_DIR/morning_err.log</string>
    <key>RunAtLoad</key> <false/>
</dict>
</plist>
PLIST

cat > "$AGENTS/com.aasp.monitor.afternoon.plist" << PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
  "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>Label</key>          <string>com.aasp.monitor.afternoon</string>
    <key>ProgramArguments</key>
    <array>
        <string>$PY</string>
        <string>$SCRIPT_DIR/aasp_monitor.py</string>
        <string>afternoon</string>
    </array>
    <key>StartCalendarInterval</key>
    <dict>
        <key>Hour</key>   <integer>16</integer>
        <key>Minute</key> <integer>0</integer>
    </dict>
    <key>StandardOutPath</key>   <string>$SCRIPT_DIR/afternoon.log</string>
    <key>StandardErrorPath</key> <string>$SCRIPT_DIR/afternoon_err.log</string>
    <key>RunAtLoad</key> <false/>
</dict>
</plist>
PLIST

# Ativa os agendamentos
launchctl load "$AGENTS/com.aasp.monitor.morning.plist"   2>/dev/null || true
launchctl load "$AGENTS/com.aasp.monitor.afternoon.plist" 2>/dev/null || true

# ── Atalho no Desktop ─────────────────────────────────────────────────────────
echo "→ Criando atalho no Desktop..."

LAUNCHER="$DESKTOP/AASP Monitor.command"
cat > "$LAUNCHER" << 'LAUNCHER'
#!/bin/bash
"$HOME/.aasp_monitor/venv/bin/python3" "$HOME/.aasp_monitor/gui.py"
LAUNCHER
chmod +x "$LAUNCHER"

# Ícone via AppleScript (opcional, não quebra se falhar)
osascript << 'APPLESCRIPT' 2>/dev/null || true
tell application "Finder"
    set f to POSIX file (POSIX path of (path to desktop)) & "AASP Monitor.command" as alias
end tell
APPLESCRIPT

echo ""
echo "╔══════════════════════════════════════╗"
echo "║        ✅  Instalação concluída!     ║"
echo "╚══════════════════════════════════════╝"
echo ""
echo "  Agendamentos ativos:"
echo "    🕣  07:30 — análise matutina"
echo "    🕓  16:00 — análise vespertina"
echo ""
echo "  Relatórios salvos em: ~/Downloads/AASP_*.docx"
echo ""
echo "  PRÓXIMOS PASSOS:"
echo "  1. Abra o app: clique duas vezes em 'AASP Monitor' no Desktop"
echo "  2. Vá em Configurações → salve CPF e senha"
echo "  3. Clique 'Configurar AASP' → faça login na janela que abrir"
echo "  4. Clique 'Configurar Claude.ai' → faça login na janela que abrir"
echo "  5. Volte à aba Execução e teste clicando em 'Rodar Agora — Manhã'"
echo ""

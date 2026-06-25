#!/usr/bin/env python3
"""Configuração inicial: salva CPF e senha do portal AASP."""
import json
import getpass
from pathlib import Path

BASE_DIR    = Path.home() / "Library" / "Application Support" / "AASPMonitor"
CONFIG_FILE = BASE_DIR / "config.json"

BASE_DIR.mkdir(exist_ok=True)
(BASE_DIR / "processed").mkdir(exist_ok=True)
(BASE_DIR / "sessions").mkdir(exist_ok=True)

print("\n=== AASP Monitor — Configuração Inicial ===\n")
print("Dados salvos APENAS no seu Mac (~/.aasp_monitor/config.json).")
print("Acesso restrito ao seu usuário (chmod 600). Nunca transmitidos externamente.\n")

cpf   = input("CPF do portal AASP (com ou sem pontuação): ").strip()
senha = getpass.getpass("Senha do portal AASP: ")

CONFIG_FILE.write_text(
    json.dumps({"cpf": cpf, "senha": senha}, indent=2, ensure_ascii=False),
    encoding="utf-8",
)
CONFIG_FILE.chmod(0o600)

print(f"\n✅ Credenciais salvas em: {CONFIG_FILE}")
print("\nPróximos passos:")
print("  1. bash ~/.aasp_monitor/install.sh")
print("  2. python3 ~/.aasp_monitor/aasp_monitor.py --init-aasp")
print("  3. python3 ~/.aasp_monitor/aasp_monitor.py --init-claude")
print("  4. python3 ~/.aasp_monitor/aasp_monitor.py morning  (teste manual)\n")

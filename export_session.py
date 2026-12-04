#!/usr/bin/env python3
"""
Exporta a sessão de uma IA para uso no GitHub Actions.

Uso:
    python3 export_session.py claude
    python3 export_session.py chatgpt
    python3 export_session.py deepseek
    python3 export_session.py gemini

O script abre o browser, você faz login normalmente e fecha a janela.
A sessão é exportada para session_<service>.b64 — cole o conteúdo
desse arquivo como secret CLAUDE_SESSION / CHATGPT_SESSION / etc. no GitHub.
"""

import sys
import json
import base64
import asyncio
from pathlib import Path

from playwright.async_api import async_playwright

AI_URLS = {
    "claude":   "https://claude.ai",
    "chatgpt":  "https://chatgpt.com",
    "deepseek": "https://chat.deepseek.com",
    "gemini":   "https://gemini.google.com",
}

HOME = Path.home()
if sys.platform == "win32":
    import os
    BASE_DIR = Path(os.environ.get("APPDATA", HOME)) / "AASPMonitor"
else:
    BASE_DIR = HOME / "Library" / "Application Support" / "AASPMonitor"

SESSIONS_DIR = BASE_DIR / "sessions"


async def export_session(service: str):
    if service not in AI_URLS:
        print(f"Serviço inválido: {service}. Use: {list(AI_URLS.keys())}")
        sys.exit(1)

    url = AI_URLS[service]
    session_dir = SESSIONS_DIR / service

    print(f"\n=== Exportando sessão: {service} ===")
    print(f"Abrindo {url}...")
    print("Faça login normalmente e FECHE A JANELA quando terminar.\n")

    async with async_playwright() as pw:
        ctx = await pw.chromium.launch_persistent_context(
            str(session_dir),
            headless=False,
            viewport={"width": 1280, "height": 900},
            args=["--no-sandbox", "--disable-blink-features=AutomationControlled"],
        )
        page = await ctx.new_page()
        await page.goto(url, wait_until="domcontentloaded", timeout=30_000)

        print("Aguardando você fechar o browser (máx. 10 minutos)...")
        # Captura cookies periodicamente enquanto aguarda o browser fechar
        last_cookies = []
        async def _track_cookies():
            nonlocal last_cookies
            while True:
                try:
                    c = await ctx.cookies()
                    if len(c) > len(last_cookies):
                        last_cookies = c
                        print(f"  → {len(c)} cookies capturados...")
                    await asyncio.sleep(3)
                except Exception:
                    break

        track_task = asyncio.create_task(_track_cookies())
        try:
            await page.wait_for_event("close", timeout=600_000)
        except Exception:
            pass
        # Aguarda mais 2s após fechar para capturar cookies finais
        await asyncio.sleep(2)
        track_task.cancel()

        cookies = last_cookies or await ctx.cookies()
        storage = {}
        await ctx.close()

    session_data = {
        "cookies": cookies,
        "localStorage": storage if isinstance(storage, dict) else {},
    }

    encoded = base64.b64encode(json.dumps(session_data).encode()).decode()
    out_file = Path(f"session_{service}.b64")
    out_file.write_text(encoded)

    print(f"\n✅ Sessão exportada para: {out_file}")
    print(f"\nAgora vá em github.com/rmehanna/aasp-monitor-saas →")
    print(f"Settings → Secrets and variables → Actions → New repository secret")
    print(f"Name:  {service.upper()}_SESSION")
    print(f"Value: (cole o conteúdo do arquivo {out_file})\n")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(0)
    asyncio.run(export_session(sys.argv[1]))

#!/usr/bin/env python3
"""
AASP Monitor — Coleta automática de intimações e análise via IA
Rogério Braz Mehanna Khamis

Uso:
    python3 aasp_monitor.py morning [--ai claude|chatgpt|gemini|deepseek]
    python3 aasp_monitor.py morning [--ai ...] [--ci]   # modo GitHub Actions
    python3 aasp_monitor.py --init-claude
    python3 aasp_monitor.py --init-chatgpt
    python3 aasp_monitor.py --init-gemini
    python3 aasp_monitor.py --init-deepseek
"""

import sys
import os
import json
import ssl
import asyncio
import logging
import hashlib
import re
import subprocess
import urllib.request
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import List, Dict, Set, Optional

import holidays as holidays_lib
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_LINE_SPACING, WD_ALIGN_PARAGRAPH
from playwright.async_api import async_playwright, BrowserContext, Page

# ─── Modo CI (GitHub Actions) ─────────────────────────────────────────────────
CI_MODE   = "--ci"   in sys.argv
SAAS_MODE = "--saas" in sys.argv  # disparado pelo SaaS: não salva em Downloads

# ─── Caminhos ────────────────────────────────────────────────────────────────
HOME = Path.home()
if CI_MODE:
    # GitHub Actions cloud: usa ~/.aasp como base
    _env_base = os.environ.get("AASP_BASE_DIR", "")
    BASE_DIR   = Path(_env_base) if _env_base else HOME / ".aasp"
    OUTPUT_DIR = BASE_DIR / "output"
elif SAAS_MODE:
    # Runner próprio disparado pelo SaaS: usa diretório temporário
    import tempfile
    BASE_DIR   = HOME / "Library" / "Application Support" / "AASPMonitor" if sys.platform == "darwin" \
                 else Path(os.environ.get("APPDATA", HOME)) / "AASPMonitor"
    OUTPUT_DIR = Path(tempfile.mkdtemp(prefix="aasp_saas_"))
elif sys.platform == "win32":
    BASE_DIR  = Path(os.environ.get("APPDATA", HOME)) / "AASPMonitor"
    OUTPUT_DIR = HOME / "Downloads"
else:
    BASE_DIR  = HOME / "Library" / "Application Support" / "AASPMonitor"
    OUTPUT_DIR = HOME / "Downloads"
CONFIG_FILE   = BASE_DIR / "config.json"
PROCESSED_DIR = BASE_DIR / "processed"
SESSIONS_DIR  = BASE_DIR / "sessions"
LOG_FILE      = BASE_DIR / "aasp_monitor.log"

for _d in [BASE_DIR, PROCESSED_DIR, SESSIONS_DIR, OUTPUT_DIR]:
    _d.mkdir(parents=True, exist_ok=True)

# Garante saída UTF-8 no Windows (evita erro de codec no GUI)
if sys.platform == "win32":
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")

# ─── API AASP ────────────────────────────────────────────────────────────────
AASP_API = "https://intimacaoapi.aasp.org.br/api/Associado/intimacao/json"

def _ssl_ctx() -> ssl.SSLContext:
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    return ctx

def fetch_publications(chave: str, data: date) -> List[Dict]:
    """Consulta a API AASP e retorna lista de publicações do dia."""
    url = (f"{AASP_API}?chave={chave}"
           f"&data={data.strftime('%Y-%m-%d')}&diferencial=false")
    log.info(f"Consultando API AASP: {data.strftime('%d/%m/%Y')}")
    req = urllib.request.Request(
        url, headers={"Accept": "application/json", "User-Agent": "AASPMonitor/1.0"}
    )
    try:
        with urllib.request.urlopen(req, timeout=30, context=_ssl_ctx()) as r:
            data_json = json.loads(r.read())
    except Exception as e:
        raise RuntimeError(f"Erro ao consultar API AASP: {e}")

    if data_json.get("erro"):
        raise RuntimeError(f"API AASP retornou erro: {data_json['erro']}")

    intimacoes = data_json.get("intimacoes", [])
    pubs = []
    for item in intimacoes:
        texto = (item.get("textoPublicacao") or "").strip()
        if not texto:
            continue
        pid = str(item.get("codigoRelacionamento") or
                  item.get("numeroPublicacao") or
                  pub_id(texto))
        pubs.append({
            "id":     pid,
            "text":   texto,
            "titulo": item.get("titulo", ""),
            "processo": item.get("numeroUnicoProcesso", ""),
        })

    log.info(f"API AASP: {len(pubs)} publicação(ões) encontrada(s).")
    return pubs

# ─── Logging ─────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)

# ─── Calendário Brasil / SP ───────────────────────────────────────────────────
_br_hols = holidays_lib.Brazil(state="SP", years=range(2024, 2032))
_sp_extra = {(1, 25), (7, 9), (11, 20)}

def _is_biz(d: date) -> bool:
    return d.weekday() < 5 and d not in _br_hols and (d.month, d.day) not in _sp_extra

def next_biz(d: date) -> date:
    d += timedelta(1)
    while not _is_biz(d):
        d += timedelta(1)
    return d

_DIAS = ["segunda-feira", "terça-feira", "quarta-feira",
         "quinta-feira", "sexta-feira", "sábado", "domingo"]

def fmt(d: date) -> str:
    return d.strftime("%d/%m/%Y")

def wday(d: date) -> str:
    return _DIAS[d.weekday()]

# ─── Estado (publicações já processadas) ─────────────────────────────────────
def _pfile(d: date) -> Path:
    return PROCESSED_DIR / f"{d.isoformat()}.json"

def load_processed(d: date) -> Set[str]:
    f = _pfile(d)
    return set(json.loads(f.read_text())) if f.exists() else set()

def save_processed(d: date, ids: Set[str]) -> None:
    _pfile(d).write_text(json.dumps(sorted(ids)))

def morning_txt_path(d: date) -> Path:
    """Caminho do .txt salvo pela execução da manhã (usado pela tarde para comparação)."""
    return BASE_DIR / f"publicacoes_{d.isoformat()}.txt"

def filter_new_pubs(all_pubs: List[Dict], morning_txt: Path) -> List[Dict]:
    """Retorna apenas publicações cujo texto NÃO está no .txt da manhã.
    Usa os primeiros 200 caracteres normalizados como fingerprint, robusto a
    diferenças de espaçamento ou quebras de linha entre as capturas."""
    if not morning_txt.exists():
        log.info("Arquivo .txt da manhã não encontrado — todas as publicações serão analisadas.")
        return all_pubs

    morning_content = re.sub(r"\s+", " ", morning_txt.read_text(encoding="utf-8"))
    new_pubs = []
    for pub in all_pubs:
        fingerprint = re.sub(r"\s+", " ", pub["text"][:200]).strip()
        if fingerprint and fingerprint not in morning_content:
            new_pubs.append(pub)
        else:
            log.info(f"Publicação já presente no relatório da manhã — ignorada.")
    return new_pubs

def pub_id(text: str) -> str:
    return hashlib.sha256(re.sub(r"\s+", " ", text[:600]).strip().encode()).hexdigest()[:20]

# ─── Configuração ─────────────────────────────────────────────────────────────
def load_config() -> Dict:
    # CI: config escrita pelo workflow a partir dos secrets do GitHub
    config_path = BASE_DIR / "config.json"
    if not config_path.exists():
        sys.exit("❌ Config não encontrada. Configure a chave AASP no app.")
    cfg = json.loads(config_path.read_text(encoding="utf-8"))
    if not cfg.get("chave_aasp"):
        sys.exit("❌ Chave AASP não configurada. Acesse Configurações → AASP.")
    return cfg


def lookup_cases_from_supabase(cnj_numbers: List[str]) -> Dict[str, Dict]:
    """Consulta o SaaS para identificar cliente e adverso por número CNJ.
    Retorna dict {cnj: {cliente, adverso, case_id}} para enriquecer o prompt."""
    if not cnj_numbers:
        return {}
    cfg = load_config()
    sb_url = cfg.get("supabase_url", "").rstrip("/")
    key    = cfg.get("supabase_service_role_key", "")
    if not sb_url or not key:
        return {}
    try:
        # Busca cases com joins em clients (active_party e passive_party)
        cnj_filter = ",".join(f'"{c}"' for c in cnj_numbers if c)
        url = (
            f"{sb_url}/rest/v1/cases"
            f"?cnj_number=in.({cnj_filter})"
            f"&select=id,cnj_number,client_id,active_party_id,passive_party_id"
            f",client:client_id(name)"
            f",active_party:active_party_id(name)"
            f",passive_party:passive_party_id(name)"
        )
        result = _sb_request("GET", url, key)
        mapping = {}
        for row in (result if isinstance(result, list) else []):
            cnj = row.get("cnj_number", "")
            if not cnj:
                continue
            cliente = (
                (row.get("client") or {}).get("name")
                or (row.get("active_party") or {}).get("name")
            )
            adverso = (row.get("passive_party") or {}).get("name")
            mapping[cnj] = {
                "cliente":  cliente,
                "adverso":  adverso,
                "case_id":  row.get("id"),
            }
        log.info(f"Supabase lookup: {len(mapping)} processo(s) identificado(s) de {len(cnj_numbers)}.")
        return mapping
    except Exception as e:
        log.warning(f"Supabase lookup falhou (prosseguindo sem identificação): {e}")
        return {}

# ─── Serviços de IA — Seletores e URLs ───────────────────────────────────────
AI_SERVICES = {
    "claude": {
        "label": "Claude.ai",
        "url":   "https://claude.ai",
        "new_chat": "https://claude.ai/new",
        "input": [
            'div[contenteditable="true"]',
            '[data-testid="composer-input"]',
            ".ProseMirror",
            'div[role="textbox"]',
        ],
        "send": [
            'button[aria-label="Send message"]',
            'button[aria-label="Send Message"]',
            'button[data-testid="send-button"]',
            'button[aria-label*="Send"]',
            'button[aria-label*="Enviar"]',
        ],
        "response": [
            '[data-testid="assistant-message"]',
            '.font-claude-message',
            '[class*="AssistantMessage"]',
        ],
        "stop": [
            'button[aria-label*="Stop"]',
            'button[aria-label*="stop"]',
            'button[data-testid*="stop"]',
        ],
        "login_url_bad": ["/login", "sign-in"],
        "file_input": ['input[type="file"]', 'input[accept*="text"]', 'input[accept]'],
        "file_btn":   ['button[aria-label*="ttach"]', 'button[aria-label*="ile"]',
                       'label[for*="file"]', '[data-testid*="attach"]'],
    },
    "chatgpt": {
        "label": "ChatGPT",
        "url":   "https://chatgpt.com",
        "new_chat": "https://chatgpt.com/",
        "input": [
            '#prompt-textarea',
            'div[contenteditable="true"][id*="prompt"]',
            'div[contenteditable="true"]',
        ],
        "send": [
            'button[data-testid="send-button"]',
            'button[aria-label*="Send"]',
            'button[aria-label*="Enviar"]',
        ],
        "response": [
            '[data-message-author-role="assistant"] .markdown',
            '[data-message-author-role="assistant"]',
            '.text-message',
        ],
        "stop": [
            'button[aria-label="Stop streaming"]',
            'button[aria-label*="Stop"]',
            'button[data-testid="stop-button"]',
        ],
        "login_url_bad": ["/auth", "auth0", "login", "signin"],
        "file_input": ['input[type="file"]'],
        "file_btn": [
            # Botão de anexo atual do ChatGPT (junho 2026)
            'button[aria-label="Attach files"]',
            'button[aria-label="Attach Files"]',
            'button[data-testid="attachment-button"]',
            'button[data-testid*="attach"]',
            # Variações de aria-label
            'button[aria-label*="ttach"]',
            'button[aria-label*="Arquivo"]',
            'button[aria-label*="arquivo"]',
            'button[aria-label*="Upload"]',
            'button[aria-label*="upload"]',
            # Botão com ícone de clipe (posição antes do campo de input)
            'label[for*="file"]',
            'label[for="file-upload"]',
        ],
    },
    "gemini": {
        "label": "Gemini",
        "url":   "https://gemini.google.com",
        "new_chat": "https://gemini.google.com/app",
        "input": [
            '.ql-editor',
            'rich-textarea .ql-editor',
            'div[contenteditable="true"]',
        ],
        "send": [
            'button[aria-label="Send message"]',
            'button[aria-label*="Enviar"]',
            'button.send-button',
            'button[jsname]',
        ],
        "response": [
            'model-response .markdown',
            '.model-response-text',
            'message-content .markdown',
            '[class*="response"] .markdown',
        ],
        "stop": [
            'button[aria-label="Stop response"]',
            'button[aria-label*="Stop"]',
        ],
        "login_url_bad": ["accounts.google.com", "signin"],
        "file_input": ['input[type="file"]'],
        "file_btn":   ['button[aria-label*="Upload"]', 'button[aria-label*="Attach"]',
                       'button[aria-label*="arquivo"]', '[data-tooltip*="Upload"]'],
    },
    "deepseek": {
        "label": "DeepSeek",
        "url":   "https://chat.deepseek.com",
        "new_chat": "https://chat.deepseek.com/",
        "input": [
            'textarea#chat-input',
            'textarea[placeholder]',
            'textarea',
            'div[contenteditable="true"]',
            '[data-testid="chat-input"]',
            '.chat-input textarea',
            '#chat-input',
        ],
        "send": [
            'button[aria-label="Send message"]',
            'button[type="submit"]',
            'div[role="button"][aria-label*="Send"]',
        ],
        "response": [
            # Seletores específicos do DeepSeek (2024-2025)
            '.ds-markdown.ds-markdown--block',
            '.ds-markdown',
            '[class*="message-content"] .ds-markdown',
            '[class*="prose"]',
            # Fallback genérico: última mensagem do assistente
            '[class*="assistant"] [class*="content"]',
            '[class*="bot"] [class*="content"]',
            '.markdown-body',
        ],
        "stop": [
            # Botão de parar do DeepSeek
            'button[aria-label*="Stop"]',
            'div[role="button"][aria-label*="Stop"]',
            '[class*="stop-btn"]',
            '[class*="stopBtn"]',
        ],
        "login_url_bad": ["/login", "/signin", "/sign-in"],
        "file_input": ['input[type="file"]'],
        "file_btn":   ['button[aria-label*="Upload"]', 'button[aria-label*="Attach"]',
                       'label[for*="file"]'],
    },
}

# ─── Contextos Playwright ────────────────────────────────────────────────────
def _browser_args():
    return ["--no-sandbox", "--disable-blink-features=AutomationControlled"]

async def ai_ctx(pw, service: str):
    headless = CI_MODE
    ctx = await pw.chromium.launch_persistent_context(
        str(SESSIONS_DIR / service),
        headless=headless,
        viewport={"width": 1280, "height": 1000},
        args=_browser_args(),
    )
    # CI: restaura cookies exportados via export_session.py
    if CI_MODE:
        cookies_file = BASE_DIR / f"cookies_{service}.json"
        if cookies_file.exists():
            try:
                cookies = json.loads(cookies_file.read_text())
                await ctx.add_cookies(cookies)
                log.info(f"[CI] {len(cookies)} cookies restaurados para {service}.")
            except Exception as e:
                log.warning(f"[CI] Falha ao restaurar cookies: {e}")
    return ctx


async def _ci_deepseek_login(page: Page) -> bool:
    """Login automático no DeepSeek com e-mail e senha (apenas em modo CI)."""
    email    = os.environ.get("DEEPSEEK_EMAIL", "")
    password = os.environ.get("DEEPSEEK_PASSWORD", "")
    if not email or not password:
        log.warning("[CI] DEEPSEEK_EMAIL ou DEEPSEEK_PASSWORD não definidos.")
        return False
    try:
        log.info("[CI] Fazendo login no DeepSeek...")
        await page.goto("https://chat.deepseek.com/sign_in", wait_until="domcontentloaded", timeout=30_000)
        await asyncio.sleep(3)

        # Screenshot para diagnóstico
        ss_path = str(OUTPUT_DIR / "debug_deepseek_login.png")
        await page.screenshot(path=ss_path, full_page=True)
        log.info(f"[CI] Screenshot da tela de login salvo: {ss_path}")

        # Log de todos os inputs visíveis para diagnóstico
        inputs_info = await page.evaluate("""() => {
            return Array.from(document.querySelectorAll('input')).map(el => ({
                type: el.type, name: el.name, placeholder: el.placeholder,
                id: el.id, visible: el.offsetParent !== null
            }));
        }""")
        log.info(f"[CI] Inputs encontrados na página: {inputs_info}")

        # Preenche e-mail — usa os inputs visíveis em ordem (1º = e-mail, 2º = senha)
        inputs = page.locator('.ds-input__input, input[type="text"], input[type="email"], input:not([type="password"])')
        for sel in ['.ds-input__input', 'input[placeholder*="email" i]',
                    'input[placeholder*="Phone" i]', 'input[type="text"]', 'input:first-of-type']:
            try:
                el = page.locator(sel).first
                if await el.count() and await el.is_visible(timeout=2000):
                    await el.fill(email)
                    log.info(f"[CI] E-mail preenchido via '{sel}'.")
                    break
            except Exception:
                continue

        await asyncio.sleep(0.5)

        # Preenche senha — segundo input ou input[type=password]
        for sel in ['input[type="password"]', '.ds-input__input:nth-of-type(2)']:
            try:
                el = page.locator(sel).first
                if await el.count() and await el.is_visible(timeout=2000):
                    await el.fill(password)
                    log.info(f"[CI] Senha preenchida via '{sel}'.")
                    break
            except Exception:
                continue

        await asyncio.sleep(0.5)

        # Clica em entrar — tenta múltiplos seletores, fallback para Enter
        btn_sels = [
            'button[type="submit"]',
            'button:has-text("Log in")',
            'button:has-text("Login")',
            'button:has-text("Sign in")',
            'button:has-text("Continue")',
            'div[role="button"]:has-text("Log in")',
            'div[role="button"]:has-text("Login")',
        ]
        clicked = False
        for btn_sel in btn_sels:
            try:
                btn = page.locator(btn_sel).first
                if await btn.count() and await btn.is_visible(timeout=2000):
                    await btn.click()
                    clicked = True
                    log.info(f"[CI] Botão clicado: '{btn_sel}'.")
                    break
            except Exception:
                continue
        if not clicked:
            log.warning("[CI] Botão não encontrado — enviando Enter.")
            await page.keyboard.press("Enter")

        await asyncio.sleep(6)

        # Screenshot pós-login
        await page.screenshot(path=str(OUTPUT_DIR / "debug_deepseek_post_login.png"), full_page=True)
        log.info(f"[CI] URL pós-login: {page.url}")

        if "login" not in page.url and "sign_in" not in page.url and "signin" not in page.url:
            log.info("[CI] Login DeepSeek bem-sucedido.")
            return True
        log.warning(f"[CI] Login DeepSeek falhou. URL: {page.url}")
        return False
    except Exception as e:
        log.error(f"[CI] Erro no login DeepSeek: {e}")
        try:
            await page.screenshot(path=str(OUTPUT_DIR / "debug_deepseek_error.png"), full_page=True)
        except Exception:
            pass
        return False

# ─── Prompts por serviço ──────────────────────────────────────────────────────

# Núcleo jurídico comum aos dois prompts
_PROMPT_CORE = """\
Estou anexando um arquivo .txt com as publicações expedidas em nome de Rogério, obtidas no site da AASP. \
Analise o conteúdo de cada publicação e indique se há alguma providência a ser tomada por alguma das partes, \
indicando qual parte deverá tomá-la. Se duas ou mais providências forem cabíveis, indique todas elas. \
Se não houver providências, diga que não há nada a fazer. \
Por se tratar de publicações jurídicas, em alguns casos o prazo não estará expresso, sendo necessário identificá-lo no CPC. \
Além da indicação do número de dias do prazo, indique o prazo fatal (último dia do prazo) e o prazo administrativo \
(dois dias úteis antes do prazo fatal). Se houver mais de uma possibilidade de recurso, indique os prazos em todas. \
Caso não saiba alguma das informações, não invente — informe que não sabe. \
Cada análise deve ser limpa, bem dividida, direta e objetiva. \
Caso haja publicações idênticas (mesmo processo e mesmo conteúdo), faça a análise apenas da primeira e informe as demais. \
Observações importantes: \
em face de sentenças, acórdãos e despachos saneadores cabem embargos de declaração (prazo: 5 dias); \
o prazo para manifestação sobre embargos de declaração é de 5 dias; \
o prazo de recurso inominado no juizado especial é de 10 dias; \
o prazo de contrarrazões ao recurso inominado é de 10 dias; \
quando a decisão determina providência sem fixar prazo expressamente, o prazo é de 5 dias; \
dos acórdãos do TJ e TRF cabem, em tese, simultaneamente, REsp e RE. \
Os prazos são contados em dias úteis, pelo calendário do Brasil. \
Na contagem, considere a data da publicação no .txt como data de disponibilização, e o dia útil seguinte como data da publicação. \
Clientes habituais de Rogério (não exclusivos): \
INSTITUTO DE PREVIDÊNCIA DOS SERVIDORES MUNICIPAIS DE SÃO VICENTE; \
SUPERINTENDENTE DO INSTITUTO DE PREVIDÊNCIA DOS SERVIDORES MUNICIPAIS DE SÃO VICENTE; \
ANDRÉ NOGUEIRA GOMES; RICARDO MEHANNA KHAMIS. \
Busque identificar o cliente representado por Rogério quando possível; se não conseguir, não invente.\
"""

# Claude: pede artefato .docx (gera arquivo baixável)
_PROMPT_CLAUDE = (
    "Estou anexando um arquivo .txt com as publicações expedidas em nome de Rogério, "
    "obtidas no site da AASP. Monte um arquivo em word (arquivo .docx) no qual constem "
    "todas as publicações. Não gere documentos em outros formatos (.html, .txt etc.). "
    "\n\nLAYOUT OBRIGATÓRIO DO ARQUIVO:\n"
    "• Fonte: Tahoma, tamanho 11pt, espaçamento entre linhas 1,5.\n"
    "• Margens: 2,54 cm em todos os lados.\n"
    "• Cabeçalho do documento: texto 'PUBLICAÇÕES AASP' em Tahoma Bold 14pt, cor azul (#2E74B5).\n"
    "• Linha de data logo abaixo do cabeçalho: Tahoma 9pt, cor cinza (#595959), com a data de disponibilização e data de publicação.\n"
    "• Cada publicação começa com 'PUBLICAÇÃO N' (onde N é o número) em 13pt, cor preta.\n"
    "• Dentro de cada publicação, use EXATAMENTE estes quatro cabeçalhos de seção em Tahoma 11pt, cor azul (#2E74B5):\n"
    "  – Dados do Processo\n"
    "  – Resumo da Decisão\n"
    "  – Cliente de Rogério\n"
    "  – Providências e Prazos\n"
    "• Texto das seções: Tahoma 11pt, cor preta.\n"
    "• Rodapé do documento: 'Documento gerado automaticamente...' em Tahoma 8pt, cor cinza claro (#A0A0A0).\n"
    "• NÃO use destaque em amarelo em nenhum trecho.\n"
    "• NÃO use negrito em excesso — apenas nos cabeçalhos de seção.\n\n"
    + _PROMPT_CORE
)

# ChatGPT / Gemini / DeepSeek: texto estruturado — o app gera o .docx localmente
_PROMPT_TEXT = (
    _PROMPT_CORE
    + "\n\nIMPORTANTE: Responda APENAS com o texto da análise, usando EXATAMENTE a "
    "estrutura abaixo para cada publicação:\n\n"
    "PUBLICAÇÃO N\n"
    "Dados do Processo\n"
    "[campos como Processo, Órgão, Tipo, Vara / Comarca, partes, Magistrado — um por linha]\n"
    "Resumo da Decisão\n"
    "[resumo do ato]\n"
    "Cliente de Rogério\n"
    "[identificação do cliente e papel processual]\n"
    "Providências e Prazos\n"
    "[lista numerada de providências, cada uma com Parte, Prazo, Prazo administrativo e Prazo fatal]\n\n"
    "NÃO gere arquivo, NÃO use código, NÃO inclua links de download. "
    "Não use formatação markdown (##, **negrito**, etc.) — use apenas texto simples com os cabeçalhos acima. "
    "Sua resposta será convertida automaticamente em documento Word pelo sistema."
)

PROMPT_JSON = """\
Com base na análise que você acabou de fazer — incluindo o documento gerado, \
se houver — gere um JSON estruturado com os dados de cada publicação. \
Retorne APENAS o JSON válido, sem texto antes ou depois, \
sem blocos de código markdown (não use ```json). Formato:
{
  "publicacoes": [
    {
      "numero": 1,
      "processo_cnj": "0000000-00.0000.0.00.0000",
      "tipo_ato": "Sentença",
      "cliente_rogerio": "Nome do cliente ou null",
      "polo_cliente": "ativo",
      "parte_adversa": "Nome ou null",
      "resumo": "Resumo breve da decisão",
      "sem_providencia": false,
      "providencias": [
        {
          "descricao": "Recurso de Apelação",
          "destinatario": "Rogério",
          "prazo_dias": 15,
          "prazo_adm": "2025-07-10",
          "prazo_fatal": "2025-07-12"
        }
      ]
    }
  ]
}
Regras:
- Datas no formato AAAA-MM-DD.
- polo_cliente: "ativo", "passivo" ou null.
- Se não houver providências: providencias = [] e sem_providencia = true.
- Se não souber o CNJ: processo_cnj = null.
- Se houver múltiplas providências, liste todas em providencias[].
- Publicações idênticas descartadas na análise: inclua com providencias = [] e sem_providencia = true.\
"""


def parse_json_response(text: str) -> dict:
    """Extrai e parseia o JSON da resposta da IA."""
    text = re.sub(r"```(?:json)?", "", text).strip().rstrip("`").strip()
    match = re.search(r'\{[\s\S]*\}', text)
    if match:
        text = match.group(0)
    try:
        return json.loads(text)
    except Exception as e:
        log.warning(f"Não foi possível parsear JSON da resposta: {e}")
        return {"publicacoes": []}


def _build_prompt(base_claude: bool) -> str:
    """Monta o prompt final combinando o texto base (padrão ou customizado do config)
    com a lista de clientes (padrão ou customizada do config)."""
    cfg = load_config()

    # ── Texto base do prompt ──────────────────────────────────────────────────
    custom_prompt = (cfg.get("prompt_claude") if base_claude else cfg.get("prompt_text", "")).strip()
    if custom_prompt:
        base = custom_prompt
    else:
        base = _PROMPT_CLAUDE if base_claude else _PROMPT_TEXT

    # ── Lista de clientes ─────────────────────────────────────────────────────
    custom_clients = cfg.get("prompt_clientes", "").strip()
    if custom_clients:
        # Substitui o bloco de clientes padrão pelo customizado
        base = re.sub(
            r"Clientes habituais de Rogério[^\\]*?Busque identificar[^\\]*?\\\s*",
            "",
            base,
            flags=re.DOTALL,
        )
        base = base.rstrip() + (
            f"\nClientes habituais de Rogério (não exclusivos): {custom_clients} "
            "Busque identificar o cliente representado por Rogério quando possível; "
            "se não conseguir, não invente."
        )

    return base


def get_prompt(service: str, txt_path: Optional[Path] = None) -> str:
    """Para Claude: retorna o prompt de artefato (arquivo será anexado separadamente).
    Para demais serviços: embute o conteúdo do .txt diretamente no prompt,
    evitando upload de arquivo (que pode falhar por limite de plano)."""
    if service == "claude":
        return _build_prompt(base_claude=True)
    base = _build_prompt(base_claude=False)
    if txt_path and txt_path.exists():
        content = txt_path.read_text(encoding="utf-8")
        return base + f"\n\nSEGUE O CONTEÚDO DAS PUBLICAÇÕES:\n\n{content}"
    return base

def save_pubs_txt(pubs: List[Dict], avail: date, pub: date, run_type: str = "morning",
                  case_map: Optional[Dict] = None) -> Path:
    lines = [
        f"PUBLICAÇÕES AASP — {fmt(avail)}",
        f"Data da disponibilização: {fmt(avail)} ({wday(avail)})",
        f"Data da publicação: {fmt(pub)} ({wday(pub)})",
        f"Total de publicações: {len(pubs)}",
        "=" * 60, "",
    ]
    for i, p in enumerate(pubs, 1):
        lines.append(f"PUBLICAÇÃO {i}:")
        # Enriquece com dados do SaaS se disponíveis
        cnj = p.get("processo", "")
        if case_map and cnj and cnj in case_map:
            info = case_map[cnj]
            if info.get("cliente"):
                lines.append(f"[Cliente identificado no sistema: {info['cliente']}]")
            if info.get("adverso"):
                lines.append(f"[Parte adversa identificada: {info['adverso']}]")
        lines += [p["text"], "", "-" * 60, ""]
    suffix = "" if run_type == "morning" else "_tarde"
    txt_path = BASE_DIR / f"publicacoes_{avail.isoformat()}{suffix}.txt"
    txt_path.write_text("\n".join(lines), encoding="utf-8")
    return txt_path

def cleanup_old_txts() -> None:
    """Remove arquivos .txt de publicações mais antigos que o prazo configurado."""
    cfg = load_config()
    days = int(cfg.get("txt_retention_days", 30))
    if days <= 0:
        return  # 0 = manter indefinidamente
    cutoff = date.today() - timedelta(days=days)
    removed = 0
    for f in BASE_DIR.glob("publicacoes_*.txt"):
        try:
            # Nome: publicacoes_AAAA-MM-DD.txt
            file_date = date.fromisoformat(f.stem.replace("publicacoes_", ""))
            if file_date < cutoff:
                f.unlink()
                log.info(f"Arquivo removido (>{days} dias): {f.name}")
                removed += 1
        except Exception:
            continue
    if removed:
        log.info(f"Limpeza: {removed} arquivo(s) .txt removido(s).")

# ─── IA: Funções genéricas ────────────────────────────────────────────────────

def _resp_js_for(service: str, prompt_start: str) -> str:
    escaped = prompt_start.replace("'", "\\'").replace("\n", " ")[:120]
    svc = AI_SERVICES[service]
    specific_sels = json.dumps(svc["response"])
    return f"""() => {{
    // Marcadores de UI que NÃO são respostas da IA
    const uiNoise = [
        'chats anônimos', 'anonymous chats', 'configurações de cookies',
        'utilizamos cookies', 'aceitar todos os cookies', 'cookie settings',
        'quer ser notificado', 'want to be notified', 'claude fable',
        'baixo', 'saiba mais', 'opens in new tab',
    ];
    function isNoise(txt) {{
        const t = txt.toLowerCase();
        return uiNoise.some(n => t.includes(n)) || txt.length < 80;
    }}
    const specific = {specific_sels};
    for (const sel of specific) {{
        const els = document.querySelectorAll(sel);
        if (els.length > 0) {{
            // Retorna o texto MAIS LONGO (não o último) para evitar banners/toasts
            const texts = Array.from(els)
                .map(e => (e.innerText || '').trim())
                .filter(t => t.length > 80 && !isNoise(t));
            if (texts.length > 0) {{
                texts.sort((a, b) => b.length - a.length);
                return texts[0];
            }}
        }}
    }}
    const userStart = '{escaped}';
    // Fallback genérico: percorre candidatos excluindo a mensagem do usuário e ruídos
    const candidates = document.querySelectorAll(
        '[data-testid$="-message"], .prose, [class*="message"], [class*="Message"],' +
        '[class*="response"], [class*="Response"], [class*="assistant"], [class*="bot"]'
    );
    let best = '';
    for (let i = 0; i < candidates.length; i++) {{
        const txt = (candidates[i].innerText || '').trim();
        if (txt.length > best.length && txt.length > 100
            && !txt.startsWith(userStart.substring(0, 60))
            && !isNoise(txt)) {{
            best = txt;
        }}
    }}
    return best;
}}"""


def _resp_js_last(service: str) -> str:
    """Retorna a última mensagem do assistente (não a mais longa) — para o JSON."""
    svc = AI_SERVICES[service]
    specific_sels = json.dumps(svc["response"])
    return f"""() => {{
    const specific = {specific_sels};
    for (const sel of specific) {{
        const els = document.querySelectorAll(sel);
        if (els.length > 0) {{
            const texts = Array.from(els)
                .map(e => (e.innerText || '').trim())
                .filter(t => t.length > 30);
            if (texts.length > 0) return texts[texts.length - 1];
        }}
    }}
    return '';
}}"""


async def _send_and_receive_last(page: Page, service: str, text: str) -> str:
    """Envia mensagem e captura a última resposta do assistente (para JSON)."""
    svc = AI_SERVICES[service]
    input_el = None
    for sel in svc["input"]:
        try:
            el = page.locator(sel).first
            if await el.count():
                input_el = el
                break
        except Exception:
            continue
    if not input_el:
        return ""
    await _send_text_message(page, service, input_el, text)
    await asyncio.sleep(6)
    js = _resp_js_last(service)
    for _ in range(60):  # até 4 min
        await asyncio.sleep(4)
        still_streaming = False
        for stop_sel in svc["stop"]:
            try:
                btn = page.locator(stop_sel).first
                if await btn.count() and await btn.is_visible():
                    still_streaming = True
                    break
            except Exception:
                pass
        if not still_streaming:
            try:
                result = await page.evaluate(js)
                if result and len(result) > 30:
                    return result
            except Exception:
                pass
    return ""


async def ai_is_logged_in(page: Page, service: str) -> bool:
    svc = AI_SERVICES[service]
    await page.goto(svc["url"], wait_until="domcontentloaded", timeout=30_000)
    try:
        await page.wait_for_load_state("networkidle", timeout=20_000)
    except Exception:
        pass
    await asyncio.sleep(2)

    needs_login = any(bad in page.url for bad in svc["login_url_bad"])
    chat_input_found = False
    if not needs_login:
        for sel in svc["input"]:
            try:
                if await page.locator(sel).count():
                    chat_input_found = True
                    return True
            except Exception:
                continue

    # Se não achou o input de chat, provavelmente está na tela de login
    # (DeepSeek mostra login sem "/login" na URL quando cookies expiram)
    if not chat_input_found:
        needs_login = True

    # CI: tenta login por e-mail/senha
    if CI_MODE and needs_login:
        if service == "deepseek":
            ok = await _ci_deepseek_login(page)
            if ok:
                await page.goto(svc["url"], wait_until="domcontentloaded", timeout=30_000)
                await asyncio.sleep(3)
                return True
        log.warning(f"[CI] Sessão {service} expirada e login automático não disponível.")
        return False

    return not needs_login

async def _dismiss_overlays(page: Page, service: str) -> None:
    """Fecha popups, banners de cookies e modais que possam estar bloqueando a UI."""
    label = AI_SERVICES[service]["label"]

    # Botões de fechar / aceitar / dispensar em pt-BR e en-US
    close_texts = [
        "Aceitar Todos os Cookies", "Aceitar todos os cookies",
        "Accept All Cookies", "Accept all cookies",
        "Rejeitar Todos os Cookies", "Rejeitar todos os cookies",
        "Reject All Cookies",
        "Got it", "OK", "Fechar", "Close", "Dismiss",
        "I accept", "Concordo",
    ]
    close_sels = [
        # Botão X genérico de modal
        'button[aria-label="Close"]', 'button[aria-label="Fechar"]',
        'button[aria-label="close"]',
        '[data-testid="close-button"]',
        # Cookie banners do Claude
        'button:has-text("Aceitar")',
        'button:has-text("Accept")',
        'button:has-text("Reject")',
        'button:has-text("Rejeitar")',
        # Modais de "novidades" / upgrade do Claude
        'button:has-text("Got it")',
        'button:has-text("OK")',
        'button:has-text("Dismiss")',
        'button:has-text("Continue")',
        'button:has-text("Continuar")',
        # Overlay genérico de promoção
        '[role="dialog"] button',
    ]
    dismissed = False
    for sel in close_sels:
        try:
            btn = page.locator(sel).first
            if await btn.count() and await btn.is_visible(timeout=1500):
                await btn.click(timeout=3000)
                log.info(f"[{label}] Overlay dispensado: {sel}")
                dismissed = True
                await asyncio.sleep(1)
                break
        except Exception:
            continue

    # Verifica texto visível de cookie banner e clica no botão mais próximo
    if not dismissed:
        for txt in close_texts:
            try:
                btn = page.get_by_role("button", name=txt)
                if await btn.count() and await btn.is_visible(timeout=1000):
                    await btn.click(timeout=3000)
                    log.info(f"[{label}] Cookie banner dispensado: '{txt}'")
                    await asyncio.sleep(1)
                    break
            except Exception:
                continue

async def _close_extra_pages(ctx, main_page: Page, service: str) -> None:
    """Fecha quaisquer abas extras (propagandas, upgrades) que o Claude abriu."""
    label = AI_SERVICES[service]["label"]
    for p in ctx.pages:
        if p != main_page:
            try:
                url = p.url
                await p.close()
                log.info(f"[{label}] Aba extra fechada: {url}")
            except Exception:
                pass

async def ai_new_conversation(page: Page, service: str) -> None:
    svc = AI_SERVICES[service]
    await page.goto(svc["new_chat"], wait_until="domcontentloaded", timeout=30_000)
    try:
        await page.wait_for_load_state("networkidle", timeout=20_000)
    except Exception:
        pass
    await asyncio.sleep(2)
    await _dismiss_overlays(page, service)

async def _file_confirmed_in_ui(page: Page) -> bool:
    """Verifica se apareceu algum card/preview de arquivo na interface após o upload."""
    try:
        result = await page.evaluate("""() => {
            // Procura elementos típicos de preview de arquivo (card de upload)
            const sels = [
                '[data-testid*="file-thumb"]',
                '[data-testid*="attachment"]',
                '[class*="FilePreview"]',
                '[class*="file-preview"]',
                '[class*="attachment"]',
                '[class*="Attachment"]',
                // Botão de remover anexo — aparece sempre que há um arquivo
                'button[aria-label*="Remover"]',
                'button[aria-label*="Remove"]',
                'button[aria-label*="remov"]',
                'button[aria-label*="Excluir anexo"]',
                'button[aria-label*="Delete attachment"]',
            ];
            for (const s of sels) {
                if (document.querySelector(s)) return true;
            }
            // Fallback: procura qualquer menção a .txt em elementos pequenos (cards)
            const cards = document.querySelectorAll('span, p, div[class*="name"], div[class*="file"]');
            for (const el of cards) {
                const t = (el.innerText || '').toLowerCase();
                if (t.includes('.txt') && t.length < 100) return true;
            }
            return false;
        }""")
        return bool(result)
    except Exception:
        return False

async def _attach_chatgpt(page: Page, attach_file: Path) -> bool:
    """Fluxo específico do ChatGPT: tenta input direto primeiro, depois menu "+" → upload."""
    label = "ChatGPT"

    # ── Abordagem 0: input[type=file] oculto direto (mais confiável, não depende da UI)
    try:
        inputs = page.locator('input[type="file"]')
        n = await inputs.count()
        if n:
            for idx in range(n):
                try:
                    fi = inputs.nth(idx)
                    await fi.set_input_files(str(attach_file))
                    log.info(f"[{label}] Arquivo enviado via input[type=file] direto (idx={idx}).")
                    await asyncio.sleep(3)
                    if await _file_confirmed_in_ui(page):
                        log.info(f"[{label}] ✓ Arquivo confirmado na interface (método direto).")
                        return True
                    log.debug(f"[{label}] input direto idx={idx}: arquivo não confirmado, tentando próximo.")
                except Exception as ex:
                    log.debug(f"[{label}] input direto idx={idx} falhou: {ex}")
        else:
            log.debug(f"[{label}] Nenhum input[type=file] encontrado na página.")
    except Exception as ex:
        log.debug(f"[{label}] Falha ao buscar input[type=file]: {ex}")

    log.info(f"[{label}] Método direto não funcionou — tentando menu '+' → upload...")

    # ── Abordagem 1: botão "+" → menu → 'Fazer upload do computador' → file chooser
    # Seletores possíveis para o botão "+" de anexo (dentro do campo de input)
    attach_btn_sels = [
        'button[aria-label="Adicionar anexos"]',
        'button[aria-label="Adicionar anexo"]',
        'button[aria-label="Add attachments"]',
        'button[aria-label="Attach files"]',
        'button[aria-label*="nexo"]',
        'button[aria-label*="ttach"]',
        'button[aria-label*="Upload"]',
        # Botão "+" visível no canto esquerdo do campo (sem aria-label específico)
        'div[class*="composer"] button:first-of-type',
        'form button:first-of-type',
    ]

    # Textos do item de menu "Fazer upload do computador"
    upload_menu_texts = [
        "Fazer upload do computador",
        "Upload from computer",
        "Upload from Computer",
        "Computador",
        "Computer",
        "Fazer upload",
    ]

    for attempt in range(1, 4):
        log.info(f"[{label}] Tentativa {attempt}/3 de anexar '{attach_file.name}'...")

        # Passo 1: clicar no botão "+" para abrir o menu de anexo
        btn_clicked = False
        for sel in attach_btn_sels:
            try:
                btn = page.locator(sel).first
                if await btn.count() and await btn.is_visible(timeout=2000):
                    await btn.click()
                    log.info(f"[{label}] Botão de anexo clicado: '{sel}'.")
                    btn_clicked = True
                    break
            except Exception as e:
                log.debug(f"[{label}] Botão '{sel}' falhou: {e}")

        if not btn_clicked:
            log.warning(f"[{label}] Tentativa {attempt}: botão '+' não encontrado.")
            await asyncio.sleep(2)
            continue

        # Passo 2: aguardar o menu aparecer e clicar em "Fazer upload"
        await asyncio.sleep(1)
        menu_clicked = False
        for txt in upload_menu_texts:
            try:
                item = page.get_by_text(txt, exact=False).first
                if await item.count() and await item.is_visible(timeout=3000):
                    async with page.expect_file_chooser(timeout=8000) as fc_info:
                        await item.click()
                    fc = await fc_info.value
                    await fc.set_files(str(attach_file))
                    log.info(f"[{label}] Arquivo enviado via menu '{txt}'.")
                    menu_clicked = True
                    break
            except Exception as e:
                log.debug(f"[{label}] Menu '{txt}' falhou: {e}")

        if not menu_clicked:
            # Menu não apareceu — tenta file chooser direto do botão (sem menu)
            log.debug(f"[{label}] Menu não apareceu. Tentando file chooser direto...")
            try:
                fi = page.locator('input[type="file"]').first
                if await fi.count():
                    await fi.set_input_files(str(attach_file))
                    log.info(f"[{label}] Arquivo enviado via input[type=file] direto.")
                    menu_clicked = True
            except Exception as e:
                log.debug(f"[{label}] input direto também falhou: {e}")

        if not menu_clicked:
            await page.screenshot(
                path=str(BASE_DIR / f"debug_chatgpt_attach_{attempt}.png"), full_page=True
            )
            log.warning(f"[{label}] Tentativa {attempt} falhou. Screenshot salvo.")
            await asyncio.sleep(2)
            continue

        # Passo 3: confirma que o card de upload apareceu (até 12s)
        log.info(f"[{label}] Aguardando preview do arquivo na interface...")
        for _ in range(12):
            await asyncio.sleep(1)
            if await _file_confirmed_in_ui(page):
                log.info(f"[{label}] ✓ Arquivo confirmado na interface.")
                return True

        await page.screenshot(
            path=str(BASE_DIR / f"debug_chatgpt_attach_{attempt}.png"), full_page=True
        )
        log.warning(f"[{label}] Tentativa {attempt}: preview não apareceu. Screenshot salvo.")
        await asyncio.sleep(2)

    log.error(f"[{label}] Falha definitiva após 3 tentativas.")
    return False

async def _attach_and_verify(
    page: Page, service: str, attach_file: Path, label: str, svc: dict
) -> bool:
    """Tenta anexar o arquivo e confirma que apareceu na interface."""
    # ChatGPT usa menu de duas etapas — fluxo específico
    if service == "chatgpt":
        return await _attach_chatgpt(page, attach_file)

    # Demais serviços: input direto ou file chooser via botão
    filename = attach_file.name
    for attempt in range(1, 4):
        log.info(f"[{label}] Tentativa {attempt}/3 de anexar '{filename}'...")
        attached = False

        for sel in svc["file_input"]:
            try:
                fi = page.locator(sel).first
                if await fi.count():
                    await fi.set_input_files(str(attach_file))
                    log.info(f"[{label}] Arquivo anexado via '{sel}'.")
                    attached = True
                    break
            except Exception as e:
                log.debug(f"[{label}] input falhou ({sel}): {e}")

        if not attached:
            for btn_sel in svc["file_btn"]:
                try:
                    btn = page.locator(btn_sel).first
                    if await btn.count() and await btn.is_visible():
                        async with page.expect_file_chooser(timeout=8000) as fc_info:
                            await btn.click()
                        fc = await fc_info.value
                        await fc.set_files(str(attach_file))
                        log.info(f"[{label}] Arquivo anexado via file chooser ({btn_sel}).")
                        attached = True
                        break
                except Exception as e:
                    log.debug(f"[{label}] file chooser falhou ({btn_sel}): {e}")

        if not attached:
            log.warning(f"[{label}] Tentativa {attempt}: nenhum método funcionou.")
            await asyncio.sleep(3)
            continue

        for _ in range(10):
            await asyncio.sleep(1)
            if await _file_confirmed_in_ui(page):
                log.info(f"[{label}] ✓ Arquivo confirmado na interface.")
                return True

        await page.screenshot(
            path=str(BASE_DIR / f"debug_{service}_attach_{attempt}.png"), full_page=True
        )
        log.warning(f"[{label}] Tentativa {attempt}: preview não apareceu. Screenshot salvo.")
        await asyncio.sleep(2)

    log.error(f"[{label}] Falha definitiva após 3 tentativas.")
    return False

def _copy_to_clipboard(text: str) -> None:
    if sys.platform == "win32":
        subprocess.run("clip", input=text.encode("utf-16-le"), check=True, shell=True)
    elif sys.platform == "darwin":
        subprocess.run(["pbcopy"], input=text.encode("utf-8"), check=True)
    else:
        subprocess.run(["xclip", "-selection", "clipboard"],
                       input=text.encode("utf-8"), check=True)

_MOD = "Control" if sys.platform == "win32" else "Meta"

async def _send_text_message(page: Page, service: str, input_el, text: str) -> None:
    """Digita e envia uma mensagem de texto puro no campo de input."""
    svc = AI_SERVICES[service]
    _copy_to_clipboard(text)
    await input_el.click()
    await asyncio.sleep(0.3)
    await page.keyboard.press(f"{_MOD}+a")
    await asyncio.sleep(0.1)
    await page.keyboard.press(f"{_MOD}+v")
    await asyncio.sleep(1.0)
    # Envia
    sent = False
    for sel in svc["send"]:
        try:
            btn = page.locator(sel).last
            if await btn.count() and await btn.is_enabled():
                await btn.click()
                sent = True
                break
        except Exception:
            continue
    if not sent:
        await input_el.press("Enter")

async def ai_send_and_receive(
    page: Page,
    service: str,
    prompt_text: str,
    attach_file: Optional[Path] = None,
) -> str:
    svc = AI_SERVICES[service]
    label = svc["label"]
    log.info(f"[{label}] Localizando campo de input...")

    # Fecha abas extras e limpa overlays antes de interagir
    await _close_extra_pages(page.context, page, service)
    await _dismiss_overlays(page, service)

    input_el = None
    for sel in svc["input"]:
        try:
            el = page.locator(sel).first
            if await el.count():
                input_el = el
                log.info(f"[{label}] Input encontrado: {sel}")
                break
        except Exception:
            continue

    if not input_el:
        # Tira screenshot e loga todos os elementos interativos para diagnóstico
        ss = OUTPUT_DIR / f"debug_{service}_input.png"
        await page.screenshot(path=str(ss), full_page=True)
        log.info(f"[{label}] Screenshot salvo: {ss}")
        interactive = await page.evaluate("""() =>
            Array.from(document.querySelectorAll('textarea, input, [contenteditable]'))
                .map(e => ({tag: e.tagName, id: e.id, cls: e.className.substring(0,60),
                            placeholder: e.placeholder || '', visible: e.offsetParent !== null}))
        """)
        log.info(f"[{label}] Elementos interativos na página: {interactive}")
        raise RuntimeError(f"Campo de input do {label} não encontrado.")

    # ── Anexa arquivo e CONFIRMA antes de colar o prompt ────────────────────
    if attach_file and attach_file.exists():
        confirmed = await _attach_and_verify(page, service, attach_file, label, svc)
        if not confirmed:
            log.error(f"[{label}] Arquivo NÃO confirmado na interface após todas as tentativas. Abortando.")
            notify("AASP Monitor ❌", f"{label}: falha ao anexar .txt. Tente novamente.")
            return ""

    # Cola o prompt (só chega aqui se o arquivo foi confirmado ou não havia arquivo)
    log.info(f"[{label}] Colando prompt ({len(prompt_text)} chars)...")
    _copy_to_clipboard(prompt_text)
    await input_el.click()
    await asyncio.sleep(0.4)
    await page.keyboard.press(f"{_MOD}+a")
    await asyncio.sleep(0.1)
    await page.keyboard.press(f"{_MOD}+v")
    await asyncio.sleep(1.0)

    content_check = ""
    try:
        content_check = await input_el.inner_text()
    except Exception:
        pass

    if len(content_check.strip()) < 10:
        log.warning(f"[{label}] Clipboard falhou. Tentando JS...")
        await page.evaluate(
            """(text) => {
                const sels = ['div[contenteditable="true"]', 'textarea', '#prompt-textarea',
                              '.ql-editor', '[data-testid="composer-input"]'];
                for (const s of sels) {
                    const el = document.querySelector(s);
                    if (el) {
                        el.focus();
                        if (el.tagName === 'TEXTAREA') { el.value = text; }
                        else {
                            document.execCommand('selectAll', false, null);
                            document.execCommand('insertText', false, text);
                        }
                        el.dispatchEvent(new Event('input', { bubbles: true }));
                        break;
                    }
                }
            }""",
            prompt_text,
        )
        await asyncio.sleep(1.0)

    # Envia
    sent = False
    for sel in svc["send"]:
        try:
            btn = page.locator(sel).last
            if await btn.count() and await btn.is_enabled():
                await btn.click()
                sent = True
                log.info(f"[{label}] Mensagem enviada via botão.")
                break
        except Exception:
            continue

    if not sent:
        await input_el.press("Enter")
        log.info(f"[{label}] Mensagem enviada via Enter.")

    log.info(f"[{label}] Aguardando resposta (máx. 12 min)...")
    # Monitora abas extras durante a espera
    page.context.on("page", lambda p: asyncio.ensure_future(_close_extra_pages(page.context, page, service)))
    response = await _wait_response(page, service, prompt_text)

    # Valida que a resposta não é texto de overlay/popup/banner da UI
    overlay_markers = [
        "configurações de cookies", "utilizamos cookies", "aceitar todos os cookies",
        "rejeitar todos os cookies", "personalizar configurações", "cookie settings",
        "we use cookies", "accept all cookies",
        "chats anônimos não são salvos", "anonymous chats are not saved",
        "quer ser notificado quando claude responder",
        "claude fable 5 está indisponível",
        "não recebi o arquivo", "pode anexá-lo aqui",
    ]
    resp_lower = response.lower()
    if any(m in resp_lower for m in overlay_markers) or len(response.strip()) < 100:
        log.warning(f"[{label}] Resposta parece ser overlay/popup — descartando e tentando novamente...")
        await _dismiss_overlays(page, service)
        await asyncio.sleep(3)
        response = await _wait_response(page, service, prompt_text, timeout=600)

    return response

async def _wait_response(page: Page, service: str, prompt_text: str = "", timeout: int = 720) -> str:
    svc = AI_SERVICES[service]
    label = svc["label"]
    start = datetime.now()
    prev = ""
    stable = 0
    last_progress_log = 0.0
    last_overlay_check = 0.0
    js = _resp_js_for(service, prompt_text)

    await asyncio.sleep(6)

    while True:
        elapsed = (datetime.now() - start).total_seconds()
        if elapsed >= timeout:
            break

        await asyncio.sleep(4)

        # Fecha overlays/propagandas periodicamente (a cada 60s)
        if elapsed - last_overlay_check >= 60:
            await _dismiss_overlays(page, service)
            await _close_extra_pages(page.context, page, service)
            last_overlay_check = elapsed

        try:
            current = await page.evaluate(js)
            current = (current or "").strip()
        except Exception:
            current = ""

        if not current:
            if elapsed - last_progress_log >= 30:
                log.info(f"[{label}] Aguardando início da resposta... ({int(elapsed)}s)")
                last_progress_log = elapsed
            continue

        still_streaming = False
        for stop_sel in svc["stop"]:
            try:
                btn = page.locator(stop_sel).first
                if await btn.count() and await btn.is_visible():
                    still_streaming = True
                    break
            except Exception:
                pass

        if still_streaming:
            if elapsed - last_progress_log >= 30:
                log.info(f"[{label}] IA ainda escrevendo... ({len(current)} chars, {int(elapsed)}s decorridos)")
                last_progress_log = elapsed
            stable = 0
            prev = current
            continue

        if current == prev and len(current) > 100:
            stable += 1
            if stable >= 3:
                log.info(f"[{label}] Resposta completa recebida ({len(current)} chars, {int(elapsed)}s).")
                return current
        else:
            stable = 0
            prev = current

    log.warning(f"[{label}] Timeout após {timeout}s — usando texto coletado ({len(prev)} chars).")
    return prev

# ─── Download do artefato gerado pela IA ─────────────────────────────────────
async def try_download_artifact(page: Page, service: str, save_dir: Path) -> Optional[Path]:
    """Aguarda e baixa o artefato .docx gerado pela IA.
    Espera até 5 minutos pelo botão de download antes de desistir."""
    download_sels = {
        "claude": [
            # Botão "Baixar" no card de arquivo dentro do chat (PT-BR)
            'button:has-text("Baixar")',
            # Ícone de download (↓) no header do painel de artefato
            'button[aria-label="Download"]',
            'button[aria-label="Baixar"]',
            'button[aria-label*="Download"]',
            'button[aria-label*="Baixar"]',
            'button[aria-label*="download"]',
            '[data-testid*="download"]',
            '[data-testid*="baixar"]',
            'button[title*="Download"]',
            'button[title*="Baixar"]',
            'button[title*="download"]',
        ],
        "chatgpt": [
            # Link de download de arquivo gerado (aparece como card na resposta)
            'a[href*="oaiusercontent"]',
            'a[href*="files.openai"]',
            'a[download]',
            # Botão de download no card de arquivo
            'button[aria-label="Download file"]',
            'button[aria-label*="Download"]',
            '[data-testid="download-file-button"]',
            '[data-testid*="download"]',
            # Ícone/link genérico de download dentro da mensagem
            '[class*="file"] a[href]',
            '[class*="attachment"] a[href]',
        ],
        "gemini": [
            'button[aria-label*="Download"]',
            'button[aria-label*="download"]',
        ],
        "deepseek": [
            'button[aria-label*="Download"]',
            'a[download]',
        ],
    }

    sels = download_sels.get(service, [])

    # Aguarda o botão de download aparecer (o Claude pode demorar para gerar o arquivo)
    log.info(f"[{service}] Aguardando botão de download do artefato (máx. 5 min)...")
    wait_start = datetime.now()
    found_sel = None
    while (datetime.now() - wait_start).total_seconds() < 300:
        for sel in sels:
            try:
                btn = page.locator(sel).last
                if await btn.count() and await btn.is_visible():
                    found_sel = sel
                    break
            except Exception:
                pass
        if found_sel:
            break
        # Fecha overlays que possam ter aparecido
        await _dismiss_overlays(page, service)
        elapsed = int((datetime.now() - wait_start).total_seconds())
        if elapsed % 30 == 0:
            log.info(f"[{service}] Aguardando artefato... ({elapsed}s)")
        await asyncio.sleep(5)

    if not found_sel:
        log.warning(f"[{service}] Botão de download não apareceu após 5 min.")
    else:
        # Clica e baixa
        try:
            btn = page.locator(found_sel).last
            log.info(f"[{service}] Artefato encontrado via '{found_sel}' — baixando...")
            async with page.expect_download(timeout=60_000) as dl_info:
                await btn.click()
            dl = await dl_info.value
            suggested = dl.suggested_filename or f"AASP_analise_{service}.docx"
            dest = save_dir / suggested
            await dl.save_as(str(dest))
            log.info(f"[{service}] Artefato salvo: {dest}")
            return dest
        except Exception as e:
            log.warning(f"[{service}] Download falhou: {e}")

    # Fallback: busca via JS qualquer link/botão que aponte para arquivo .docx/.doc
    log.info("Tentando localizar link de download via JavaScript...")
    try:
        # Encontra o href de qualquer link que pareça ser download de arquivo Office
        file_url = await page.evaluate("""() => {
            const links = Array.from(document.querySelectorAll('a[href]'));
            const fileLink = links.find(a => {
                const h = (a.href || '').toLowerCase();
                return h.includes('.docx') || h.includes('.doc') ||
                       h.includes('download') || h.includes('oaiusercontent') ||
                       h.includes('files.openai') || a.hasAttribute('download');
            });
            return fileLink ? fileLink.href : null;
        }""")
        if file_url:
            log.info(f"Link de arquivo encontrado via JS: {file_url[:80]}...")
            async with page.expect_download(timeout=30_000) as dl_info:
                await page.evaluate(f"""() => {{
                    const links = Array.from(document.querySelectorAll('a[href]'));
                    const fileLink = links.find(a => a.href === '{file_url}');
                    if (fileLink) fileLink.click();
                }}""")
            dl = await dl_info.value
            suggested = dl.suggested_filename or f"AASP_analise_{service}.docx"
            dest = save_dir / suggested
            await dl.save_as(str(dest))
            log.info(f"Artefato salvo via JS: {dest}")
            return dest
    except Exception as e:
        log.debug(f"Fallback JS falhou: {e}")

    # Tira screenshot e dump do DOM para diagnóstico
    try:
        await page.screenshot(path=str(BASE_DIR / f"debug_{service}_download.png"), full_page=True)
        dom_dump = await page.evaluate("""() => {
            // Coleta todos os links, botões e elementos com data-* que possam ser download
            const items = [];
            document.querySelectorAll('a, button, [role="button"], [data-url], [data-href]').forEach(el => {
                const text = (el.innerText || el.textContent || '').trim().substring(0, 60);
                const href = el.href || el.getAttribute('data-url') || el.getAttribute('data-href') || '';
                const cls  = el.className || '';
                const tag  = el.tagName;
                if (text || href) items.push({tag, text, href: href.substring(0,80), cls: cls.substring(0,60)});
            });
            return items.slice(-30); // últimos 30 elementos interativos
        }""")
        log.info(f"[{service}] Elementos interativos encontrados:")
        for item in dom_dump:
            log.info(f"  {item['tag']} | text='{item['text']}' | href='{item['href']}' | cls='{item['cls'][:40]}'")
    except Exception as e:
        log.debug(f"Screenshot/dump falhou: {e}")

    log.info("Nenhum artefato para download encontrado — usarei geração local.")
    return None

# ─── Geração do DOCX (com suporte a markdown) ────────────────────────────────
_BLUE  = RGBColor(0x2E, 0x74, 0xB5)  # azul do cabeçalho de seção
_GRAY  = RGBColor(0x59, 0x59, 0x59)  # cinza da linha de data
_LGRAY = RGBColor(0xA0, 0xA0, 0xA0)  # cinza claro do rodapé

def _add_run(para, text: str, bold=False, italic=False, size=11.0, color=None):
    r = para.add_run(text)
    r.font.name  = "Tahoma"
    r.font.size  = Pt(size)
    r.bold       = bold
    r.italic     = italic
    if color is not None:
        r.font.color.rgb = color
    return r

def _set_para_fmt(p, size=11.0, space_before=0, space_after=4, align=None):
    f = p.paragraph_format
    f.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    f.line_spacing  = 1.5
    f.space_after   = Pt(space_after)
    f.space_before  = Pt(space_before)
    if align:
        p.alignment = align

def _add_para(doc: Document, text="", bold=False, italic=False,
              size=11.0, align=None, space_before=0, space_after=4, color=None):
    p = doc.add_paragraph()
    if text:
        _add_run(p, text, bold=bold, italic=italic, size=size, color=color)
    _set_para_fmt(p, size=size, space_before=space_before,
                  space_after=space_after, align=align)
    return p

def _add_markdown_para(doc: Document, text: str, size=11.0,
                       space_before=0, space_after=4):
    """Adiciona parágrafo interpretando **negrito** e *itálico* inline."""
    p = doc.add_paragraph()
    _set_para_fmt(p, size=size, space_before=space_before, space_after=space_after)
    # Tokeniza **bold**, *italic*, ***bold+italic***
    pattern = re.compile(r'(\*{1,3})(.*?)\1')
    last = 0
    for m in pattern.finditer(text):
        if m.start() > last:
            _add_run(p, text[last:m.start()], size=size)
        stars = len(m.group(1))
        _add_run(p, m.group(2),
                 bold=stars in (2, 3),
                 italic=stars in (1, 3),
                 size=size)
        last = m.end()
    if last < len(text):
        _add_run(p, text[last:], size=size)
    return p

# Nomes de seção que recebem cor azul (igual ao documento de referência ChatGPT)
_BLUE_SECTIONS = re.compile(
    r'^(Dados do Processo|Resumo(?:\s+da\s+Decis[aã]o)?|'
    r'Cliente de Rog[eé]rio|Providências e Prazos|'
    r'Análise|PROVIDÊNCIAS|RESUMO DA DECISÃO|DADOS DO PROCESSO)$',
    re.I
)

def _render_response(doc: Document, response: str):
    """Converte texto de resposta (markdown ou estruturado) em parágrafos formatados."""
    lines = response.split("\n")
    i = 0
    while i < len(lines):
        raw  = lines[i]
        s    = raw.strip()
        # Remove marcação markdown de negrito ao redor de nomes de seção
        s_clean = re.sub(r'^\*{1,2}(.+?)\*{1,2}$', r'\1', s).rstrip(':').strip()
        i   += 1

        if not s:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            continue

        # ── Separadores visuais ──────────────────────────────────────────────
        if re.match(r'^[-─═━]{3,}$', s):
            # Linha horizontal
            from docx.oxml.ns import qn
            from docx.oxml    import OxmlElement
            p = doc.add_paragraph()
            pPr = p._p.get_or_add_pPr()
            pBdr = OxmlElement('w:pBdr')
            bottom = OxmlElement('w:bottom')
            bottom.set(qn('w:val'),   'single')
            bottom.set(qn('w:sz'),    '4')
            bottom.set(qn('w:space'), '1')
            bottom.set(qn('w:color'), 'AAAAAA')
            pBdr.append(bottom)
            pPr.append(pBdr)
            p.paragraph_format.space_after  = Pt(6)
            p.paragraph_format.space_before = Pt(6)
            continue

        # ── Cabeçalho de publicação: "PUBLICAÇÃO N" ─────────────────────────
        if re.match(r'^PUBLICA[ÇC][ÃA]O\s+\d+', s, re.I):
            _add_para(doc, s.upper(), size=13, space_before=14, space_after=4)
            continue

        # ── Markdown h1: "# Texto" → equivale a cabeçalho de publicação ─────
        h1 = re.match(r'^#\s+(.*)', s)
        if h1:
            txt = h1.group(1)
            if re.match(r'PUBLICA[ÇC][ÃA]O\s+\d+', txt, re.I):
                _add_para(doc, txt.upper(), size=13, space_before=14, space_after=4)
            else:
                _add_para(doc, txt, size=13, space_before=14, space_after=4)
            continue

        # ── Markdown h2 / h3: seção azul ────────────────────────────────────
        h2 = re.match(r'^#{2,3}\s+(.*)', s)
        if h2:
            txt = re.sub(r':$', '', h2.group(1).strip())
            _add_para(doc, txt, size=11, space_before=8, space_after=2, color=_BLUE)
            continue

        # ── Seções nomeadas (com ou sem markdown de negrito) ─────────────────
        if _BLUE_SECTIONS.match(s_clean):
            _add_para(doc, s_clean, size=11, space_before=8, space_after=2, color=_BLUE)
            continue

        # ── Listas numeradas "N. Título" (cabeçalhos de providência) ────────
        numbered_title = re.match(r'^(\d+)\.\s+(.+)', s)
        if numbered_title and len(numbered_title.group(2)) < 80:
            p = doc.add_paragraph()
            _set_para_fmt(p, space_before=4, space_after=1)
            _add_run(p, numbered_title.group(1) + ". " + numbered_title.group(2), size=11)
            continue

        # ── Listas com marcador "- item" ─────────────────────────────────────
        bullet = re.match(r'^[-•]\s+(.*)', s)
        if bullet:
            p = doc.add_paragraph()
            _set_para_fmt(p, space_before=1, space_after=2)
            p.paragraph_format.left_indent = Pt(18)
            _add_run(p, "• " + bullet.group(1), size=11)
            continue

        # ── Observações / alertas ────────────────────────────────────────────
        if s.startswith("⚠") or s.startswith("→") or s.startswith("▶"):
            _add_para(doc, s, size=11, space_before=4, space_after=2, color=_GRAY)
            continue

        # ── Linha comum (com possível negrito inline **texto**) ───────────────
        _add_markdown_para(doc, s, size=11, space_before=0, space_after=3)

def generate_docx(pubs: List[Dict], response: str, run_type: str,
                  today: date, service: str = "claude") -> Path:
    doc = Document()

    for sec in doc.sections:
        sec.top_margin    = Cm(2.54)
        sec.bottom_margin = Cm(2.54)
        sec.left_margin   = Cm(2.54)
        sec.right_margin  = Cm(2.54)

    label    = "Manhã — Análise Completa" if run_type == "morning" else "Tarde — Análise Complementar"
    ai_label = AI_SERVICES.get(service, {}).get("label", service)

    # Cabeçalho: "PUBLICAÇÕES AASP" — Tahoma Bold 14pt azul
    title = doc.add_paragraph()
    _add_run(title, "PUBLICAÇÕES AASP", bold=True, size=14, color=_BLUE)
    title.paragraph_format.space_after = Pt(0)
    title.paragraph_format.space_before = Pt(0)

    # Linha de datas — Tahoma 9pt cinza
    date_line = doc.add_paragraph()
    avail_fmt = today.strftime("%d/%m/%Y")
    avail_wd  = wday(today)
    _add_run(date_line,
             f"Data de disponibilização: {avail_fmt} ({avail_wd})   |   "
             f"Análise: {label}   |   IA: {ai_label}",
             size=9, color=_GRAY)
    date_line.paragraph_format.space_after  = Pt(12)
    date_line.paragraph_format.space_before = Pt(0)

    if not response.strip():
        _add_para(doc, "Nenhuma publicação encontrada ou resposta vazia. "
                       "Verifique o log para detalhes.")
    else:
        _render_response(doc, response)

    footer = doc.add_paragraph()
    _add_run(footer,
             f"Documento gerado automaticamente a partir das publicações AASP de "
             f"{today.strftime('%d/%m/%Y')} via {ai_label} em "
             f"{datetime.now().strftime('%d/%m/%Y às %H:%M')}.",
             size=8, color=_LGRAY)
    footer.paragraph_format.space_before = Pt(12)

    ts   = datetime.now().strftime("%Y-%m-%d_%H-%M")
    path = OUTPUT_DIR / f"AASP_{ts}.docx"
    doc.save(str(path))
    log.info(f"Relatório salvo: {path}")
    return path

# ─── Notificações (macOS e Windows) ───────────────────────────────────────────
def notify(title: str, msg: str) -> None:
    try:
        if sys.platform == "win32":
            try:
                from winotify import Notification, audio
                toast = Notification(app_id="AASP Monitor", title=title, msg=msg)
                toast.set_audio(audio.Default, loop=False)
                toast.show()
            except Exception:
                pass
        else:
            subprocess.run(
                ["osascript", "-e",
                 f'display notification "{msg}" with title "{title}" sound name "default"'],
                check=False,
            )
    except Exception:
        pass

def _is_truly_logged_in(cookies: list, service: str, url: str) -> bool:
    """Verifica se o login foi realmente concluído, por serviço."""
    cookie_names = {c["name"] for c in cookies}
    if service == "chatgpt":
        # Exige o token de sessão do next-auth — só aparece após login completo
        return "__Secure-next-auth.session-token" in cookie_names
    elif service == "gemini":
        # Exige cookies de sessão Google autenticada
        has_google_session = any("SAPISID" in n or "SID" in n for n in cookie_names)
        return has_google_session and "accounts.google" not in url
    elif service == "deepseek":
        # Cookie de sessão autenticada do DeepSeek
        has_session = any("token" in n.lower() or "session" in n.lower() or "user" in n.lower()
                          for n in cookie_names)
        return has_session and "login" not in url
    elif service == "claude":
        # Claude usa sessionKey
        return "sessionKey" in cookie_names or "CH_SESSION" in cookie_names
    return False

async def init_ai_service(service: str) -> None:
    svc   = AI_SERVICES[service]
    label = svc["label"]
    print(f"\n=== Setup: Sessão {label} ===")
    print(f"Abrindo browser em {svc['url']}...")
    print(f"⚠  Faça o login completo (e-mail + senha) e depois FECHE A JANELA DO BROWSER.")
    print(f"   A sessão será salva automaticamente quando você fechar o browser.")

    async with async_playwright() as pw:
        ctx  = await ai_ctx(pw, service)
        page = await ctx.new_page()
        await page.goto(svc["url"], wait_until="domcontentloaded", timeout=30_000)
        print(f"Browser aberto em {svc['url']}.")
        print(f"Aguardando você fechar o browser (máx. 10 minutos)...")

        # Aguarda o browser ser fechado pelo usuário (evento de fechamento da página)
        try:
            await page.wait_for_event("close", timeout=600_000)  # 10 min
        except Exception:
            pass

        # Salva a sessão e fecha o contexto
        await ctx.close()

    # Verifica se o login foi bem-sucedido lendo os cookies salvos no disco
    import sqlite3
    cookie_db = SESSIONS_DIR / service / "Default" / "Cookies"
    success   = False
    if cookie_db.exists():
        try:
            conn  = sqlite3.connect(str(cookie_db))
            names = {r[0] for r in conn.execute("SELECT name FROM cookies").fetchall()}
            conn.close()
            success = _is_truly_logged_in(
                [{"name": n} for n in names], service, ""
            )
        except Exception:
            pass

    if success:
        print(f"✅ Sessão {label} confirmada e salva com sucesso!")
    else:
        print(f"⚠  Sessão {label} salva, mas não foi possível confirmar o login.")
        print(f"   Se você completou o login corretamente, tente executar uma análise para verificar.")
    print(f"Configuração do {label} concluída.")

def _sb_request(method: str, url: str, key: str,
                 body=None, data: bytes = None, content_type: str = "application/json"):
    """Faz uma requisição HTTP à API REST do Supabase usando apenas urllib."""
    headers = {
        "apikey": key,
        "Authorization": f"Bearer {key}",
        "Content-Type": content_type,
    }
    if method in ("POST", "PUT", "PATCH") and body is not None and data is None:
        data = json.dumps(body).encode()
        headers["Prefer"] = "return=representation"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    with urllib.request.urlopen(req, timeout=30, context=_ssl_ctx()) as r:
        return json.loads(r.read()) if r.length != 0 else {}


def build_baseline_structured(pubs_raw: List[Dict]) -> dict:
    """JSON mínimo construído a partir dos dados brutos da API AASP.
    Garante que processo_cnj e tipo_ato sejam sempre preenchidos,
    independentemente de a captura do JSON via IA funcionar ou não."""
    publicacoes = []
    for i, pub in enumerate(pubs_raw, 1):
        publicacoes.append({
            "numero":          i,
            "processo_cnj":    pub.get("processo") or None,
            "tipo_ato":        pub.get("titulo") or None,
            "cliente_rogerio": None,
            "polo_cliente":    None,
            "parte_adversa":   None,
            "resumo":          (pub.get("text") or "")[:300].strip() or None,
            "sem_providencia": True,
            "providencias":    [],
        })
    return {"publicacoes": publicacoes}


def send_to_supabase(cfg: dict, docx_path: Path, structured: dict,
                     run_type: str, avail_date: date, pub_date: date,
                     pubs_raw: List[Dict], case_map: Optional[Dict] = None) -> None:
    """Faz upload do .docx e insere os dados estruturados no Supabase (via REST puro)."""
    sb_url = cfg.get("supabase_url", "").rstrip("/")
    key    = cfg.get("supabase_service_role_key", "")
    if not sb_url or not key:
        log.warning("Credenciais Supabase não configuradas — envio ignorado.")
        return
    try:
        # 1. Upload do .docx para o Storage
        storage_path = f"{avail_date.isoformat()}_{run_type}_{docx_path.name}"
        with open(docx_path, "rb") as f:
            docx_bytes = f.read()
        _sb_request(
            "POST",
            f"{sb_url}/storage/v1/object/publication-reports/{storage_path}",
            key, data=docx_bytes,
            content_type="application/vnd.openxmlformats-officedocument"
                         ".wordprocessingml.document",
        )
        file_url = f"{sb_url}/storage/v1/object/public/publication-reports/{storage_path}"

        # 2. Inserir publication_report
        report_res = _sb_request(
            "POST", f"{sb_url}/rest/v1/publication_reports", key,
            body={
                "period":     run_type,
                "avail_date": avail_date.isoformat(),
                "pub_date":   pub_date.isoformat(),
                "file_url":   file_url,
                "total_pubs": len(pubs_raw),
            },
        )
        report_id = report_res[0]["id"] if isinstance(report_res, list) else report_res["id"]

        # 3. Inserir cada publicação estruturada
        for pub in structured.get("publicacoes", []):
            cnj = pub.get("processo_cnj") or ""
            if not cnj and pub.get("numero"):
                idx = pub["numero"] - 1
                if 0 <= idx < len(pubs_raw):
                    cnj = pubs_raw[idx].get("processo", "")
            _sb_request(
                "POST", f"{sb_url}/rest/v1/publications", key,
                body={
                    "report_id":       report_id,
                    "numero":          pub.get("numero"),
                    "processo_cnj":    cnj or None,
                    "tipo_ato":        pub.get("tipo_ato"),
                    "cliente_rogerio": pub.get("cliente_rogerio"),
                    "polo_cliente":    pub.get("polo_cliente"),
                    "parte_adversa":   pub.get("parte_adversa"),
                    "resumo":          pub.get("resumo"),
                    "providencias":    pub.get("providencias", []),
                    "sem_providencia": pub.get("sem_providencia", False),
                    "status":          "pendente",
                    "case_id":         (case_map or {}).get(cnj or "", {}).get("case_id"),
                },
            )
        log.info(f"Supabase: relatório e "
                 f"{len(structured.get('publicacoes', []))} "
                 f"publicação(ões) enviada(s) com sucesso.")
    except Exception as e:
        log.warning(f"Envio ao Supabase falhou (relatório local preservado): {e}")


# ─── Execução principal ───────────────────────────────────────────────────────
async def run(run_type: str, service: str = "claude",
              target_date: Optional[date] = None) -> None:
    if service not in AI_SERVICES:
        log.error(f"Serviço de IA desconhecido: {service}. Use: {list(AI_SERVICES.keys())}")
        sys.exit(1)

    cleanup_old_txts()  # remove .txt mais antigos que o prazo configurado

    today      = date.today()
    avail_date = target_date if target_date else today
    pub_date   = next_biz(avail_date)
    ai_label   = AI_SERVICES[service]["label"]

    log.info(f"=== AASP Monitor {today.isoformat()} — IA: {ai_label} ===")
    cfg = load_config()

    # ── 1. Coletar publicações via API AASP ───────────────────────────────────
    try:
        pubs = fetch_publications(cfg["chave_aasp"], avail_date)
    except Exception as e:
        log.error(f"Falha na API AASP: {e}")
        notify("AASP Monitor ❌", f"Erro ao consultar API AASP: {e}")
        sys.exit(1)

    print(f"PUBS_TOTAL:{len(pubs)}")

    if not pubs:
        log.info("Nenhuma publicação nova.")
        generate_docx([], "Nenhuma publicação nova encontrada neste período.", run_type, avail_date, service)
        notify("AASP Monitor", f"Sem publicações novas — {run_type}")
        return

    # Salva IDs das publicações desta execução (usado pelo modo complement).
    # Usa avail_date (não today) para que análises retroativas tenham seu
    # próprio registro separado do dia corrente.
    already = load_processed(avail_date)
    save_processed(avail_date, already | {p["id"] for p in pubs})

    if run_type == "complement":
        if not already:
            log.info("Nenhuma execução anterior registrada para esta data — enviando todas as publicações.")
        else:
            new_pubs = [p for p in pubs if p["id"] not in already]
            log.info(f"Publicações já analisadas hoje: {len(already)} IDs | Novas: {len(new_pubs)}")
            if not new_pubs:
                log.info("Nenhuma publicação nova desde o último relatório.")
                notify("AASP Monitor", "Nenhuma publicação nova desde o último relatório.")
                print("PUBS_TOTAL:0")
                return
            pubs = new_pubs
            print(f"PUBS_TOTAL:{len(pubs)}")
            log.info(f"Análise complementar: {len(pubs)} publicação(ões) nova(s).")

    # ── 2b. Enriquecer com dados do SaaS (identificação de clientes por CNJ) ──
    cnj_numbers = [p.get("processo", "") for p in pubs if p.get("processo")]
    case_map = lookup_cases_from_supabase(cnj_numbers)

    # ── 3. Enviar para IA ─────────────────────────────────────────────────────
    txt_path = save_pubs_txt(pubs, avail_date, pub_date, run_type, case_map=case_map)
    log.info(f"Publicações salvas em: {txt_path}")

    # Claude: envia arquivo como anexo → gera artefato .docx
    # Demais serviços: embute o texto no próprio prompt (evita restrições de upload)
    if service == "claude":
        prompt = get_prompt(service)
        attach_file_arg: Optional[Path] = txt_path
        log.info("Modo: artefato (Claude) — arquivo será anexado")
    else:
        prompt = get_prompt(service, txt_path)
        attach_file_arg = None
        log.info("Modo: texto embutido no prompt (sem anexo de arquivo)")

    # Baseline sempre preenchido com dados da API AASP (CNJ, título, resumo inicial).
    # Substituído pelo JSON da IA se a captura via browser funcionar.
    structured = build_baseline_structured(pubs)

    async with async_playwright() as pw:
        ctx = await ai_ctx(pw, service)
        page = await ctx.new_page()
        try:
            logged_in = await ai_is_logged_in(page, service)
            if not logged_in:
                log.error(f"Sessão {ai_label} expirada. Configure em Configurações → Serviços de IA.")
                notify("AASP Monitor ❌", f"Sessão {ai_label} expirada. Reconfigure em Configurações.")
                sys.exit(f"❌ Sessão {ai_label} expirada.")

            await ai_new_conversation(page, service)
            response = await ai_send_and_receive(page, service, prompt, attach_file=attach_file_arg)

            # Claude: tenta baixar o artefato .docx gerado
            downloaded = None
            if service == "claude":
                downloaded = await try_download_artifact(page, service, OUTPUT_DIR)

            # Segunda mensagem → JSON estruturado para envio ao Supabase
            # Usa detecção por estabilidade de texto (não por botão de stop,
            # que permanece visível durante tool calls do Claude).
            if response:
                log.info(f"[{ai_label}] Solicitando estruturação em JSON...")
                svc_      = AI_SERVICES[service]
                input_el  = None
                for sel in svc_["input"]:
                    try:
                        el = page.locator(sel).first
                        if await el.count():
                            input_el = el
                            break
                    except Exception:
                        continue
                if input_el:
                    _resp_sels = json.dumps(svc_["response"])

                    async def _count_msgs():
                        try:
                            return await page.evaluate(f"""() => {{
                                const sels = {_resp_sels};
                                for (const sel of sels) {{
                                    const els = document.querySelectorAll(sel);
                                    if (els.length > 0) return els.length;
                                }}
                                return 0;
                            }}""")
                        except Exception:
                            return 0

                    async def _last_msg_text():
                        try:
                            return await page.evaluate(f"""() => {{
                                const sels = {_resp_sels};
                                for (const sel of sels) {{
                                    const els = document.querySelectorAll(sel);
                                    if (els.length > 0) {{
                                        const texts = Array.from(els)
                                            .map(e => (e.innerText || '').trim())
                                            .filter(t => t.length > 30);
                                        if (texts.length > 0) return texts[texts.length - 1];
                                    }}
                                }}
                                return '';
                            }}""")
                        except Exception:
                            return ""

                    msg_count_before = await _count_msgs()
                    await _send_text_message(page, service, input_el, PROMPT_JSON)
                    log.info(f"[{ai_label}] Aguardando JSON (estabilidade, máx. 4 min)...")
                    await asyncio.sleep(8)

                    json_text    = ""
                    last_seen    = ""
                    stable_ticks = 0
                    for _ in range(75):  # 75 x 4s = 5 min
                        await asyncio.sleep(4)
                        if await _count_msgs() <= msg_count_before:
                            continue  # nova mensagem ainda não apareceu
                        current = await _last_msg_text()
                        if not current:
                            continue
                        if current == last_seen:
                            stable_ticks += 1
                            if stable_ticks >= 3:  # estável por ≥12s → verifica se é JSON válido
                                test = parse_json_response(current)
                                if test.get("publicacoes"):
                                    json_text = current
                                    break
                                else:
                                    # Texto estável mas não é JSON válido — pode ser a análise
                                    # capturada antes do JSON aparecer. Aguarda mais.
                                    log.warning(f"[{ai_label}] Texto estável mas não é JSON válido — aguardando...")
                                    stable_ticks = 0
                                    last_seen = ""
                        else:
                            stable_ticks = 0
                            last_seen    = current

                    ai_structured = parse_json_response(json_text)
                    if ai_structured.get("publicacoes"):
                        # Preenche processo_cnj ausente com dado da API AASP
                        for ai_pub in ai_structured["publicacoes"]:
                            if not ai_pub.get("processo_cnj"):
                                idx = (ai_pub.get("numero") or 1) - 1
                                if 0 <= idx < len(pubs):
                                    ai_pub["processo_cnj"] = pubs[idx].get("processo") or None
                        structured = ai_structured
                        log.info(f"[{ai_label}] JSON da IA aceito: "
                                 f"{len(structured['publicacoes'])} publicação(ões).")
                    else:
                        log.info(f"[{ai_label}] JSON da IA vazio — usando baseline da API AASP.")
            log.info(f"Supabase: {len(structured.get('publicacoes', []))} pub(s) prontas para envio.")
        finally:
            await ctx.close()

    # ── 4. Usar artefato (Claude) ou gerar DOCX localmente ───────────────────
    # Aborta se a IA não retornou resposta (ex: falha no anexo do arquivo)
    if not response and not (service == "claude" and downloaded and downloaded.exists()):
        log.error("Resposta vazia da IA — análise abortada sem gerar relatório.")
        notify("AASP Monitor ❌", f"{ai_label}: análise não concluída (resposta vazia).")
        return

    ts         = datetime.now().strftime("%Y-%m-%d_%H-%M")
    final_path = OUTPUT_DIR / f"AASP_{ts}.docx"

    if service == "claude" and downloaded and downloaded.exists():
        downloaded.rename(final_path)
        path = final_path
        log.info(f"Relatório final (artefato Claude): {path}")
    else:
        if service == "claude":
            log.info("Artefato não encontrado — gerando DOCX a partir do texto capturado...")
        path = generate_docx(pubs, response, run_type, avail_date, service)

    # ── 5. Atualizar estado ────────────────────────────────────────────────────
    # Marca que esta análise foi executada (usado pelo catch-up)
    (BASE_DIR / f"ran_{avail_date}_{run_type}").touch()

    send_to_supabase(cfg, path, structured, run_type, avail_date, pub_date, pubs, case_map)

    # Modo SaaS: remove arquivo local após envio (usuário baixa pelo SaaS)
    if SAAS_MODE and path.exists():
        path.unlink()
        try:
            path.parent.rmdir()
        except Exception:
            pass
        log.info("Arquivo local removido (modo SaaS — baixe pelo SaaS em Relatórios).")

    if not SAAS_MODE:
        notify("AASP Monitor ✅", f"{len(pubs)} publicação(ões) — {path.name}")
    print(f"\n✅ Relatório gerado: {path}\n")


# ─── Catch-up: executa análise perdida ao ligar o computador ─────────────────
async def catchup() -> None:
    """Chamado pelo LaunchAgent de inicialização. Verifica se alguma análise
    agendada foi perdida (Mac estava desligado no horário) e a executa."""
    now    = datetime.now()
    today  = date.today()
    agents = Path.home() / "Library" / "LaunchAgents"

    cfg = load_config()
    service = cfg.get("ai_service", "claude")

    # Suporta tanto o nome antigo (morning/afternoon) quanto o atual (daily)
    morning_plist   = (agents / "com.aasp.monitor.morning.plist"
                       if (agents / "com.aasp.monitor.morning.plist").exists()
                       else agents / "com.aasp.monitor.daily.plist")
    afternoon_plist = agents / "com.aasp.monitor.afternoon.plist"

    morning_ran   = (BASE_DIR / f"ran_{today}_morning").exists()
    afternoon_ran = (BASE_DIR / f"ran_{today}_afternoon").exists()

    # Horário já passou das 07:30 e análise matutina não rodou hoje?
    past_morning   = now.hour > 7 or (now.hour == 7 and now.minute >= 30)
    # Horário já passou das 16:00 e análise vespertina não rodou hoje?
    past_afternoon = now.hour >= 16

    ran_anything = False

    if morning_plist.exists() and past_morning and not morning_ran:
        log.info("Catch-up: computador ligado após 07:30 — executando análise matutina.")
        notify("AASP Monitor", "Executando análise matutina atrasada...")
        await run("morning", service)
        ran_anything = True

    if afternoon_plist.exists() and past_afternoon and not afternoon_ran:
        log.info("Catch-up: computador ligado após 16:00 — executando análise vespertina.")
        notify("AASP Monitor", "Executando análise vespertina atrasada...")
        await run("afternoon", service)
        ran_anything = True

    if not ran_anything:
        log.info("Catch-up: nenhuma análise pendente.")

# ─── Entrypoint ──────────────────────────────────────────────────────────────
if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        print(__doc__)
        sys.exit(0)

    cmd = args[0]

    if cmd == "--init-claude":
        asyncio.run(init_ai_service("claude"))
    elif cmd == "--init-chatgpt":
        asyncio.run(init_ai_service("chatgpt"))
    elif cmd == "--init-gemini":
        asyncio.run(init_ai_service("gemini"))
    elif cmd == "--init-deepseek":
        asyncio.run(init_ai_service("deepseek"))
    elif cmd == "--catchup":
        asyncio.run(catchup())
    elif cmd in ("morning", "afternoon", "complement"):
        service     = "claude"
        target_date = None
        remaining   = args[1:]
        # --ai <service>
        if "--ai" in remaining:
            idx = remaining.index("--ai")
            if idx + 1 < len(remaining):
                service = remaining[idx + 1]
        else:
            ai_eq = next((a for a in remaining if a.startswith("--ai=")), None)
            if ai_eq:
                service = ai_eq.split("=", 1)[1]
            else:
                try:
                    cfg_ai = load_config().get("ai_service", "claude")
                    if cfg_ai in AI_SERVICES:
                        service = cfg_ai
                except Exception:
                    pass
        # --date YYYY-MM-DD
        if "--date" in remaining:
            idx = remaining.index("--date")
            if idx + 1 < len(remaining):
                try:
                    target_date = date.fromisoformat(remaining[idx + 1])
                    log.info(f"Data retroativa solicitada: {target_date.isoformat()}")
                except ValueError:
                    log.warning(f"Data inválida ignorada: {remaining[idx + 1]}")
        asyncio.run(run(cmd, service, target_date))
    else:
        print(f"Argumento inválido: {cmd}")
        sys.exit(1)

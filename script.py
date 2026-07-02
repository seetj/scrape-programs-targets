#!/usr/bin/env python3
"""
Hi Rasmus - Full Program Scraper

Scrapes active clients, their programs, and the editable program detail tabs:
Treatment, Instructions, Targets, and Data Recording.

Credentials are read from environment variables by default:
  HIRASMUS_EMAIL
  HIRASMUS_PASSWORD

Install:
  pip install playwright openpyxl
  playwright install chromium

Run:
  python hirasmus_full_program_scraper.py

Outputs:
  outputs/hirasmus_full_programs.json
  outputs/hirasmus_full_programs_flat.csv
  outputs/hirasmus_full_programs.xlsx  (if openpyxl is installed)
"""

from __future__ import annotations

import csv
import datetime as dt
import getpass
import json
import os
import re
import sys
import time
from pathlib import Path
from typing import Any

from playwright.sync_api import Page, sync_playwright


BASE_URL = "https://app.hirasmus.com"
SCRIPT_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = SCRIPT_DIR
EXCEL_OUTPUT_DIR = SCRIPT_DIR / "output_files"


def cli_option(name: str) -> str:
    prefix = f"--{name}="
    bare = f"--{name}"
    for index, arg in enumerate(sys.argv[1:]):
        if arg.startswith(prefix):
            return arg[len(prefix):].strip()
        if arg == bare and index + 2 <= len(sys.argv[1:]):
            return sys.argv[index + 2].strip()
    return ""


def setting(name: str, cli_name: str | None = None) -> str:
    return cli_option(cli_name or name.lower().replace("_", "-")) or os.getenv(name, "").strip()


def output_stem(base: str) -> str:
    suffix = setting("HIRASMUS_OUTPUT_SUFFIX", "output-suffix")
    if not suffix:
        start_client = setting("HIRASMUS_START_CLIENT", "start-client")
        if start_client:
            suffix = f"from_{start_client}"
    if not suffix:
        start_index = setting("HIRASMUS_START_INDEX", "start-index")
        end_index = setting("HIRASMUS_END_INDEX", "end-index")
        if start_index:
            suffix = f"from_index_{start_index}"
            if end_index:
                suffix += f"_to_index_{end_index}"
        elif end_index:
            suffix = f"through_index_{end_index}"
    if not suffix:
        return base
    safe_suffix = re.sub(r"[^A-Za-z0-9_.-]+", "_", suffix).strip("_")
    return f"{base}_{safe_suffix}" if safe_suffix else base


OUTPUT_BASE = output_stem("hirasmus_full_programs")
OUTPUT_TARGETS_BASE = output_stem("hirasmus_targets")
OUTPUT_JSON = OUTPUT_DIR / f"{OUTPUT_BASE}.json"
OUTPUT_CSV = OUTPUT_DIR / f"{OUTPUT_BASE}_flat.csv"
OUTPUT_TARGETS_CSV = OUTPUT_DIR / f"{OUTPUT_TARGETS_BASE}_flat.csv"
OUTPUT_TARGET_DATA_CSV = OUTPUT_DIR / f"{OUTPUT_TARGETS_BASE}_data_flat.csv"
OUTPUT_XLSX = EXCEL_OUTPUT_DIR / f"{OUTPUT_BASE}.xlsx"
DEBUG_LOG = OUTPUT_DIR / f"{OUTPUT_BASE}_debug.jsonl"
DEBUG_SCREENSHOT_DIR = OUTPUT_DIR / "debug_screenshots"

TAB_NAMES = ["Treatment", "Instructions", "Targets", "Data Recording"]


JS_GET_PINIA_STATE = """
() => {
  const allEls = document.querySelectorAll('*');
  let vueEl = null;
  for (const el of allEls) {
    if (Object.keys(el).includes('__vue_app__')) { vueEl = el; break; }
  }
  if (!vueEl) return null;
  const pinia = vueEl.__vue_app__.config.globalProperties.$pinia;
  if (!pinia) return null;
  const state = pinia.state.value;
  const asArray = (value) => {
    if (Array.isArray(value)) return value;
    if (value && typeof value === 'object') return Object.values(value);
    return [];
  };
  const clientCandidates = [
    state.clients && state.clients.managedClients,
    state.clients && state.clients.clients,
    state.clients && state.clients.items,
    state.auth && state.auth.managedClients,
    state.auth && state.auth.clients,
    pinia._s && pinia._s.get('clients') && pinia._s.get('clients').managedClients,
    pinia._s && pinia._s.get('clients') && pinia._s.get('clients').clients,
    pinia._s && pinia._s.get('auth') && pinia._s.get('auth').managedClients,
    pinia._s && pinia._s.get('auth') && pinia._s.get('auth').clients,
  ];
  const clients = clientCandidates
    .map(asArray)
    .find((items) => items.some((item) => item && item.type === 'client')) || [];
  return {
    clients,
    storeKeys: Object.keys(state),
    currentClientId: state.auth && state.auth.currentClient
      ? state.auth.currentClient.id : null,
    currentClientName: state.auth && state.auth.currentClient
      ? state.auth.currentClient.clientName || state.auth.currentClient.name || null
      : null,
  };
}
"""


JS_GET_PROGRAMS = """
() => {
  const allEls = document.querySelectorAll('*');
  let vueEl = null;
  for (const el of allEls) {
    if (Object.keys(el).includes('__vue_app__')) { vueEl = el; break; }
  }
  if (!vueEl) return { programs: [], currentClientId: null, isLoading: false };
  const pinia = vueEl.__vue_app__.config.globalProperties.$pinia;
  const state = pinia.state.value;
  const asArray = (value) => {
    if (Array.isArray(value)) return value;
    if (value && typeof value === 'object') return Object.values(value);
    return [];
  };
  const looksLikeProgram = (item) => (
    item &&
    typeof item === 'object' &&
    item.id &&
    (
      Object.prototype.hasOwnProperty.call(item, 'programName') ||
      Object.prototype.hasOwnProperty.call(item, 'parentFolder') ||
      item.type === 'folder'
    )
  );
  const collectProgramLists = (root, path = '', depth = 0, found = []) => {
    if (!root || depth > 4) return found;
    if (Array.isArray(root)) {
      if (root.some(looksLikeProgram)) found.push({ path, items: root });
      return found;
    }
    if (typeof root === 'object') {
      const values = Object.values(root);
      if (values.some(looksLikeProgram)) found.push({ path, items: values });
      for (const [key, value] of Object.entries(root)) {
        collectProgramLists(value, path ? `${path}.${key}` : key, depth + 1, found);
      }
    }
    return found;
  };
  const currentClient = state.auth.currentClient;
  const programCandidates = [
    { path: 'state.programs.programs', items: asArray(state.programs && state.programs.programs) },
    ...collectProgramLists(state.programs, 'state.programs'),
    ...collectProgramLists(state, 'state'),
  ];
  const bestPrograms = programCandidates.find((candidate) =>
    candidate.items && candidate.items.some(looksLikeProgram)
  ) || { path: null, items: [] };
  return {
    isLoading: state.programs ? !!state.programs.isLoadingPrograms : false,
    programs: bestPrograms.items.filter(looksLikeProgram),
    programsPath: bestPrograms.path,
    currentClientId: currentClient && typeof currentClient === 'object'
      ? currentClient.id
      : currentClient,
  };
}
"""


JS_SCRAPE_CURRENT_TAB = """
() => {
  const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    const st = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none';
  };
  const controls = [...document.querySelectorAll('input, textarea, select, [role="textbox"], [role="combobox"]')]
    .filter(visible)
    .map((el) => ({
      tag: el.tagName.toLowerCase(),
      role: el.getAttribute('role') || '',
      aria_label: el.getAttribute('aria-label') || '',
      placeholder: el.getAttribute('placeholder') || '',
      value: el.value || el.getAttribute('aria-valuetext') || clean(el.textContent),
      text: clean(el.textContent),
    }));
  const headings = [...document.querySelectorAll('h1,h2,h3,h4,h5,h6')]
    .filter(visible)
    .map((el) => clean(el.textContent))
    .filter(Boolean);
  const paragraphs = [...document.querySelectorAll('main p, [role="tabpanel"] p')]
    .filter(visible)
    .map((el) => clean(el.textContent))
    .filter(Boolean);
  const tables = [...document.querySelectorAll('table')]
    .filter(visible)
    .map((table) => [...table.querySelectorAll('tr')]
      .map((tr) => [...tr.children].map((td) => clean(td.textContent))));
  const toggles = [...document.querySelectorAll('input[type="checkbox"], input[type="radio"], [role="checkbox"], [role="switch"]')]
    .filter(visible)
    .map((el) => {
      let label = el.getAttribute('aria-label') || '';
      if (!label && el.id) {
        const safeId = window.CSS && CSS.escape ? CSS.escape(el.id) : el.id;
        label = clean(document.querySelector(`label[for="${safeId}"]`)?.textContent || '');
      }
      if (!label) label = clean(el.closest('label')?.textContent || el.parentElement?.textContent || '');
      return {
        label,
        checked: Boolean(el.checked) || el.getAttribute('aria-checked') === 'true',
        role: el.getAttribute('role') || el.type || el.tagName.toLowerCase(),
      };
    });
  const visible_text = [...document.querySelectorAll('main *')]
    .filter(visible)
    .map((el) => clean(el.textContent))
    .filter((text) => text && text.length < 500)
    .filter((text, index, arr) => arr.indexOf(text) === index)
    .slice(0, 250);
  return { headings, controls, paragraphs, tables, toggles, visible_text };
}
"""


JS_SCRAPE_TARGET_SETTINGS = """
() => {
  const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    const st = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none';
  };
  const wanted = [
    'Prompt level template',
    'Measurement',
    'Mastery Workflow',
  ];
  const iconWords = new Set([
    'cancel',
    'preview',
    'tune',
    'arrow_drop_down',
    'keyboard_arrow_down',
    'settings',
  ]);
  const stripNoise = (text, label) => clean(
    text
      .replace(label, '')
      .split(/\\s+/)
      .filter((part) => !iconWords.has(part))
      .join(' ')
  );
  const fields = {};

  for (const label of wanted) {
    const labelNode = [...document.querySelectorAll('*')]
      .filter(visible)
      .find((el) => clean(el.textContent) === label);
    if (!labelNode) {
      fields[label] = '';
      continue;
    }

    const field =
      labelNode.closest('.q-field') ||
      labelNode.closest('[class*="q-field"]') ||
      labelNode.parentElement;
    let value = '';
    if (field) {
      const native = field.querySelector('.q-field__native, input, textarea, [role="combobox"]');
      if (native) value = native.value || clean(native.textContent);
      if (!value) value = stripNoise(clean(field.textContent), label);
    }
    fields[label] = value;
  }

  const targetSettingsRoot = [...document.querySelectorAll('*')]
    .filter(visible)
    .find((el) => clean(el.textContent).toUpperCase() === 'TARGET-SPECIFIC SETTINGS');

  return {
    prompt_level_template: fields['Prompt level template'] || '',
    measurement: fields.Measurement || '',
    mastery_workflow: fields['Mastery Workflow'] || '',
    heading_found: Boolean(targetSettingsRoot),
    raw_fields: fields,
  };
}
"""


JS_SCRAPE_CURRENT_PROGRAM_STATE = """
(programId) => {
  const allEls = document.querySelectorAll('*');
  let vueEl = null;
  for (const el of allEls) {
    if (Object.keys(el).includes('__vue_app__')) { vueEl = el; break; }
  }
  if (!vueEl) return { error: 'Vue app root not found' };
  const pinia = vueEl.__vue_app__.config.globalProperties.$pinia;
  const state = pinia.state.value;
  const seen = new Set();
  const looksLikeTarget = (value) => (
    value &&
    typeof value === 'object' &&
    (
      Object.prototype.hasOwnProperty.call(value, 'targetName') ||
      Object.prototype.hasOwnProperty.call(value, 'targetLabel') ||
      Object.prototype.hasOwnProperty.call(value, 'targetType') ||
      Object.prototype.hasOwnProperty.call(value, 'sd') ||
      Object.prototype.hasOwnProperty.call(value, 'stimulus') ||
      Object.prototype.hasOwnProperty.call(value, 'promptLevelTemplate') ||
      Object.prototype.hasOwnProperty.call(value, 'masteryWorkflow')
    )
  );
  const collectTargetLists = (root, path = '', depth = 0, found = []) => {
    if (!root || depth > 7 || seen.has(root)) return found;
    if (typeof root === 'object') seen.add(root);
    if (Array.isArray(root)) {
      if (root.some(looksLikeTarget)) found.push({ path, items: root });
      for (let i = 0; i < Math.min(root.length, 200); i += 1) {
        collectTargetLists(root[i], `${path}[${i}]`, depth + 1, found);
      }
      return found;
    }
    if (typeof root === 'object') {
      const entries = Object.entries(root);
      const values = entries.map(([, value]) => value);
      if (values.some(looksLikeTarget)) found.push({ path, items: values });
      for (const [key, value] of entries) {
        collectTargetLists(value, path ? `${path}.${key}` : key, depth + 1, found);
      }
    }
    return found;
  };
  const asArray = (value) => {
    if (Array.isArray(value)) return value;
    if (value && typeof value === 'object') return Object.values(value);
    return [];
  };
  const programLists = [
    asArray(state.programs && state.programs.programs),
    ...Object.values(state).map(asArray),
  ];
  let currentProgram = null;
  for (const list of programLists) {
    currentProgram = list.find((item) => item && item.id === programId);
    if (currentProgram) break;
  }
  const targetLists = [
    ...collectTargetLists(currentProgram, 'currentProgram'),
    ...collectTargetLists(state.programs, 'state.programs'),
  ];
  return {
    programKeys: currentProgram ? Object.keys(currentProgram).sort() : [],
    currentProgram,
    targetLists: targetLists.map((entry) => ({
      path: entry.path,
      count: entry.items.length,
      items: entry.items.filter(looksLikeTarget).slice(0, 200),
    })).filter((entry) => entry.items.length),
  };
}
"""


JS_VISIBLE_TARGET_ROWS = """
() => {
  const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    const st = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none';
  };
  const cards = [...document.querySelectorAll('[data-draggable="true"]')]
    .filter((card) => visible(card) && card.querySelector('[data-e2e="input-title-target"]'));
  return cards.map((card, index) => {
    const labelInput = card.querySelector('[data-e2e="input-title-target"], input[placeholder="Target label..."]');
    const typeButton = card.querySelector('[data-e2e="dropdown-target-type"]');
    const statusButton = card.querySelector('[data-e2e="dropdown-target-status"]');
    const text = clean(card.textContent);
    const dateMatch = text.match(/\\b\\d{1,2}\\/\\d{1,2}\\/\\d{4}\\b/);
    return {
      index,
      label: labelInput ? (labelInput.value || clean(labelInput.textContent)) : '',
      date: dateMatch ? dateMatch[0] : '',
      target_type: typeButton ? clean(typeButton.textContent).replace(/target\\s*/i, '').trim() : '',
      status: statusButton ? clean(statusButton.textContent) : '',
      text_preview: text.slice(0, 240),
    };
  });
}
"""

JS_SCRAPE_TARGET_DATA_TABLE = """
() => {
  const iconWords = /\\b(arrow_upward|arrow_downward|arrow_drop_down|arrow_drop_up|sort|expand_more|expand_less|unfold_more)\\b/g;
  const clean = (s) => (s || '').replace(/\\s+/g, ' ').replace(iconWords, '').trim();
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    const st = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none';
  };
  const tables = [...document.querySelectorAll('table')].filter(visible);
  if (!tables.length) return { headers: [], rows: [], average_row: null, pagination: '' };
  const table = tables[tables.length - 1];
  const allRows = [...table.querySelectorAll('tr')].filter(visible);
  const headerRow = allRows[0];
  const headers = headerRow
    ? [...headerRow.querySelectorAll('th, td')].map((el) => clean(el.textContent))
    : [];
  let average_row = null;
  const dataRows = [];
  for (let i = 1; i < allRows.length; i++) {
    const cells = [...allRows[i].querySelectorAll('td, th')].map((el) => clean(el.textContent));
    const rowText = cells.join(' ').toLowerCase();
    if (rowText.includes('average')) {
      average_row = cells;
    } else if (cells.some((c) => c)) {
      dataRows.push(cells);
    }
  }
  const paginationEl = document.querySelector('[class*="q-table__bottom"], [class*="pagination"]');
  const pagination = paginationEl ? clean(paginationEl.textContent) : '';
  return { headers, rows: dataRows, average_row, pagination };
}
"""

JS_EDITOR_STATUS = """
(expectedName) => {
  const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    const st = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none';
  };
  const headings = [...document.querySelectorAll('h1,h2,h3,h4,h5,h6')]
    .filter(visible)
    .map((el) => clean(el.textContent))
    .filter(Boolean);
  const titleText = headings[0] || '';
  const bodyText = clean(document.querySelector('main')?.textContent || document.body.textContent || '');
  const visibleControls = [...document.querySelectorAll('input, textarea, select, [role="combobox"]')]
    .filter(visible)
    .map((el) => ({
      label: el.getAttribute('aria-label') || el.getAttribute('placeholder') || '',
      value: el.value || clean(el.textContent),
    }));
  const tabCount = [...document.querySelectorAll('[role="tab"]')].filter(visible).length;
  const hasExpectedName = expectedName ? bodyText.includes(expectedName) : true;
  const hasMeaningfulControl = visibleControls.some((control) =>
    control.value && control.value !== 'Loading...'
  );
  return {
    headings,
    titleText,
    bodyPreview: bodyText.slice(0, 300),
    tabCount,
    hasExpectedName,
    hasMeaningfulControl,
    isLoading: /(^|\\s)Loading\\.\\.\\./i.test(bodyText) || /^Loading\\.\\.\\./i.test(titleText),
    ready: !/(^|\\s)Loading\\.\\.\\./i.test(bodyText)
      && !/^Loading\\.\\.\\./i.test(titleText)
      && (hasExpectedName || hasMeaningfulControl || tabCount > 0),
  };
}
"""


def env_or_prompt(name: str, prompt: str, secret: bool = False) -> str:
    value = os.getenv(name)
    if value:
        return value
    if secret:
        return getpass.getpass(prompt)
    return input(prompt)


def debug_event(event: str, **payload: Any) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    record = {
        "ts": dt.datetime.now(dt.timezone.utc).isoformat(),
        "event": event,
        **payload,
    }
    with DEBUG_LOG.open("a", encoding="utf-8") as f:
        f.write(json.dumps(record, ensure_ascii=False, default=str) + "\n")


def safe_name(value: str) -> str:
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", value).strip("_")[:120] or "item"


def debug_screenshot(page: Page, label: str, program_id: str | None = None) -> str | None:
    DEBUG_SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    name_parts = [stamp]
    if program_id:
        name_parts.append(safe_name(program_id))
    name_parts.append(safe_name(label))
    path = DEBUG_SCREENSHOT_DIR / ("__".join(name_parts) + ".png")
    try:
        page.screenshot(path=str(path), full_page=True)
        return str(path)
    except Exception as e:
        debug_event("screenshot_failed", label=label, program_id=program_id, error=str(e))
        return None


def attach_debug_listeners(page: Page) -> None:
    """Capture browser-side clues without dumping response bodies or credentials."""
    def on_console(message):
        if message.type in ("error", "warning"):
            debug_event(
                "console",
                level=message.type,
                text=message.text,
                url=page.url,
            )

    def on_page_error(error):
        debug_event("page_error", error=str(error), url=page.url)

    def on_request_failed(request):
        failure = request.failure or {}
        debug_event(
            "request_failed",
            method=request.method,
            url=request.url,
            failure=failure,
            page_url=page.url,
        )

    page.on("console", on_console)
    page.on("pageerror", on_page_error)
    page.on("requestfailed", on_request_failed)


def wait_for_pinia_state(page: Page, timeout: int = 30) -> dict[str, Any]:
    deadline = time.time() + timeout
    last_result = None
    while time.time() < deadline:
        try:
            last_result = page.evaluate(JS_GET_PINIA_STATE)
            if last_result and isinstance(last_result.get("clients"), list):
                return last_result
        except Exception:
            pass
        time.sleep(0.5)
    raise RuntimeError(f"Timed out waiting for Pinia state. Last result: {last_result}")


def wait_for_clients_loaded(page: Page, timeout: int = 30) -> dict[str, Any]:
    deadline = time.time() + timeout
    last_result = None
    while time.time() < deadline:
        last_result = wait_for_pinia_state(page, timeout=5)
        clients = last_result.get("clients") or []
        if any(c.get("type") == "client" for c in clients if isinstance(c, dict)):
            return last_result
        time.sleep(0.5)
    raise RuntimeError("Timed out waiting for clients.")


def wait_for_programs_loaded(page: Page, expected_client_id: str, timeout: int = 30) -> list[dict[str, Any]]:
    deadline = time.time() + timeout
    last_result = None
    while time.time() < deadline:
        result = page.evaluate(JS_GET_PROGRAMS)
        last_result = result
        if (
            result
            and result.get("currentClientId") == expected_client_id
            and (not result.get("isLoading") or result.get("programs"))
        ):
            return result.get("programs") or []
        time.sleep(0.5)
    if last_result:
        print(
            "     Timed out waiting for programs: "
            f"currentClientId={last_result.get('currentClientId')}, "
            f"isLoading={last_result.get('isLoading')}, "
            f"programCount={len(last_result.get('programs') or [])}"
        )
    result = page.evaluate(JS_GET_PROGRAMS)
    return result.get("programs") if result else []


def login(page: Page, email: str, password: str) -> None:
    print("Navigating to Hi Rasmus...")
    page.goto(BASE_URL)
    page.wait_for_load_state("networkidle", timeout=30_000)
    if "/login" not in page.url:
        print("Already logged in or login was not required.")
        return
    page.fill('input[type="email"]', email)
    page.fill('input[type="password"]', password)
    page.click('button[type="submit"]')
    page.wait_for_url(lambda url: "/login" not in url, timeout=30_000)
    print("Logged in.")


def click_first_available(page: Page, selectors: list[str], timeout: int = 1500) -> str | None:
    for selector in selectors:
        try:
            page.locator(selector).first.click(timeout=timeout)
            return selector
        except Exception:
            continue
    return None


def click_client_option(page: Page, client_name: str) -> None:
    escaped_name = re.escape(client_name)
    search_selectors = [
        '[role="listbox"] input',
        ".v-menu--active input",
        ".q-menu input",
        ".multiselect input",
        'input[role="combobox"]',
        'input[type="text"]',
        "input",
    ]
    search_box = None
    for selector in search_selectors:
        locator = page.locator(selector).last
        try:
            if locator.is_visible(timeout=1000):
                search_box = locator
                break
        except Exception:
            continue
    if search_box:
        search_box.fill(client_name, timeout=3000)
    else:
        page.keyboard.type(client_name, delay=20)
    time.sleep(1)

    option_locators = [
        page.get_by_role("option", name=re.compile(escaped_name, re.I)),
        page.get_by_role("listitem").filter(has_text=re.compile(escaped_name, re.I)),
        page.locator('[role="listbox"]').get_by_text(client_name, exact=False),
        page.locator(".v-menu--active").get_by_text(client_name, exact=False),
        page.locator(".q-menu").get_by_text(client_name, exact=False),
        page.get_by_text(client_name, exact=False),
    ]
    last_error = None
    for locator in option_locators:
        try:
            locator.last.click(timeout=10_000)
            return
        except Exception as e:
            last_error = e
    raise RuntimeError(f"Could not click client '{client_name}' in dropdown: {last_error}")


def select_client_in_ui(page: Page, client: dict[str, Any]) -> None:
    client_id = client["id"]
    client_name = client.get("clientName", client_id)
    page.goto(f"{BASE_URL}/#/")
    state = wait_for_pinia_state(page, timeout=30)
    current_name = state.get("currentClientName")

    open_selectors = []
    if current_name:
        open_selectors.extend([
            f"text={current_name}",
            f'button:has-text("{current_name}")',
            f'[role="button"]:has-text("{current_name}")',
        ])
    open_selectors.extend([
        '[role="combobox"]',
        '[aria-haspopup="listbox"]',
        ".v-select",
        ".q-select",
        ".multiselect",
        'button:has-text("Client")',
        '[role="button"]:has-text("Client")',
        "text=Select Client",
        "text=Select client",
    ])

    opened_by = click_first_available(page, open_selectors)
    if not opened_by:
        raise RuntimeError("Could not find/open the client dropdown in the UI.")
    click_client_option(page, client_name)

    deadline = time.time() + 30
    while time.time() < deadline:
        state = wait_for_pinia_state(page, timeout=5)
        if state.get("currentClientId") == client_id:
            return
        time.sleep(0.5)
    raise RuntimeError(f"Selected '{client_name}', but currentClientId did not update.")


def build_folder_paths(programs: list[dict[str, Any]]) -> dict[str, str]:
    by_id = {p.get("id"): p for p in programs if p.get("id")}
    cache: dict[str, str] = {}

    def folder_path_for(program: dict[str, Any]) -> str:
        parent_id = program.get("parentFolder")
        if not parent_id:
            return ""
        if parent_id in cache:
            return cache[parent_id]
        parent = by_id.get(parent_id)
        if not parent:
            cache[parent_id] = parent_id
            return parent_id
        parent_name = parent.get("programName") or parent.get("name") or parent_id
        grand = folder_path_for(parent)
        cache[parent_id] = f"{grand} > {parent_name}" if grand else parent_name
        return cache[parent_id]

    return {p.get("id"): folder_path_for(p) for p in programs if p.get("id")}


def get_all_clients(page: Page) -> list[dict[str, Any]]:
    state = wait_for_clients_loaded(page)
    clients = [c for c in state["clients"] if c.get("type") == "client"]
    print(f"Found {len(clients)} clients.")
    return clients


def click_tab(page: Page, tab_name: str) -> bool:
    try:
        page.get_by_role("tab", name=tab_name, exact=True).click(timeout=5000)
        page.wait_for_timeout(500)
        return True
    except Exception:
        return False


def target_settings_visible(page: Page) -> bool:
    try:
        return page.get_by_text("Target-specific settings", exact=False).is_visible(timeout=1000)
    except Exception:
        return False


def wait_for_target_settings_values(page: Page, program_id: str, target_index: int, timeout: int = 8) -> dict[str, Any]:
    deadline = time.time() + timeout
    last_settings: dict[str, Any] = {}
    while time.time() < deadline:
        try:
            last_settings = page.evaluate(JS_SCRAPE_TARGET_SETTINGS)
            if (
                last_settings.get("prompt_level_template")
                or last_settings.get("measurement")
                or last_settings.get("mastery_workflow")
            ):
                return last_settings
        except Exception as e:
            last_settings = {"error": str(e)}
        time.sleep(0.4)

    debug_event(
        "target_settings_values_missing",
        program_id=program_id,
        target_index=target_index,
        url=page.url,
        settings=last_settings,
        screenshot=debug_screenshot(page, f"target_{target_index}_settings_values_missing", program_id),
    )
    return last_settings

def scrape_target_data_panel(page: Page, program_id: str, target_index: int) -> dict[str, Any]:
    """Scrape the session data table from the 'View target data' panel."""
    try:
        result = page.evaluate(JS_SCRAPE_TARGET_DATA_TABLE)
        if not result.get("headers"):
            debug_event("target_data_table_empty", program_id=program_id, target_index=target_index, url=page.url)
        return result
    except Exception as e:
        debug_event("target_data_table_error", program_id=program_id, target_index=target_index, error=str(e), url=page.url)
        return {"error": str(e), "headers": [], "rows": [], "average_row": None, "pagination": ""}
    
def scrape_visible_target_details(page: Page, program_id: str) -> list[dict[str, Any]]:
    """Open each target row's data panel and scrape its target-specific settings."""
    targets: list[dict[str, Any]] = []
    if not click_tab(page, "Targets"):
        debug_event("targets_tab_missing", program_id=program_id, url=page.url)
        return targets

    target_rows = page.evaluate(JS_VISIBLE_TARGET_ROWS)
    debug_event(
        "targets_visible_rows",
        program_id=program_id,
        url=page.url,
        count=len(target_rows),
        rows=target_rows,
    )

    target_cards = page.locator('[data-draggable="true"]').filter(
        has=page.locator('[data-e2e="input-title-target"]')
    )
    count = target_cards.count()
    for index in range(count):
        row_info = target_rows[index] if index < len(target_rows) else {"index": index}
        label = row_info.get("label", "")
        try:
            card = target_cards.nth(index)
            card.scroll_into_view_if_needed(timeout=5000)
            options = card.locator('[data-e2e="button-target-options"]').first
            options.click(timeout=5000)
            page.wait_for_timeout(250)
            visible_menu_items = page.locator(".q-menu:visible .q-item")
            menu_text = []
            try:
                menu_text = visible_menu_items.all_inner_texts(timeout=1500)
            except Exception:
                menu_text = []
            debug_event(
                "target_menu_visible_items",
                program_id=program_id,
                target_index=index,
                target_label=label,
                menu_text=menu_text,
            )
            target_settings_item = page.locator('.q-menu:visible [data-e2e="list-item-settings-target"]')
            if target_settings_item.count() < 1:
                target_settings_item = page.locator(".q-menu:visible .q-item").filter(has_text="Target Settings")
            if target_settings_item.count() < 1:
                debug_event(
                    "target_menu_missing_settings",
                    program_id=program_id,
                    target_index=index,
                    target_label=label,
                    menu_screenshot=debug_screenshot(page, f"target_{index}_menu_missing_settings", program_id),
                )
                raise RuntimeError("Target options menu did not show 'Target Settings'")
            target_settings_item.last.click(timeout=5000)
            page.wait_for_timeout(750)
            if not target_settings_visible(page):
                # The menu can occasionally only select the chart panel first; click the card once more.
                card.click(timeout=5000)
                page.wait_for_timeout(750)

            snapshot = page.evaluate(JS_SCRAPE_CURRENT_TAB)
            target_settings = wait_for_target_settings_values(page, program_id, index)
            controls = control_value_map(snapshot)
            snapshot["target_label"] = label
            snapshot["target_date"] = row_info.get("date", "")
            snapshot["target_type"] = row_info.get("target_type", "")
            snapshot["target_status"] = row_info.get("status", "")
            snapshot["target_visible_index"] = index
            snapshot["target_settings_visible"] = target_settings_visible(page)
            snapshot["target_settings"] = target_settings

            view_data_result = {}
            try:
                card = target_cards.nth(index)
                card.scroll_into_view_if_needed(timeout=5000)
                options = card.locator('[data-e2e="button-target-options"]').first
                options.click(timeout=5000)
                page.wait_for_timeout(250)
                view_data_item = page.locator('.q-menu:visible [data-e2e="list-item-data-target"]')
                if view_data_item.count() < 1:
                    view_data_item = page.locator(".q-menu:visible .q-item").filter(
                        has_text=re.compile(r"view target data", re.I)
                    )
                if view_data_item.count() < 1:
                    debug_event("target_data_menu_item_missing", program_id=program_id, target_index=index, target_label=label)
                    raise RuntimeError("'View target data' item not found in menu")
                view_data_item.last.click(timeout=5000)
                page.wait_for_timeout(2000)
                view_data_result = scrape_target_data_panel(page, program_id, index)
                debug_event(
                    "target_data_scraped",
                    program_id=program_id,
                    target_index=index,
                    target_label=label,
                    headers=view_data_result.get("headers"),
                    row_count=len(view_data_result.get("rows") or []),
                )
            except Exception as e:
                view_data_result = {"error": str(e)}
                debug_event("target_data_error", program_id=program_id, target_index=index, target_label=label, error=str(e),
                    screenshot=debug_screenshot(page, f"target_{index}_view_data_failed", program_id))
            snapshot["target_data"] = view_data_result

            targets.append(snapshot)
            debug_event(
                "target_detail_scraped",
                program_id=program_id,
                target_index=index,
                target_label=label,
                target_date=row_info.get("date", ""),
                target_type=row_info.get("target_type", ""),
                settings_visible=snapshot["target_settings_visible"],
                target_settings=target_settings,
                control_count=len(snapshot.get("controls") or []),
            )
        except Exception as e:
            screenshot = debug_screenshot(page, f"target_{index}_scrape_failed", program_id)
            targets.append({
                "target_label": label,
                "target_date": row_info.get("date", ""),
                "target_type": row_info.get("target_type", ""),
                "target_status": row_info.get("status", ""),
                "target_visible_index": index,
                "error": str(e),
                "screenshot": screenshot,
            })
            debug_event(
                "target_detail_error",
                program_id=program_id,
                target_index=index,
                target_label=label,
                error=str(e),
                screenshot=screenshot,
            )

    return targets


def wait_for_program_editor_ready(
    page: Page,
    program: dict[str, Any],
    timeout: int = 20,
    attempt: int = 1,
) -> dict[str, Any]:
    """Wait until the edit screen has hydrated past the transient Loading state."""
    expected_name = program.get("programName") or program.get("name") or ""
    program_id = program.get("id")
    deadline = time.time() + timeout
    next_log_at = 0.0
    last_status: dict[str, Any] = {}
    while time.time() < deadline:
        try:
            last_status = page.evaluate(JS_EDITOR_STATUS, expected_name)
            now = time.time()
            if now >= next_log_at:
                debug_event(
                    "editor_wait_status",
                    program_id=program_id,
                    program_name=expected_name,
                    attempt=attempt,
                    url=page.url,
                    status=last_status,
                )
                next_log_at = now + 3
            if last_status.get("ready"):
                debug_event(
                    "editor_ready",
                    program_id=program_id,
                    program_name=expected_name,
                    attempt=attempt,
                    url=page.url,
                    status=last_status,
                )
                return last_status
        except Exception as e:
            last_status = {"error": str(e)}
            debug_event(
                "editor_wait_evaluate_error",
                program_id=program_id,
                program_name=expected_name,
                attempt=attempt,
                url=page.url,
                error=str(e),
            )
        time.sleep(0.5)
    screenshot = debug_screenshot(page, f"editor_timeout_attempt_{attempt}", program_id)
    debug_event(
        "editor_timeout",
        program_id=program_id,
        program_name=expected_name,
        attempt=attempt,
        url=page.url,
        status=last_status,
        screenshot=screenshot,
    )
    raise TimeoutError(f"Program editor did not finish loading. Last status: {last_status}")


def open_program_editor(page: Page, program: dict[str, Any], client_id: str) -> dict[str, Any]:
    """Open a program edit route and recover from the app's occasional Loading hang."""
    program_id = program["id"]
    program_name = program.get("programName") or program.get("name") or ""
    edit_url = f"{BASE_URL}/#/programs/edit/{program_id}"
    last_error: Exception | None = None

    for attempt in range(1, 4):
        try:
            debug_event(
                "editor_open_attempt_start",
                client_id=client_id,
                program_id=program_id,
                program_name=program_name,
                attempt=attempt,
                current_url=page.url,
                edit_url=edit_url,
            )
            if attempt == 1:
                page.goto(edit_url, wait_until="domcontentloaded", timeout=30_000)
            elif attempt == 2:
                print("          Still loading; reloading edit page once...")
                page.reload(wait_until="domcontentloaded", timeout=30_000)
            else:
                print("          Still loading; returning to Programs and retrying edit page...")
                page.goto(f"{BASE_URL}/#/programs", wait_until="domcontentloaded", timeout=30_000)
                wait_for_programs_loaded(page, client_id, timeout=20)
                page.goto(edit_url, wait_until="domcontentloaded", timeout=30_000)

            page.wait_for_timeout(750)
            screenshot = debug_screenshot(page, f"after_navigation_attempt_{attempt}", program_id)
            debug_event(
                "editor_open_attempt_after_navigation",
                client_id=client_id,
                program_id=program_id,
                program_name=program_name,
                attempt=attempt,
                url=page.url,
                title=page.title(),
                screenshot=screenshot,
            )
            return wait_for_program_editor_ready(page, program, timeout=10, attempt=attempt)
        except Exception as e:
            last_error = e
            screenshot = debug_screenshot(page, f"attempt_{attempt}_failed", program_id)
            debug_event(
                "editor_open_attempt_failed",
                client_id=client_id,
                program_id=program_id,
                program_name=program_name,
                attempt=attempt,
                url=page.url,
                error=str(e),
                screenshot=screenshot,
            )

    debug_event(
        "editor_open_failed_all_attempts",
        client_id=client_id,
        program_id=program_id,
        program_name=program_name,
        edit_url=edit_url,
        error=str(last_error),
    )
    raise TimeoutError(f"Could not load program editor for {program_id}: {last_error}")


def scrape_program_detail(page: Page, program: dict[str, Any], client_id: str) -> dict[str, Any]:
    program_id = program["id"]
    editor_status = open_program_editor(page, program, client_id)
    state_detail = page.evaluate(JS_SCRAPE_CURRENT_PROGRAM_STATE, program_id)
    details: dict[str, Any] = {
        "edit_url": f"{BASE_URL}/#/programs/edit/{program_id}",
        "editor_status": editor_status,
        "state_detail": state_detail,
        "tabs": {},
    }
    for tab_name in TAB_NAMES:
        if click_tab(page, tab_name):
            details["tabs"][tab_name] = page.evaluate(JS_SCRAPE_CURRENT_TAB)
            if tab_name == "Targets":
                details["tabs"][tab_name]["visible_target_details"] = scrape_visible_target_details(page, program_id)
        else:
            details["tabs"][tab_name] = {"error": f"Could not open tab {tab_name}"}
    return details


def extract_for_client(
    page: Page,
    client: dict[str, Any],
    output_records: list[dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
    client_id = client["id"]
    client_name = client.get("clientName", client_id)
    print(f"  -> {client_name}")
    debug_event("client_start", client_id=client_id, client_name=client_name)

    select_client_in_ui(page, client)
    page.goto(f"{BASE_URL}/#/programs")
    wait_for_pinia_state(page, timeout=30)
    programs = wait_for_programs_loaded(page, client_id, timeout=30)
    folder_paths = build_folder_paths(programs)

    rows: list[dict[str, Any]] = []
    non_folder_programs = [p for p in programs if p.get("type") != "folder"]
    print(f"     {len(non_folder_programs)} non-folder programs.")
    debug_event(
        "client_programs_loaded",
        client_id=client_id,
        client_name=client_name,
        total_programs=len(programs),
        non_folder_programs=len(non_folder_programs),
        program_ids=[p.get("id") for p in non_folder_programs],
    )

    for index, program in enumerate(non_folder_programs, 1):
        name = program.get("programName") or program.get("name") or program.get("id")
        print(f"       [{index}/{len(non_folder_programs)}] {name}")
        debug_event(
            "program_start",
            client_id=client_id,
            client_name=client_name,
            index=index,
            total=len(non_folder_programs),
            program_id=program.get("id"),
            program_name=name,
            raw_keys=sorted(program.keys()),
        )
        try:
            detail = scrape_program_detail(page, program, client_id)
            debug_event(
                "program_scrape_success",
                client_id=client_id,
                client_name=client_name,
                index=index,
                program_id=program.get("id"),
                program_name=name,
                tabs=list((detail.get("tabs") or {}).keys()),
            )
        except Exception as e:
            detail = {"error": str(e), "tabs": {}}
            print(f"          ERROR: {e}")
            debug_event(
                "program_scrape_error",
                client_id=client_id,
                client_name=client_name,
                index=index,
                program_id=program.get("id"),
                program_name=name,
                error=str(e),
            )
        finally:
            try:
                page.goto(f"{BASE_URL}/#/programs", wait_until="domcontentloaded", timeout=30_000)
                wait_for_programs_loaded(page, client_id, timeout=15)
                debug_event(
                    "returned_to_programs",
                    client_id=client_id,
                    program_id=program.get("id"),
                    url=page.url,
                )
            except Exception as e:
                print(f"          WARN: could not return cleanly to Programs page: {e}")
                debug_event(
                    "return_to_programs_failed",
                    client_id=client_id,
                    program_id=program.get("id"),
                    url=page.url,
                    error=str(e),
                )

        record = {
            "scraped_date": dt.date.today().isoformat(),
            "client_id": client_id,
            "client_name": client_name,
            "folder_path": folder_paths.get(program.get("id"), ""),
            "program": program,
            "detail": detail,
        }
        rows.append(record)
        if output_records is not None:
            output_records.append(record)
            save_outputs(output_records)
            debug_event(
                "incremental_save",
                records=len(output_records),
                client_id=client_id,
                program_id=program.get("id"),
                json_path=str(OUTPUT_JSON.resolve()),
                csv_path=str(OUTPUT_CSV.resolve()),
                xlsx_path=str(OUTPUT_XLSX.resolve()),
            )
        time.sleep(0.2)
    return rows


def control_value_map(tab: dict[str, Any]) -> dict[str, str]:
    result: dict[str, str] = {}
    for control in tab.get("controls") or []:
        key = control.get("aria_label") or control.get("placeholder") or control.get("role") or control.get("tag") or "field"
        value = control.get("value") or control.get("text") or ""
        if value:
            if key in result:
                key = f"{key} {len([k for k in result if k.startswith(key)]) + 1}"
            result[key] = value
    return result


def first_present(mapping: dict[str, Any], keys: list[str]) -> Any:
    for key in keys:
        value = mapping.get(key)
        if value not in (None, ""):
            return value
    return ""


def normalize_json_value(value: Any) -> str:
    if value in (None, ""):
        return ""
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, default=str)
    return str(value)


def normalize_name(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip()).casefold()


def apply_start_client_filter(clients: list[dict[str, Any]]) -> list[dict[str, Any]]:
    start_client = setting("HIRASMUS_START_CLIENT", "start-client")
    start_index_raw = setting("HIRASMUS_START_INDEX", "start-index")
    end_index_raw = setting("HIRASMUS_END_INDEX", "end-index")
    end_index = len(clients)
    if end_index_raw:
        try:
            end_index = int(end_index_raw)
        except ValueError as e:
            raise RuntimeError(f"HIRASMUS_END_INDEX must be a number, got {end_index_raw!r}") from e
        if end_index < 1 or end_index > len(clients):
            raise RuntimeError(
                f"HIRASMUS_END_INDEX={end_index} is outside the active client range 1-{len(clients)}."
            )

    if start_index_raw:
        try:
            start_index = int(start_index_raw)
        except ValueError as e:
            raise RuntimeError(f"HIRASMUS_START_INDEX must be a number, got {start_index_raw!r}") from e
        if start_index < 1 or start_index > len(clients):
            raise RuntimeError(
                f"HIRASMUS_START_INDEX={start_index} is outside the active client range 1-{len(clients)}."
            )
        if start_index > end_index:
            raise RuntimeError(
                f"HIRASMUS_START_INDEX={start_index} cannot be greater than HIRASMUS_END_INDEX={end_index}."
            )
        remaining = clients[start_index - 1:end_index]
        client_name = remaining[0].get("clientName") or remaining[0].get("name") or remaining[0].get("id") or ""
        print(
            f"Client range: active client indices {start_index}-{end_index}, "
            f"starting with '{client_name}' ({len(remaining)} clients)."
        )
        debug_event(
            "resume_start_index_found",
            start_index=start_index,
            matched_client=client_name,
            skipped=start_index - 1,
            remaining=len(remaining),
        )
        return remaining

    if not start_client:
        return clients[:end_index]

    wanted = normalize_name(start_client)
    for index, client in enumerate(clients):
        client_name = client.get("clientName") or client.get("name") or client.get("id") or ""
        normalized_client_name = normalize_name(client_name)
        if normalized_client_name == wanted or wanted in normalized_client_name:
            skipped = index
            remaining = clients[index:end_index]
            print(
                f"Resume mode: starting at '{client_name}' "
                f"({len(remaining)} clients remaining; skipped {skipped})."
            )
            debug_event(
                "resume_start_client_found",
                start_client=start_client,
                matched_client=client_name,
                skipped=skipped,
                remaining=len(remaining),
            )
            return remaining

    available_preview = [
        c.get("clientName") or c.get("name") or c.get("id")
        for c in clients[:25]
    ]
    close_matches = [
        c.get("clientName") or c.get("name") or c.get("id")
        for c in clients
        if any(part and part in normalize_name(c.get("clientName") or c.get("name") or c.get("id")) for part in wanted.split())
    ][:20]
    debug_event(
        "resume_start_client_not_found",
        start_client=start_client,
        available_preview=available_preview,
        close_matches=close_matches,
        active_clients=len(clients),
    )
    raise RuntimeError(
        f"HIRASMUS_START_CLIENT={start_client!r} was not found in the active client list. "
        f"Close matches: {close_matches[:10]}"
    )


def target_rows(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    seen_keys: set[tuple[str, str, str, str]] = set()

    for record in records:
        program = record["program"]
        detail = record.get("detail") or {}
        tabs = detail.get("tabs") or {}
        targets_tab = tabs.get("Targets") or {}
        program_id = program.get("id") or ""
        program_name = program.get("programName") or program.get("name") or ""

        for target in targets_tab.get("visible_target_details") or []:
            controls = control_value_map(target)
            settings = target.get("target_settings") or {}
            label = target.get("target_label") or controls.get("Target label...") or controls.get("Target label") or ""
            row = {
                "source": "target_row",
                "scraped_date": record.get("scraped_date", ""),
                "client_name": record["client_name"],
                "client_id": record["client_id"],
                "folder_path": record["folder_path"],
                "program_id": program_id,
                "program_name": program_name,
                "target_index": target.get("target_visible_index", ""),
                "target_id": "",
                "target_label": label,
                "target_date": target.get("target_date", ""),
                "target_type": target.get("target_type", ""),
                "target_status": target.get("target_status", ""),
                "prompt_level_template": settings.get("prompt_level_template", "") or controls.get("Prompt level template", ""),
                "measurement": settings.get("measurement", "") or controls.get("Measurement", ""),
                "mastery_workflow": settings.get("mastery_workflow", "") or controls.get("Mastery Workflow", ""),
                "settings_visible": target.get("target_settings_visible", ""),
                "data_table_json": json.dumps(target.get("tables") or [], ensure_ascii=False, default=str),
            }
            key = (row["source"], program_id, str(row["target_index"]), row["target_label"])
            seen_keys.add(key)
            rows.append(row)

    return rows

def target_data_rows(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Flatten per-target session data into one row per data point."""
    rows: list[dict[str, Any]] = []
    for record in records:
        program = record["program"]
        detail = record.get("detail") or {}
        tabs = detail.get("tabs") or {}
        targets_tab = tabs.get("Targets") or {}
        program_id = program.get("id") or ""
        program_name = program.get("programName") or program.get("name") or ""

        for target in targets_tab.get("visible_target_details") or []:
            label = target.get("target_label", "")
            target_type = target.get("target_type", "")
            target_status = target.get("target_status", "")
            data = target.get("target_data") or {}
            headers = data.get("headers") or []
            data_rows_list = data.get("rows") or []
            average_row = data.get("average_row")

            base = {
                "scraped_date": record.get("scraped_date", ""),
                "client_name": record["client_name"],
                "client_id": record["client_id"],
                "program_id": program_id,
                "program_name": program_name,
                "target_label": label,
                "target_type": target_type,
                "target_status": target_status,
            }

            if not data_rows_list and not average_row:
                row = dict(base)
                row["row_type"] = "no_data"
                row["data_error"] = data.get("error", "")
                for h in ["Date", "Session", "Trials", "Min Trial Count", "Percent Correct"]:
                    row[h] = ""
                rows.append(row)
                continue

            if average_row and headers:
                avg_row = dict(base)
                avg_row["row_type"] = "average"
                avg_row["data_error"] = ""
                for i, h in enumerate(headers):
                    avg_row[h] = average_row[i] if i < len(average_row) else ""
                rows.append(avg_row)

            for data_row in data_rows_list:
                row = dict(base)
                row["row_type"] = "session"
                row["data_error"] = ""
                for i, h in enumerate(headers):
                    row[h] = data_row[i] if i < len(data_row) else ""
                rows.append(row)

    return rows

def flat_rows(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    rows = []
    for record in records:
        program = record["program"]
        tabs = (record.get("detail") or {}).get("tabs") or {}
        treatment = control_value_map(tabs.get("Treatment") or {})
        target_controls = control_value_map(tabs.get("Targets") or {})
        target_details = (tabs.get("Targets") or {}).get("visible_target_details") or []
        target_labels = [
            item.get("target_label", "")
            for item in target_details
            if item.get("target_label")
        ]
        data_recording = control_value_map(tabs.get("Data Recording") or {})
        instructions = tabs.get("Instructions") or {}
        instruction_text = "\n".join(instructions.get("paragraphs") or [])
        state_detail = (record.get("detail") or {}).get("state_detail") or {}

        rows.append({
            "scraped_date": record.get("scraped_date", ""),
            "client_name": record["client_name"],
            "client_id": record["client_id"],
            "folder_path": record["folder_path"],
            "program_id": program.get("id"),
            "program_name": program.get("programName") or program.get("name"),
            "status": program.get("status"),
            "type": program.get("type"),
            "treatment_area_raw": program.get("treatmentArea"),
            "tags_raw": json.dumps(program.get("tags"), ensure_ascii=False),
            "treatment_area": treatment.get("Treatment Area", ""),
            "measurement": treatment.get("Measurement", target_controls.get("Measurement", "")),
            "mastery_workflow": treatment.get("Mastery Workflow", target_controls.get("Mastery Workflow", "")),
            "objective": treatment.get("Objective", ""),
            "baseline": treatment.get("Baseline", ""),
            "mastery_criteria": treatment.get("Mastery Criteria", ""),
            "notes": treatment.get("Notes", ""),
            "target_label": target_controls.get("Target label...", ""),
            "target_count_visible": len(target_details),
            "target_labels_visible": " | ".join(target_labels),
            "target_prompt_level_template": target_controls.get("Prompt level template", ""),
            "data_recording_prompt_level_template": data_recording.get("Prompt level template", ""),
            "instructions": instruction_text,
            "detail_error": (record.get("detail") or {}).get("error", ""),
        })
    return rows


def save_csv(rows: list[dict[str, Any]], path: Path = OUTPUT_CSV, label: str = "CSV") -> None:
    if not rows:
        return
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()), extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    print(f"Saved {label}: {path.resolve()}")


def write_sheet(wb: Any, title: str, rows: list[dict[str, Any]], widths: dict[str, int]) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    if title in wb.sheetnames:
        ws = wb[title]
    else:
        ws = wb.create_sheet(title)

    headers = list(rows[0].keys()) if rows else []
    ws.append(headers)
    for row in rows:
        ws.append([row.get(h, "") for h in headers])

    header_fill = PatternFill("solid", fgColor="1F4E79")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    for col_idx, header in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = widths.get(header, 22)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def save_xlsx(program_rows: list[dict[str, Any]], target_rows_data: list[dict[str, Any]], target_data: list[dict[str, Any]] | None = None) -> None:
    try:
        from openpyxl import Workbook
    except ImportError:
        print("openpyxl is not installed; skipping XLSX. Run: pip install openpyxl")
        return

    wb = Workbook()
    wb.remove(wb.active)
    program_widths = {
        "client_name": 24,
        "folder_path": 28,
        "program_name": 34,
        "objective": 60,
        "instructions": 90,
        "target_labels_visible": 60,
        "baseline": 40,
        "notes": 40,
    }
    target_widths = {
        "source": 28,
        "client_name": 24,
        "folder_path": 28,
        "program_name": 34,
        "target_label": 42,
        "target_date": 16,
        "target_type": 22,
        "target_status": 18,
        "prompt_level_template": 34,
        "measurement": 24,
        "mastery_workflow": 45,
        "data_table_json": 60,
    }
    if program_rows:
        write_sheet(wb, "Programs", program_rows, program_widths)
    if target_rows_data:
        write_sheet(wb, "Targets", target_rows_data, target_widths)

    target_data_widths = {
        "client_name": 24, "program_name": 34, "target_label": 42,
        "target_type": 22, "target_status": 18, "row_type": 12,
        "Date": 14, "Session": 20, "Trials": 12,
        "Min Trial Count": 16, "Percent Correct": 18,
    }
    if target_data:
        write_sheet(wb, "Target Data", target_data, target_data_widths)

    EXCEL_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_XLSX)
    print(f"Saved XLSX: {OUTPUT_XLSX.resolve()}")


def save_outputs(records: list[dict[str, Any]]) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_JSON.write_text(json.dumps(records, indent=2, ensure_ascii=False, default=str), encoding="utf-8")
    
    print(f"Saved JSON: {OUTPUT_JSON.resolve()}")
    rows = flat_rows(records)
    targets = target_rows(records)
    save_csv(rows, OUTPUT_CSV, "program CSV")
    save_csv(targets, OUTPUT_TARGETS_CSV, "target CSV")
    tdata = target_data_rows(records)                        
    save_csv(tdata, OUTPUT_TARGET_DATA_CSV, "target data CSV") 
    if rows or targets or tdata:
        save_xlsx(rows, targets, tdata)                    

def main() -> None:
    email = env_or_prompt("HIRASMUS_EMAIL", "Hi Rasmus email: ")
    password = env_or_prompt("HIRASMUS_PASSWORD", "Hi Rasmus password: ", secret=True)
    all_records: list[dict[str, Any]] = []
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    DEBUG_LOG.write_text("", encoding="utf-8")
    DEBUG_SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
    debug_event("run_start", base_url=BASE_URL)
    print(f"Writing outputs to: {OUTPUT_DIR.resolve()}")
    print(f"Output base: {OUTPUT_BASE}")
    print(f"Debug log: {DEBUG_LOG.resolve()}")
    print(f"HIRASMUS_START_CLIENT={setting('HIRASMUS_START_CLIENT', 'start-client')!r}")
    print(f"HIRASMUS_START_INDEX={setting('HIRASMUS_START_INDEX', 'start-index')!r}")
    print(f"HIRASMUS_END_INDEX={setting('HIRASMUS_END_INDEX', 'end-index')!r}")

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()
        attach_debug_listeners(page)
        try:
            login(page, email, password)
            page.goto(f"{BASE_URL}/#/programs")
            wait_for_pinia_state(page, timeout=30)
            clients = get_all_clients(page)
            active_clients = [c for c in clients if c.get("status") == "active"]
            active_clients = apply_start_client_filter(active_clients)
            print(f"Processing {len(active_clients)} active clients.")
            debug_event(
                "clients_loaded",
                total_clients=len(clients),
                active_clients=len(active_clients),
                active_client_ids=[c.get("id") for c in active_clients],
            )

            for index, client in enumerate(active_clients, 1):
                print(f"[{index}/{len(active_clients)}]")
                try:
                    extract_for_client(page, client, all_records)
                    save_outputs(all_records)
                except Exception as e:
                    print(f"     ERROR processing client: {e}")
                    debug_event(
                        "client_error",
                        index=index,
                        client_id=client.get("id"),
                        client_name=client.get("clientName"),
                        error=str(e),
                    )
        except KeyboardInterrupt:
            print("Interrupted; saving partial output.")
            debug_event("keyboard_interrupt", records=len(all_records))
            save_outputs(all_records)
        except Exception as e:
            debug_event("fatal_error", error=str(e), url=page.url)
            raise
        finally:
            debug_event("run_end", records=len(all_records))
            browser.close()


if __name__ == "__main__":
    main()

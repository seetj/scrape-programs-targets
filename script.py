#!/usr/bin/env python3
"""
Hi Rasmus - Full Program Scraper

Scrapes active clients, their programs, and the editable program detail tabs:
Treatment, Instructions, Targets, and Data Recording.

Credentials are read from .env first, then environment variables / prompt fallback:
  HIRASMUS_EMAIL
  HIRASMUS_PASSWORD

.env lives next to this script and should not be committed.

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
ENV_PATH = SCRIPT_DIR / ".env"

def load_env_file(path: Path = ENV_PATH) -> None:
    if not path.exists():
        return
    for raw_line in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


load_env_file()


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
OUTPUT_TARGET_SETTINGS_BASE = output_stem("hirasmus_target_settings")
OUTPUT_TARGET_SETTINGS_CSV = OUTPUT_DIR / f"{OUTPUT_TARGET_SETTINGS_BASE}_flat.csv"


OUTPUT_TARGETS_JSON = OUTPUT_DIR / f"{OUTPUT_TARGETS_BASE}.json"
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
  const firstObject = (values) => values.find((value) => value && typeof value === 'object') || null;
  const currentClient = firstObject([
    state.auth && state.auth.currentClient,
    state.clients && state.clients.currentClient,
    state.clients && state.clients.selectedClient,
    state.client && state.client.currentClient,
    state.programs && state.programs.currentClient,
    pinia._s && pinia._s.get('auth') && pinia._s.get('auth').currentClient,
    pinia._s && pinia._s.get('clients') && pinia._s.get('clients').currentClient,
    pinia._s && pinia._s.get('clients') && pinia._s.get('clients').selectedClient,
    pinia._s && pinia._s.get('programs') && pinia._s.get('programs').currentClient,
  ]);
  return {
    clients,
    storeKeys: Object.keys(state),
    currentClientId: currentClient ? currentClient.id : null,
    currentClientName: currentClient ? currentClient.clientName || currentClient.name || null : null,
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
  const currentClientCandidates = [
    state.auth && state.auth.currentClient,
    state.clients && state.clients.currentClient,
    state.clients && state.clients.selectedClient,
    state.client && state.client.currentClient,
    state.programs && state.programs.currentClient,
    pinia._s && pinia._s.get('auth') && pinia._s.get('auth').currentClient,
    pinia._s && pinia._s.get('clients') && pinia._s.get('clients').currentClient,
    pinia._s && pinia._s.get('clients') && pinia._s.get('clients').selectedClient,
    pinia._s && pinia._s.get('programs') && pinia._s.get('programs').currentClient,
  ];
  const selectedClient = currentClientCandidates.find((item) => item && typeof item === 'object') || currentClient;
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
    currentClientId: selectedClient && typeof selectedClient === 'object'
      ? selectedClient.id
      : selectedClient,
  };
}
"""

JS_OPEN_CLIENT_DROPDOWN = """
(currentName) => {
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    const st = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none';
  };
  const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
  const candidates = [
    ...document.querySelectorAll(
      '[role="combobox"], [aria-haspopup="listbox"], .v-select, .q-select, .multiselect, button, [role="button"]'
    ),
  ].filter(visible);
  const current = clean(currentName).toLowerCase();
  const scored = candidates.map((el) => {
    const text = clean(el.textContent).toLowerCase();
    const aria = clean(el.getAttribute('aria-label')).toLowerCase();
    const title = clean(el.getAttribute('title')).toLowerCase();
    const combined = `${text} ${aria} ${title}`;
    let score = 0;
    if (current && combined.includes(current)) score += 100;
    if (/\\b(client|child|select client|select child)\\b/.test(combined)) score += 50;
    if (el.getAttribute('role') === 'combobox') score += 20;
    if (el.getAttribute('aria-haspopup') === 'listbox') score += 20;
    if (el.matches('.v-select, .q-select, .multiselect')) score += 15;
    if (/program|target|save|cancel|preview|manage fields/i.test(combined)) score -= 30;
    return { el, score, text: clean(el.textContent).slice(0, 120) };
  }).filter((item) => item.score > 0).sort((a, b) => b.score - a.score);
  if (!scored.length) {
    return { ok: false, count: candidates.length, reason: 'no scored candidates' };
  }
  scored[0].el.click();
  return { ok: true, score: scored[0].score, text: scored[0].text };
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
    'Default prompt level template for sub-targets',
    'Default observation',
    'Default mastery workflow for sub-targets',
    'Mastery percentage',
    'Timer type',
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
      .find((el) => clean(el.textContent).toLowerCase() === label.toLowerCase());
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
    default_prompt_level_template: fields['Default prompt level template for sub-targets'] || '',
    default_observation: fields['Default observation'] || '',
    default_mastery_workflow: fields['Default mastery workflow for sub-targets'] || '',
    mastery_percentage: fields['Mastery percentage'] || '',
    timer_type: fields['Timer type'] || '',
    heading_found: Boolean(targetSettingsRoot),
    raw_fields: fields,
  };
}
"""


JS_SCRAPE_CUSTOMIZE_WORKFLOW = """
() => {
  function stripIcons(el) {
    const clone = el.cloneNode(true);
    clone.querySelectorAll('i.material-icons, .q-icon').forEach(n => n.remove());
    return clone.textContent.replace(/\s+/g, ' ').trim();
  }
  function fieldLabel(input) {
    const aria = input.getAttribute('aria-label');
    if (aria && aria.trim()) return aria.trim();
    const row = input.closest('.row') || input.parentElement;
    if (!row) return null;
    const clone = row.cloneNode(true);
    clone.querySelectorAll('input, textarea, select, i.material-icons, .q-icon').forEach(n => n.remove());
    const text = clone.textContent.replace(/\s+/g, ' ').trim();
    return text || null;
  }

  const dialog = [...document.querySelectorAll('.q-dialog')].find(d => d.textContent.includes('Customize workflow'));
  if (!dialog) return { error: 'Customize workflow dialog not found' };

  const cards = [...dialog.querySelectorAll('.q-card.q-card--bordered.q-card--flat.no-shadow')];

  const stages = cards.map(card => {
    const chips = [...card.querySelectorAll('.q-chip')].map(c => stripIcons(c));

    const fields = [...card.querySelectorAll('input, textarea, select')]
      .filter(el => el.type !== 'checkbox')
      .map(el => ({ label: fieldLabel(el), value: el.value ?? null }));

    const checkboxes = [...card.querySelectorAll('.q-checkbox')].map(cb => ({
      label: stripIcons(cb),
      checked: cb.getAttribute('aria-checked') === 'true',
    }));

    return {
      stages: chips,
      fields,
      checkboxes,
      raw_text: stripIcons(card),
    };
  });

  return { found: true, stages };
}
"""


JS_SCRAPE_ABC_GROUPS = """
() => {
  const clean = (s) => (s || '').replace(/\s+/g, ' ').trim();
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    const st = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none';
  };
  const groupTitleInputs = [...document.querySelectorAll('input')]
    .filter(visible)
    .filter((el) => (el.getAttribute('aria-label') || '').toLowerCase() === 'group title'
      || clean(el.closest('.q-field')?.querySelector('label')?.textContent) === 'Group title');
  return groupTitleInputs.map((input, index) => {
    const container = input.closest('[class*="q-card"], [class*="group"]') || input.closest('div');
    let itemNames = [];
    if (container) {
      itemNames = [...container.querySelectorAll('input')]
        .filter(visible)
        .filter((el) => el !== input)
        .map((el) => el.value || '')
        .filter(Boolean);
    }
    return { sort_order: index, title: input.value || '', items: itemNames };
  });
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
  const stripIcons = (s) => clean(clean(s).replace(/arrow_drop_down|keyboard_arrow_down|assignment|track_changes|event|more_horiz|drag_indicator|content_paste|settings|tune/g, ' '));
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    const st = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none';
  };
  const titleEls = [...document.querySelectorAll('[data-e2e="input-title-target"], input[placeholder="Target label..."]')]
    .filter((el) => visible(el));
  const seenCards = new Set();
  const cards = titleEls.map((el) => (
    el.closest('[data-draggable="true"]') ||
    el.closest('[role="listitem"]') ||
    el.closest('.q-item') ||
    el.closest('.q-card') ||
    el.closest('.row') ||
    el.parentElement
  )).filter((card) => {
    if (!card || !visible(card) || seenCards.has(card)) return false;
    seenCards.add(card);
    return true;
  });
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
      target_type: typeButton ? stripIcons(typeButton.textContent).replace(/target\\s*/i, '').trim() : '',
      status: statusButton ? stripIcons(statusButton.textContent) : '',
      text_preview: text.slice(0, 240),
    };
  });
}
"""

JS_RESOLVE_WORKFLOW_AND_PROMPT_TEMPLATE = """
(payload) => {
  const { workflowId, promptLevelTemplateId } = payload;
  const allEls = document.querySelectorAll('*');
  let vueEl = null;
  for (const el of allEls) { if (Object.keys(el).includes('__vue_app__')) { vueEl = el; break; } }
  if (!vueEl) return { error: 'Vue app root not found' };
  const pinia = vueEl.__vue_app__.config.globalProperties.$pinia;
  const state = pinia.state.value;
  const asArray = (v) => Array.isArray(v) ? v : (v && typeof v === 'object' ? Object.values(v) : []);
  const workflows = asArray(state.workflows && state.workflows.workflows);
  const templates = asArray(state.promptLevels && state.promptLevels.promptLevelTemplates);
  const workflow = workflowId ? workflows.find((w) => w.id === workflowId) : null;
  const template = promptLevelTemplateId ? templates.find((t) => t.id === promptLevelTemplateId) : null;
  return {
    workflow: workflow ? {
      id: workflow.id,
      name: workflow.workflowName,
      statuses: workflow.statuses,
    } : null,
    prompt_level_template: template ? {
      id: template.id,
      name: template.templateName,
      outcome_measurement: template.outcomeMeasurement,
      fading_strategy: template.fadingStrategy,
      is_default: template.isDefault,
      prompt_levels: template.promptLevels,
    } : null,
  };
}
"""

JS_SCRAPE_TARGET_DATA_TABLE = """
() => {
  const clean = (s) => (s || '').replace(/\\s+/g, ' ').trim();
  const visible = (el) => {
    const r = el.getBoundingClientRect();
    const st = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && st.visibility !== 'hidden' && st.display !== 'none';
  };
  const cellText = (cell) => {
    const clone = cell.cloneNode(true);
    clone.querySelectorAll('i.material-icons, .q-icon').forEach((n) => n.remove());
    clone.querySelectorAll('.text-caption').forEach((n) => n.remove());
    return clean(clone.textContent);
  };
  const tables = [...document.querySelectorAll('table')].filter(visible);
  if (!tables.length) return { headers: [], rows: [], average_row: null, pagination: '', loading: true };
  const table = tables[tables.length - 1];
  const tableContainer = table.closest('.q-table__container') || table.parentElement;
  const allRows = [...table.querySelectorAll('tr')].filter(visible);
  const headerRow = allRows[0];
  const headers = headerRow
    ? [...headerRow.querySelectorAll('th, td')].map(cellText)
    : [];
  let average_row = null;
  const dataRows = [];
  for (let i = 1; i < allRows.length; i++) {
    const rawCells = [...allRows[i].querySelectorAll('td, th')];
    const rowText = clean(rawCells.map((c) => c.textContent).join(' ')).toLowerCase();
    const cells = rawCells.map(cellText);
    if (rowText.includes('average')) {
      average_row = cells;
    } else if (cells.some((c) => c)) {
      dataRows.push(cells);
    }
  }
  const paginationEl = tableContainer
    ? tableContainer.querySelector('[class*="q-table__bottom"], [class*="pagination"]')
    : null;
  const pagination = paginationEl ? clean(paginationEl.textContent) : '';
  const containerText = clean(tableContainer ? tableContainer.textContent : '');
  const loadingOverlay = tableContainer
    ? [...tableContainer.querySelectorAll('.q-inner-loading, [role="progressbar"]')].some(visible)
    : false;
  const loading = loadingOverlay || /\\bloading\\b/i.test(containerText) || /\\bloading\\b/i.test(pagination);
  return { headers, rows: dataRows, average_row, pagination, loading };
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


def wait_for_programs_loaded(
    page: Page,
    expected_client_id: str,
    timeout: int = 30,
    require_client_id: bool = True,
    quiet: bool = False,
) -> list[dict[str, Any]]:
    deadline = time.time() + timeout
    last_result = None
    while time.time() < deadline:
        result = page.evaluate(JS_GET_PROGRAMS)
        last_result = result
        client_matches = result and result.get("currentClientId") == expected_client_id
        client_unknown_but_allowed = result and not require_client_id and result.get("currentClientId") is None
        if (
            result
            and (client_matches or client_unknown_but_allowed)
            and (not result.get("isLoading") or result.get("programs"))
        ):
            return result.get("programs") or []
        time.sleep(0.5)
    if last_result and not quiet:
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


CLIENT_MENU_SELECTOR = (
    '[role="listbox"], .v-menu--active, .q-menu, .q-menu--square, '
    '.multiselect__content-wrapper'
)


def client_menu_is_open(page: Page, timeout: int = 1000) -> bool:
    menu = page.locator(CLIENT_MENU_SELECTOR)
    for index in range(menu.count()):
        try:
            if menu.nth(index).is_visible(timeout=timeout):
                return True
        except Exception:
            continue
    return False


def open_client_dropdown(page: Page, current_name: str | None) -> str | None:
    open_selectors = []
    if current_name:
        open_selectors.extend([
            f'button:has-text("{current_name}")',
            f'[role="button"]:has-text("{current_name}")',
            f'[role="combobox"]:has-text("{current_name}")',
        ])
    open_selectors.extend([
        '[role="combobox"]',
        '[aria-haspopup="listbox"]',
        ".v-select",
        ".q-select",
        ".multiselect",
        'button:has-text("Client")',
        '[role="button"]:has-text("Client")',
        'button:has-text("Child")',
        '[role="button"]:has-text("Child")',
        "text=Select Client",
        "text=Select client",
        "text=Select Child",
        "text=Select child",
    ])

    for selector in open_selectors:
        try:
            page.locator(selector).first.click(timeout=2000)
            if client_menu_is_open(page, timeout=1500):
                return selector
        except Exception:
            continue
    try:
        result = page.evaluate(JS_OPEN_CLIENT_DROPDOWN, current_name or "")
        if result and result.get("ok") and client_menu_is_open(page, timeout=1500):
            return f"js:{result.get('text') or result.get('score')}"
    except Exception as e:
        debug_event("client_dropdown_js_open_failed", error=str(e), url=page.url)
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

    menu_locator = page.locator(CLIENT_MENU_SELECTOR)
    option_locators = [
        menu_locator.get_by_role("option", name=re.compile(f"^{escaped_name}$", re.I)),
        menu_locator.get_by_role("listitem").filter(has_text=re.compile(f"^{escaped_name}$", re.I)),
        menu_locator.locator('[role="option"]').filter(has_text=re.compile(f"^{escaped_name}$", re.I)),
        menu_locator.locator('[role="listitem"]').filter(has_text=re.compile(f"^{escaped_name}$", re.I)),
        menu_locator.locator(".q-item, .v-list-item, .multiselect__option").filter(
            has_text=re.compile(f"^{escaped_name}$", re.I)
        ),
        menu_locator.get_by_text(client_name, exact=True),
    ]
    last_error = None
    for locator in option_locators:
        try:
            locator.first.click(timeout=10_000)
            return
        except Exception as e:
            last_error = e
    raise RuntimeError(f"Could not click client '{client_name}' in dropdown: {last_error}")


def select_client_in_ui(page: Page, client: dict[str, Any]) -> None:
    client_id = client["id"]
    client_name = client.get("clientName", client_id)
    state = None
    last_error = None
    for attempt in range(1, 4):
        try:
            page.keyboard.press("Escape")
            page.goto(f"{BASE_URL}/#/programs", wait_until="domcontentloaded", timeout=30_000)
            page.wait_for_timeout(1000)
            state = wait_for_pinia_state(page, timeout=30)
            if state.get("currentClientId") == client_id:
                return
            opened_by = open_client_dropdown(page, state.get("currentClientName"))
            if not opened_by:
                raise RuntimeError("client dropdown did not open")
            click_client_option(page, client_name)

            deadline = time.time() + 15
            while time.time() < deadline:
                state = wait_for_pinia_state(page, timeout=5)
                current_id = state.get("currentClientId")
                current_name = state.get("currentClientName")
                if current_id == client_id:
                    return
                if normalize_name(current_name or "") == normalize_name(client_name):
                    page.goto(f"{BASE_URL}/#/programs")
                    return
                time.sleep(0.5)
            raise RuntimeError(
                f"selection did not update (currentClientId={state.get('currentClientId')}, "
                f"currentClientName={state.get('currentClientName')})"
            )
        except Exception as e:
            last_error = e
            debug_event(
                "client_selection_attempt_failed",
                attempt=attempt,
                client_id=client_id,
                client_name=client_name,
                error=str(e),
                url=page.url,
            )
            page.wait_for_timeout(1000)
    screenshot = debug_screenshot(page, "client_selection_failed")
    raise RuntimeError(
        f"Could not select '{client_name}' after 3 verified attempts "
        f"(currentClientId={state.get('currentClientId') if state else None}, "
        f"currentClientName={state.get('currentClientName') if state else None}, "
        f"last_error={last_error}, screenshot={screenshot})."
    )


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
    """Click a Quasar tab reliably, even after dialogs/editors leave focus in an odd state."""
    for attempt in range(3):
        try:
            page.keyboard.press("Escape")
            page.wait_for_timeout(150)
        except Exception:
            pass
        locators = [
            page.get_by_role("tab", name=tab_name, exact=True),
            page.locator(".q-tab").filter(has_text=re.compile(rf"^\s*{re.escape(tab_name)}\s*$", re.I)),
            page.locator("[role='tab']").filter(has_text=re.compile(rf"^\s*{re.escape(tab_name)}\s*$", re.I)),
            page.get_by_text(tab_name, exact=True),
        ]
        for locator in locators:
            try:
                candidate = locator.first
                candidate.wait_for(state="visible", timeout=2500)
                candidate.scroll_into_view_if_needed(timeout=2500)
                candidate.click(timeout=2500, force=attempt > 0)
                page.wait_for_timeout(700)
                return True
            except Exception:
                continue
        try:
            clicked = page.evaluate(
                """(tabName) => {
                    const clean = (s) => (s || '').replace(/\s+/g, ' ').trim();
                    const tabs = [...document.querySelectorAll('[role="tab"], .q-tab')];
                    const tab = tabs.find(el => clean(el.textContent) === tabName);
                    if (!tab) return false;
                    tab.click();
                    return true;
                }""",
                tab_name,
            )
            if clicked:
                page.wait_for_timeout(700)
                return True
        except Exception:
            pass
        page.wait_for_timeout(500)
    debug_event("tab_click_failed", tab=tab_name, url=page.url, screenshot=debug_screenshot(page, f"tab_{tab_name}_click_failed"))
    return False


def target_settings_visible(page: Page) -> bool:
    try:
        return page.get_by_text("Target-specific settings", exact=False).is_visible(timeout=1000)
    except Exception:
        return False


def click_target_options(page: Page, card: Any) -> None:
    """Open a target options menu even inside Quasar virtual scroll containers."""
    close_modal_without_saving(page)
    card.scroll_into_view_if_needed(timeout=5000)
    options = card.locator('[data-e2e="button-target-options"]').first
    try:
        options.click(timeout=5000)
    except Exception:
        options.evaluate("(button) => button.click()")
    page.locator(".q-menu:visible").first.wait_for(state="visible", timeout=3000)



def close_modal_without_saving(page: Page) -> None:
    """Close visible Quasar dialogs and confirm their backdrops are gone."""
    for _ in range(3):
        try:
            if page.locator(".q-dialog:visible").count() < 1:
                return
        except Exception:
            return
        try:
            clicked = page.evaluate(
                """() => {
                    const dialogs = [...document.querySelectorAll('.q-dialog')]
                        .filter((dialog) => {
                            const rect = dialog.getBoundingClientRect();
                            const style = getComputedStyle(dialog);
                            return rect.width > 0 && rect.height > 0
                                && style.display !== 'none' && style.visibility !== 'hidden';
                        })
                        .reverse();
                    for (const dialog of dialogs) {
                        const buttons = [...dialog.querySelectorAll('button')];
                        const closeButton = buttons.find((button) => {
                            const text = (button.textContent || '').replace(/\\s+/g, ' ').trim();
                            const aria = (button.getAttribute('aria-label') || '').trim();
                            const e2e = (button.getAttribute('data-e2e') || '').trim();
                            return /^(close|cancel)$/i.test(text)
                                || /^(close|cancel)$/i.test(aria)
                                || /(close|cancel)/i.test(e2e)
                                || [...button.querySelectorAll('i.material-icons, .q-icon')]
                                    .some((icon) => /^(close|cancel)$/i.test((icon.textContent || '').trim()));
                        });
                        if (closeButton) {
                            closeButton.click();
                            return true;
                        }
                    }
                    return false;
                }"""
            )
            if not clicked:
                page.keyboard.press("Escape")
        except Exception:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
        page.wait_for_timeout(300)
    try:
        page.locator(".q-dialog:visible").first.wait_for(state="hidden", timeout=2000)
    except Exception:
        pass

def scrape_instructions_from_state(program: dict[str, Any]) -> dict[str, Any]:
    """Instructions live directly on the program's Pinia record - no DOM click needed."""
    return {
        "ALL": {"html": program.get("instructions") or ""},
        "PROFESSIONALS": {"html": program.get("therapistInstructions") or ""},
    }

def resolve_workflow_and_prompt_template(
    page: Page, workflow_id: str | None, prompt_level_template_id: str | None
) -> dict[str, Any]:
    """Resolve program/target-level workflow + prompt-level-template IDs to their full,
    already-loaded config in Pinia state. Confirmed both stores are fully populated on load;
    no tune-icon/modal click required."""
    if not workflow_id and not prompt_level_template_id:
        return {"workflow": None, "prompt_level_template": None}
    try:
        return page.evaluate(
            JS_RESOLVE_WORKFLOW_AND_PROMPT_TEMPLATE,
            {"workflowId": workflow_id, "promptLevelTemplateId": prompt_level_template_id},
        )
    except Exception as e:
        debug_event("resolve_workflow_prompt_error", error=str(e))
        return {"workflow": None, "prompt_level_template": None, "error": str(e)}

def scrape_abc_groups(page: Page, program_id: str) -> list[dict[str, Any]]:
    if not click_tab(page, "Targets"):
        return []
    try:
        return page.evaluate(JS_SCRAPE_ABC_GROUPS)
    except Exception as e:
        debug_event("abc_groups_scrape_error", program_id=program_id, error=str(e))
        return []




def scrape_customize_workflow(page: Page, program_id: str, target_index: int) -> dict[str, Any]:
    """Open the Mastery Workflow tune dialog, scrape stage settings, and close without saving."""
    result: dict[str, Any] = {"found": False, "stages": []}
    try:
        mastery_field = page.locator("label.q-field", has_text="Mastery Workflow").first
        tune_button = mastery_field.locator("button").filter(has_text="tune").first
        if tune_button.count() < 1:
            tune_button = mastery_field.locator("button:has(i.material-icons)").filter(has_text="tune").first
        tune_button.click(timeout=5000)
        page.wait_for_selector("text=Customize workflow", state="visible", timeout=5000)
        page.wait_for_timeout(400)
        result = page.evaluate(JS_SCRAPE_CUSTOMIZE_WORKFLOW)
        debug_event(
            "customize_workflow_scraped",
            program_id=program_id,
            target_index=target_index,
            found=result.get("found"),
            stage_count=len(result.get("stages") or []),
        )
    except Exception as e:
        result = {"found": False, "stages": [], "error": str(e)}
        debug_event(
            "customize_workflow_scrape_error",
            program_id=program_id,
            target_index=target_index,
            error=str(e),
            screenshot=debug_screenshot(page, f"target_{target_index}_customize_workflow_failed", program_id),
        )
    finally:
        close_modal_without_saving(page)
        try:
            page.wait_for_selector("text=Customize workflow", state="hidden", timeout=2000)
        except Exception:
            pass
        page.wait_for_timeout(300)
    return result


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

def scrape_target_data_panel(
    page: Page,
    program_id: str,
    target_index: Any,
    timeout: int = 20,
) -> dict[str, Any]:
    """Wait for and scrape a fully loaded session-data table."""
    deadline = time.time() + timeout
    last_result: dict[str, Any] = {}
    last_error = ""
    while time.time() < deadline:
        try:
            last_result = page.evaluate(JS_SCRAPE_TARGET_DATA_TABLE)
            loading = bool(last_result.get("loading")) or "loading" in str(
                last_result.get("pagination", "")
            ).lower()
            if last_result.get("headers") and not loading:
                debug_event(
                    "target_data_table_ready",
                    program_id=program_id,
                    target_index=target_index,
                    headers=last_result.get("headers"),
                    row_count=len(last_result.get("rows") or []),
                    pagination=last_result.get("pagination", ""),
                )
                return last_result
        except Exception as e:
            last_error = str(e)
        page.wait_for_timeout(400)

    error = (
        f"Timed out after {timeout}s waiting for target data table to finish loading"
        + (f": {last_error}" if last_error else "")
    )
    last_result["error"] = error
    last_result.setdefault("headers", [])
    last_result.setdefault("rows", [])
    last_result.setdefault("average_row", None)
    last_result.setdefault("pagination", "")
    debug_event(
        "target_data_table_timeout",
        program_id=program_id,
        target_index=target_index,
        error=error,
        result=last_result,
        url=page.url,
        screenshot=debug_screenshot(page, f"target_{target_index}_data_table_timeout", program_id),
    )
    return last_result
    
def reset_to_targets_tab(page: Page, program_id: str) -> None:
    """Return to a fresh Targets tab list after opening target-specific editors/dialogs."""
    try:
        page.keyboard.press("Escape")
        page.wait_for_timeout(150)
    except Exception:
        pass
    try:
        page.goto(f"{BASE_URL}/#/programs/edit/{program_id}")
        wait_for_program_editor_ready(page, {"id": program_id}, timeout=20)
    except Exception as e:
        debug_event("targets_tab_reset_navigation_error", program_id=program_id, error=str(e), url=page.url)
    if not click_tab(page, "Targets"):
        debug_event("targets_tab_reset_failed", program_id=program_id, url=page.url)
    page.wait_for_timeout(500)


UI_ICON_WORDS = (
    "expand_more",
    "arrow_drop_down",
    "keyboard_arrow_down",
    "assignment",
    "track_changes",
    "event",
    "more_horiz",
    "drag_indicator",
    "content_paste",
    "settings",
    "tune",
)


def clean_ui_text(value: Any) -> str:
    """Remove Quasar/material icon text that leaks into button labels."""
    if value in (None, ""):
        return ""
    text = str(value)
    for word in UI_ICON_WORDS:
        text = re.sub(re.escape(word), " ", text, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", text).strip()


def clean_target_status(value: Any) -> str:
    status = clean_ui_text(value)
    return {"school": "Acquisition"}.get(status.lower(), status)


def cleaned_sub_targets(sub_targets: list[dict[str, Any]]) -> list[dict[str, Any]]:
    cleaned: list[dict[str, Any]] = []
    for item in sub_targets or []:
        if not isinstance(item, dict):
            continue
        copy = dict(item)
        for key in ("target_type", "target_status", "type", "status"):
            if key in copy:
                copy[key] = clean_ui_text(copy.get(key))
        cleaned.append(copy)
    return cleaned

def reset_to_program_editor(page: Page, program_id: str) -> None:
    """Leave any target-specific editor/dialog and return to the normal program edit screen."""
    try:
        close_modal_without_saving(page)
        page.wait_for_timeout(250)
    except Exception:
        pass
    try:
        page.goto(f"{BASE_URL}/#/programs/edit/{program_id}", wait_until="domcontentloaded", timeout=30_000)
        wait_for_program_editor_ready(page, {"id": program_id}, timeout=20)
    except Exception as e:
        debug_event("program_editor_reset_error", program_id=program_id, error=str(e), url=page.url)
NESTED_TARGET_TYPES = {"set of targets", "task analysis", "shaping"}


def target_type_has_sub_targets(target_type: Any) -> bool:
    return clean_ui_text(target_type).lower() in NESTED_TARGET_TYPES



def target_card_summary(card: Any) -> dict[str, Any]:
    try:
        return card.evaluate(
            """(card) => {
                const clean = (s) => (s || '').replace(/\s+/g, ' ').trim();
                const stripIcons = (s) => clean(clean(s).replace(/arrow_drop_down|keyboard_arrow_down|assignment|track_changes|event|more_horiz|drag_indicator|content_paste|settings|tune/g, ' '));
                const labelInput = card.querySelector('[data-e2e="input-title-target"], input[placeholder="Target label..."]');
                const sdInput = card.querySelector('input[placeholder="Discriminative Stimulus (SD)"]');
                const typeButton = card.querySelector('[data-e2e="dropdown-target-type"]');
                const statusButton = card.querySelector('[data-e2e="dropdown-target-status"]');
                const text = clean(card.textContent);
                const dateMatch = text.match(/\b\d{1,2}\/\d{1,2}\/\d{4}\b/);
                return {
                    label: labelInput ? (labelInput.value || clean(labelInput.textContent)) : '',
                    sd: sdInput ? (sdInput.value || clean(sdInput.textContent)) : '',
                    date: dateMatch ? dateMatch[0] : '',
                    target_type: typeButton ? stripIcons(typeButton.textContent).replace(/target\s*/i, '').trim() : '',
                    status: statusButton ? stripIcons(statusButton.textContent) : '',
                    text_preview: text.slice(0, 240),
                };
            }"""
        )
    except Exception as e:
        return {"error": str(e)}


def target_card_status(page: Page, card: Any, fallback: Any = "") -> str:
    """Read a target status from its tooltip because the button text is usually only an icon."""
    try:
        status_chip = card.locator('[data-e2e="dropdown-target-status"]').first
        status_chip.hover(timeout=3000)
        page.wait_for_timeout(250)
        status = page.evaluate(
            """() => {
                const tip = [...document.querySelectorAll('.q-tooltip')]
                    .map((item) => (item.textContent || '').trim())
                    .find((text) => /^status:/i.test(text));
                return tip ? tip.replace(/^status:\\s*/i, '').trim() : '';
            }"""
        )
        page.mouse.move(0, 0)
        return clean_ui_text(status or fallback)
    except Exception:
        return clean_ui_text(fallback)


def open_top_level_target_settings(page: Page, program_id: str, target_index: int) -> None:
    """Open Target Settings for a top-level target from a fresh Targets tab."""
    reset_to_targets_tab(page, program_id)
    target_cards = page.locator('[data-draggable="true"]').filter(
        has=page.locator('[data-e2e="input-title-target"]')
    )
    card = target_cards.nth(target_index)
    click_target_options(page, card)
    page.wait_for_timeout(250)
    target_settings_item = page.locator('.q-menu:visible [data-e2e="list-item-settings-target"]')
    if target_settings_item.count() < 1:
        target_settings_item = page.locator(".q-menu:visible .q-item").filter(has_text="Target Settings")
    target_settings_item.last.click(timeout=5000)
    page.wait_for_timeout(750)
    if not target_settings_visible(page):
        card.click(timeout=5000)
        page.wait_for_timeout(750)


def nested_sub_target_cards(page: Page, parent_label: str) -> list[Any]:
    cards = page.locator('[data-draggable="true"]').filter(
        has=page.locator('[data-e2e="input-title-target"], input[placeholder="Target label..."]')
    )
    matches: list[Any] = []
    try:
        count = cards.count()
    except Exception:
        return matches
    for card_index in range(count):
        card = cards.nth(card_index)
        summary = target_card_summary(card)
        label = summary.get("label") or ""
        sd = summary.get("sd") or ""
        if label and label != parent_label and (sd or summary.get("date") or summary.get("target_type")):
            matches.append(card)
    return matches


def nested_sub_target_card_by_label(page: Page, parent_label: str, target_label: str) -> Any:
    """Return the currently rendered nested card with the exact normalized label."""
    expected = normalize_name(target_label)
    available: list[str] = []
    for card in nested_sub_target_cards(page, parent_label):
        summary = target_card_summary(card)
        label = clean_ui_text(summary.get("label", ""))
        if label:
            available.append(label)
        if expected and normalize_name(label) == expected:
            return card
    raise RuntimeError(
        f"Could not find nested sub-target {target_label!r}; "
        f"available labels: {available}"
    )


def sub_targets_from_visible_cards(page: Page, parent_label: str, parent_index: int) -> list[dict[str, Any]]:
    """Capture the common target fields from every expanded nested target card."""
    visible_rows = page.evaluate(
        r"""(parentLabel) => {
            const clean = (value) => (value || '').replace(/\s+/g, ' ').trim();
            const visible = (el) => {
                const rect = el.getBoundingClientRect();
                const style = getComputedStyle(el);
                return rect.width > 0 && rect.height > 0 && style.display !== 'none' && style.visibility !== 'hidden';
            };
            return [...document.querySelectorAll('[data-e2e="input-title-target"], input[placeholder="Target label..."]')]
                .filter(visible)
                .map((input) => {
                    const label = input.value || clean(input.textContent);
                    if (!label || label === parentLabel) return null;
                    let container = input;
                    for (let depth = 0; depth < 9 && container; depth += 1, container = container.parentElement) {
                        const text = clean(container.textContent);
                        const typeButton = container.querySelector('[data-e2e="dropdown-target-type"]');
                        const dateMatch = text.match(/\b\d{1,2}\/\d{1,2}\/\d{4}\b/);
                        if (typeButton && dateMatch) {
                            const statusButton = container.querySelector('[data-e2e="dropdown-target-status"]');
                            return {
                                label,
                                date: dateMatch[0],
                                target_type: clean(typeButton.textContent)
                                    .replace(/target|arrow_drop_down|keyboard_arrow_down/gi, ' ').replace(/\s+/g, ' ').trim(),
                                status: statusButton ? clean(
                                    statusButton.getAttribute('aria-label') || statusButton.getAttribute('title') || statusButton.textContent
                                ).replace(/arrow_drop_down|keyboard_arrow_down/gi, ' ').replace(/\s+/g, ' ').trim() : '',
                            };
                        }
                    }
                    return {label, date: '', target_type: '', status: ''};
                })
                .filter(Boolean);
        }""",
        parent_label,
    )
    rows_by_label = {normalize_name(row.get("label")): row for row in visible_rows}
    sub_targets: list[dict[str, Any]] = []
    for sub_index, card in enumerate(nested_sub_target_cards(page, parent_label)):
        summary = target_card_summary(card)
        visible_row = rows_by_label.get(normalize_name(summary.get("label"))) or {}
        sub_targets.append({
            "parent_target_index": parent_index,
            "sub_target_index": sub_index,
            "target_label": summary.get("label", ""),
            "target_date": summary.get("date") or visible_row.get("date", ""),
            "target_type": clean_ui_text(summary.get("target_type") or visible_row.get("target_type", "")),
            "target_status": clean_target_status(summary.get("status") or visible_row.get("status", "")),
            "sd": summary.get("sd", ""),
        })
    return sub_targets


def click_target_menu_item_from_card(page: Page, card: Any, item_e2e: str, fallback_text: str) -> None:
    click_target_options(page, card)
    item = page.locator(f'.q-menu:visible [data-e2e="{item_e2e}"]')
    try:
        item.first.wait_for(state="visible", timeout=3000)
    except Exception:
        item = page.locator(".q-menu:visible .q-item").filter(has_text=re.compile(fallback_text, re.I))
        item.first.wait_for(state="visible", timeout=3000)
    item.last.click(timeout=5000)


def scrape_nested_sub_target_menus(
    page: Page,
    program_id: str,
    parent_index: int,
    parent_label: str,
    sub_targets: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Scrape settings and target data for each expanded nested target."""
    if not sub_targets:
        return sub_targets

    enriched: list[dict[str, Any]] = []
    for sub_index, base_sub_target in enumerate(sub_targets):
        sub_target = dict(base_sub_target)
        sub_ref = f"{parent_index}.{sub_index}"
        expected_label = clean_ui_text(
            base_sub_target.get("target_label") or base_sub_target.get("label") or ""
        )
        try:
            open_top_level_target_settings(page, program_id, parent_index)
            cards = nested_sub_target_cards(page, parent_label)
            debug_event(
                "task_analysis_sub_target_cards",
                program_id=program_id,
                parent_index=parent_index,
                parent_label=parent_label,
                requested_sub_index=sub_index,
                requested_sub_label=expected_label,
                card_count=len(cards),
            )
            card = nested_sub_target_card_by_label(page, parent_label, expected_label)
            row_info = target_card_summary(card)
            actual_label = clean_ui_text(row_info.get("label", ""))
            if normalize_name(actual_label) != normalize_name(expected_label):
                raise RuntimeError(
                    f"Nested sub-target identity mismatch: expected {expected_label!r}, "
                    f"found {actual_label!r}"
                )
            row_info["status"] = target_card_status(page, card, row_info.get("status", ""))
            click_target_menu_item_from_card(page, card, "list-item-settings-target", r"target settings")
            page.wait_for_timeout(750)
            snapshot = page.evaluate(JS_SCRAPE_CURRENT_TAB)
            settings = wait_for_target_settings_values(page, program_id, sub_ref)
            settings["customize_workflow"] = scrape_customize_workflow(page, program_id, sub_ref)

            sub_target.update({
                "scraped_from_menu": True,
                # Keep the stable label captured before opening any menus. Some
                # Quasar inputs briefly expose a partial value while re-rendering.
                "target_label": expected_label,
                "target_date": row_info.get("date") or sub_target.get("target_date", ""),
                "target_type": clean_ui_text(
                    row_info.get("target_type") or sub_target.get("target_type", "")
                ),
                "target_status": clean_target_status(
                    row_info.get("status") or sub_target.get("target_status", "")
                ),
                "target_settings_visible": target_settings_visible(page),
                "target_settings": settings,
                "controls": snapshot.get("controls") or [],
                "visible_text": snapshot.get("visible_text") or [],
            })

            data_result: dict[str, Any] = {}
            try:
                close_modal_without_saving(page)
                open_top_level_target_settings(page, program_id, parent_index)
                cards = nested_sub_target_cards(page, parent_label)
                card = nested_sub_target_card_by_label(page, parent_label, expected_label)
                data_label = clean_ui_text(target_card_summary(card).get("label", ""))
                if normalize_name(data_label) != normalize_name(expected_label):
                    raise RuntimeError(
                        f"Nested sub-target data identity mismatch: expected {expected_label!r}, "
                        f"found {data_label!r}"
                    )
                click_target_menu_item_from_card(page, card, "list-item-view-target-data", r"view target data")
                page.wait_for_timeout(500)
                page.wait_for_selector("table.q-table", state="visible", timeout=5000)
                data_result = scrape_target_data_panel(page, program_id, sub_ref)
                close_modal_without_saving(page)
            except Exception as e:
                data_result = {"error": str(e)}
                close_modal_without_saving(page)
                debug_event(
                    "task_analysis_sub_target_data_error",
                    program_id=program_id,
                    parent_index=parent_index,
                    sub_index=sub_index,
                    sub_target_label=sub_target.get("target_label") or sub_target.get("label"),
                    error=str(e),
                    screenshot=debug_screenshot(page, f"target_{parent_index}_{sub_index}_view_data_failed", program_id),
                )
            sub_target["target_data"] = data_result

            debug_event(
                "task_analysis_sub_target_scraped",
                program_id=program_id,
                parent_index=parent_index,
                sub_index=sub_index,
                expected_sub_target_label=expected_label,
                sub_target_label=sub_target.get("target_label") or sub_target.get("label"),
                settings=settings,
                data_headers=data_result.get("headers"),
                data_rows=len(data_result.get("rows") or []),
            )
        except Exception as e:
            sub_target["scraped_from_menu"] = False
            sub_target["error"] = str(e)
            debug_event(
                "task_analysis_sub_target_error",
                program_id=program_id,
                parent_index=parent_index,
                sub_index=sub_index,
                sub_target_label=sub_target.get("label"),
                error=str(e),
                screenshot=debug_screenshot(page, f"target_{parent_index}_{sub_index}_subtarget_failed", program_id),
            )
        enriched.append(sub_target)

    try:
        open_top_level_target_settings(page, program_id, parent_index)
    except Exception:
        pass
    return enriched
def scrape_visible_target_details(
    page: Page,
    program_id: str,
    displayed_program_type: str = "",
) -> list[dict[str, Any]]:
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
    count = max(len(target_rows), target_cards.count())
    for index in range(count):
        reset_to_targets_tab(page, program_id)
        target_rows = page.evaluate(JS_VISIBLE_TARGET_ROWS)
        target_cards = page.locator('[data-draggable="true"]').filter(
            has=page.locator('[data-e2e="input-title-target"]')
        )
        debug_event(
            "target_iteration_reset",
            program_id=program_id,
            target_index=index,
            visible_rows=len(target_rows),
            card_count=target_cards.count(),
        )
        row_info = target_rows[index] if index < len(target_rows) else {"index": index}
        label = row_info.get("label", "")
        try:
            card = target_cards.nth(index)
            click_target_options(page, card)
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
                settings_warning = "Target options menu did not show 'Target Settings'"
                debug_event(
                    "target_menu_missing_settings",
                    program_id=program_id,
                    target_index=index,
                    target_label=label,
                    displayed_program_type=displayed_program_type,
                    menu_screenshot=debug_screenshot(page, f"target_{index}_menu_missing_settings", program_id),
                )
                page.keyboard.press("Escape")
                snapshot = page.evaluate(JS_SCRAPE_CURRENT_TAB)
                target_settings = {
                    "not_available": True,
                    "warning": settings_warning,
                }
            else:
                settings_warning = ""
                target_settings_item.last.click(timeout=5000)
                page.wait_for_timeout(750)
                if not target_settings_visible(page):
                    # The menu can occasionally only select the chart panel first; click the card once more.
                    card.click(timeout=5000)
                    page.wait_for_timeout(750)
                snapshot = page.evaluate(JS_SCRAPE_CURRENT_TAB)
                target_settings = wait_for_target_settings_values(page, program_id, index)
                target_settings["customize_workflow"] = scrape_customize_workflow(page, program_id, index)
            controls = control_value_map(snapshot)
            snapshot["target_label"] = label
            snapshot["target_date"] = row_info.get("date", "")
            row_target_type = clean_ui_text(row_info.get("target_type", ""))
            program_type_fallback = clean_ui_text(displayed_program_type)
            if program_type_fallback.lower() == "skill acquisition":
                program_type_fallback = ""
            snapshot["target_type"] = row_target_type or program_type_fallback
            snapshot["settings_warning"] = settings_warning

            status_chip = card.locator('[data-e2e="dropdown-target-status"]').first
            try:
                status_chip.hover(timeout=3000)
                page.wait_for_timeout(400)
                status_text = page.evaluate(
                    """() => {
                        const tip = [...document.querySelectorAll('.q-tooltip')]
                            .map((t) => t.textContent.trim())
                            .find((t) => /^status:/i.test(t));
                        return tip ? tip.replace(/^status:\\s*/i, '').trim() : '';
                    }"""
                )
                page.mouse.move(0, 0)
            except Exception:
                status_text = ""
            if settings_warning:
                # On Frequency/Task Analysis cards without Target Settings, a
                # stale global tooltip can describe the program type instead of
                # this card's status. The card's status icon is the reliable source.
                snapshot["target_status"] = clean_target_status(row_info.get("status", ""))
            else:
                snapshot["target_status"] = clean_target_status(
                    status_text or row_info.get("status", "")
                )

            snapshot["target_visible_index"] = index
            snapshot["target_settings_visible"] = target_settings_visible(page)
            snapshot["target_settings"] = target_settings
            snapshot["sub_targets"] = []
            if target_type_has_sub_targets(snapshot.get("target_type")):
                snapshot["sub_targets"] = sub_targets_from_visible_cards(page, label, index)
                snapshot["sub_targets"] = scrape_nested_sub_target_menus(
                    page, program_id, index, label, snapshot["sub_targets"]
                )

            view_data_result = {}
            reset_to_targets_tab(page, program_id)
            target_cards = page.locator('[data-draggable="true"]').filter(
                has=page.locator('[data-e2e="input-title-target"]')
            )
            try:
                card = target_cards.nth(index)
                click_target_options(page, card)

                view_data_item = page.locator('.q-menu:visible [data-e2e="list-item-view-target-data"]')
                try:
                    view_data_item.first.wait_for(state="visible", timeout=3000)
                except Exception:
                    view_data_item = page.locator(".q-menu:visible .q-item").filter(
                        has_text=re.compile(r"view target data", re.I)
                    )
                    view_data_item.first.wait_for(state="visible", timeout=3000)

                view_data_item.last.click(timeout=5000)
                page.wait_for_timeout(500)
                page.wait_for_selector("table.q-table", state="visible", timeout=5000)
                view_data_result = scrape_target_data_panel(page, program_id, index)
                debug_event(
                    "target_data_scraped",
                    program_id=program_id,
                    target_index=index,
                    target_label=label,
                    headers=view_data_result.get("headers"),
                    row_count=len(view_data_result.get("rows") or []),
                )
                close_modal_without_saving(page)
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
                target_type=clean_ui_text(row_info.get("target_type", "")),
                settings_visible=snapshot["target_settings_visible"],
                target_settings=target_settings,
                control_count=len(snapshot.get("controls") or []),
            )
        except Exception as e:
            screenshot = debug_screenshot(page, f"target_{index}_scrape_failed", program_id)
            fallback_type = clean_ui_text(row_info.get("target_type", ""))
            if not fallback_type and clean_ui_text(displayed_program_type).lower() != "skill acquisition":
                fallback_type = clean_ui_text(displayed_program_type)
            targets.append({
                "target_label": label,
                "target_date": row_info.get("date", ""),
                "target_type": fallback_type,
                "target_status": clean_ui_text(row_info.get("status", "")),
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

    reset_to_program_editor(page, program_id)
    return targets

def target_settings_rows(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Dedicated sheet for per-target Target Settings values."""
    rows: list[dict[str, Any]] = []
    for record in records:
        program = record["program"]
        detail = record.get("detail") or {}
        tabs = detail.get("tabs") or {}
        targets_tab = tabs.get("Targets") or {}
        program_id = program.get("id") or ""
        program_name = program.get("programName") or program.get("name") or ""
        for target in targets_tab.get("visible_target_details") or []:
            target = target or {}
            controls = control_value_map(target)
            settings = target.get("target_settings") or {}
            workflow = target.get("resolved_mastery_workflow") or {}
            prompt_template = target.get("resolved_prompt_level_template") or {}
            target_label = target.get("target_label") or target.get("label") or controls.get("Target label...") or controls.get("Target label") or ""
            prompt_name = settings.get("prompt_level_template") or controls.get("Prompt level template") or prompt_template.get("name", "")
            mastery_name = settings.get("mastery_workflow") or controls.get("Mastery Workflow") or workflow.get("name", "")
            rows.append({
                "hirasmus_id": target.get("id", ""),
                "client_name": record["client_name"],
                "client_id": record["client_id"],
                "program_id": program_id,
                "program_name": program_name,
                "target_label": target_label,
                "measurement": settings.get("measurement", "") or controls.get("Measurement", "") or target.get("resolved_measurement", ""),
                "prompt_level_template_name": prompt_name,
                "prompt_level_template_outcome_measurement": prompt_template.get("outcome_measurement", ""),
                "prompt_level_template_is_default": prompt_template.get("is_default", ""),
                "prompt_level_template_json": normalize_json_value(prompt_template or {"name": prompt_name}),
                "mastery_workflow_name": mastery_name,
                "mastery_workflow_json": normalize_json_value(workflow or {"name": mastery_name}),
                "target_settings_json": normalize_json_value(settings),
                "customize_workflow_json": normalize_json_value(settings.get("customize_workflow")),
            })
    return rows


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

def is_abc_program(page: Page) -> bool:
    """Structural detection: ABC (Behavior Incidents) programs show 'Group title' inputs
    on the Targets tab. Confirmed program.type is a generic lowercase string ('simple',
    'frequency', etc.) that does not reliably distinguish ABC programs, so we detect by
    the actual rendered structure instead of guessing the raw type enum."""
    try:
        return page.locator('input[aria-label="Group title"]').count() > 0
    except Exception:
        return False

def scrape_program_detail(page: Page, program: dict[str, Any], client_id: str) -> dict[str, Any]:
    program_id = program["id"]
    program_type = (program.get("type") or "").upper()
    editor_status = open_program_editor(page, program, client_id)
    try:
        displayed_program_type = clean_ui_text(
            page.locator(".text-overline.q-mb-none.q-pb-none.text-grey-5.text-uppercase").first.inner_text(timeout=3000)
        ).title()
    except Exception as e:
        displayed_program_type = ""
        debug_event("program_display_type_missing", program_id=program_id, error=str(e), url=page.url)
    state_detail = page.evaluate(JS_SCRAPE_CURRENT_PROGRAM_STATE, program_id)
    details: dict[str, Any] = {
        "edit_url": f"{BASE_URL}/#/programs/edit/{program_id}",
        "editor_status": editor_status,
        "state_detail": state_detail,
        "tabs": {},
        "hirasmus_id": program_id,
        "hirasmus_entity_type": "client_program",
        "hirasmus_parent_id": program.get("parentFolder") or None,
        "hirasmus_template_id": program.get("templateId") or program.get("sourceTemplateId") or None,
        "program_type": displayed_program_type,
        "scraped_at": dt.datetime.now(dt.timezone.utc).isoformat(),
    }

    for tab_name in TAB_NAMES:
        if tab_name == "Instructions":
            details["tabs"][tab_name] = {"by_audience": scrape_instructions_from_state(program)}
            continue

        if click_tab(page, tab_name):
            details["tabs"][tab_name] = page.evaluate(JS_SCRAPE_CURRENT_TAB)
            if tab_name == "Treatment":
                details["tabs"][tab_name]["mastery_workflow_detail"] = (
                    resolve_workflow_and_prompt_template(page, program.get("workflow"), None) or {}
                ).get("workflow")
            if tab_name == "Data Recording":
                details["tabs"][tab_name]["prompt_level_detail"] = (
                    resolve_workflow_and_prompt_template(page, None, program.get("promptLevelTemplate")) or {}
                ).get("prompt_level_template")
            if tab_name == "Targets":
                debug_event(
                    "targets_tab_scrape_start",
                    program_id=program_id,
                    program_name=program.get("name"),
                    program_type=program_type,
                )
                if is_abc_program(page):
                    details["tabs"][tab_name]["abc_groups"] = scrape_abc_groups(page, program_id)
                    details["tabs"][tab_name]["visible_target_details"] = []
                    debug_event(
                        "targets_tab_scrape_done",
                        program_id=program_id,
                        mode="abc_groups",
                        target_count=0,
                    )
                else:
                    target_details = scrape_visible_target_details(
                        page,
                        program_id,
                        displayed_program_type,
                    )
                    details["tabs"][tab_name]["visible_target_details"] = target_details
                    debug_event(
                        "targets_tab_scrape_done",
                        program_id=program_id,
                        mode="targets",
                        target_count=len(target_details),
                    )
                    reset_to_program_editor(page, program_id)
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
    program_name_filter = setting("HIRASMUS_PROGRAM_NAME", "program-name")
    if program_name_filter:
        wanted_program = normalize_name(program_name_filter)
        non_folder_programs = [
            p for p in non_folder_programs
            if normalize_name(p.get("programName") or p.get("name") or "") == wanted_program
        ]
        if not non_folder_programs:
            raise RuntimeError(f"Could not find program {program_name_filter!r} for {client_name}.")
        debug_event(
            "program_name_filter_applied",
            client_id=client_id,
            client_name=client_name,
            program_name_filter=program_name_filter,
            matched_program_ids=[p.get("id") for p in non_folder_programs],
        )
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
            import traceback
            traceback.print_exc()
            detail = {"error": str(e), "tabs": {}}
            print(f"          ERROR: {e}")
        finally:
            try:
                page.goto(f"{BASE_URL}/#/programs", wait_until="domcontentloaded", timeout=30_000)
                wait_for_programs_loaded(
                    page,
                    client_id,
                    timeout=5,
                    require_client_id=False,
                    quiet=True,
                )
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
            label = target.get("target_label") or target.get("label") or controls.get("Target label...") or controls.get("Target label") or ""
            row = {
                "source": "target_row",
                "scraped_date": record.get("scraped_date", ""),
            "hirasmus_id": record.get("detail", {}).get("hirasmus_id", program.get("id")),
            "hirasmus_parent_id": record.get("detail", {}).get("hirasmus_parent_id", ""),
            "hirasmus_template_id": record.get("detail", {}).get("hirasmus_template_id", ""),
            "instructions_all": normalize_json_value(((tabs.get("Instructions") or {}).get("by_audience") or {}).get("ALL")),
            "instructions_professionals": normalize_json_value(((tabs.get("Instructions") or {}).get("by_audience") or {}).get("PROFESSIONALS")),
            "abc_groups_json": normalize_json_value((tabs.get("Targets") or {}).get("abc_groups")),
            "mastery_workflow_detail_json": normalize_json_value((tabs.get("Treatment") or {}).get("mastery_workflow_detail")),
            "prompt_level_detail_json": normalize_json_value((tabs.get("Data Recording") or {}).get("prompt_level_detail")),
                "client_name": record["client_name"],
                "client_id": record["client_id"],
                "folder_path": record["folder_path"],
                "program_id": program_id,
                "program_name": program_name,
                "target_index": target.get("target_visible_index", target.get("order", "")),
                "target_id": target.get("id", ""),
                "target_label": label,
                "target_date": normalize_json_value(target.get("target_date") or target.get("introduction_date")),
                "introduction_date": normalize_json_value(target.get("introduction_date") or target.get("target_date")),
                "target_type": clean_ui_text(target.get("target_type") or target.get("type", "")),
                "target_status": clean_ui_text(target.get("target_status") or target.get("status", "")),
                "target_order": target.get("order", ""),
                "mastery_date": normalize_json_value(target.get("mastery_date")),
                "aborted_date": normalize_json_value(target.get("aborted_date")),
                "hold_date": normalize_json_value(target.get("hold_date")),
                "prompt_level_template": settings.get("prompt_level_template", "") or controls.get("Prompt level template", "") or normalize_json_value((target.get("resolved_prompt_level_template") or {}).get("template_name")),
                "measurement": settings.get("measurement", "") or controls.get("Measurement", "") or target.get("resolved_measurement", ""),
                "mastery_workflow": settings.get("mastery_workflow", "") or controls.get("Mastery Workflow", "") or normalize_json_value((target.get("resolved_mastery_workflow") or {}).get("workflow_name")),
                "settings_visible": target.get("target_settings_visible", ""),
                "data_table_json": json.dumps(target.get("tables") or [], ensure_ascii=False, default=str),
                "sub_targets_json": normalize_json_value(cleaned_sub_targets(target.get("sub_targets") or [])),
            }
            key = (row["source"], program_id, str(row["target_index"]), row["target_label"])
            rows.append(row)

    return rows

def data_table_objects(headers: list[str], rows: list[list[Any]]) -> list[dict[str, Any]]:
    return [
        {header: row[index] if index < len(row) else "" for index, header in enumerate(headers)}
        for row in rows
    ]


def normalized_target_json(target: dict[str, Any], include_sub_targets: bool = True) -> dict[str, Any]:
    """Map top-level and nested targets to the same public JSON structure."""
    target = target or {}
    controls = control_value_map(target)
    settings = target.get("target_settings") or target.get("settings") or {}
    data = target.get("target_data") or target.get("data") or {}
    headers = data.get("headers") or []
    average_row = data.get("average_row")
    average = data.get("average")
    if average is None and average_row and headers:
        average = {
            header: average_row[index] if index < len(average_row) else ""
            for index, header in enumerate(headers)
        }

    target_type = clean_ui_text(target.get("target_type") or target.get("type", ""))
    normalized_settings: dict[str, Any] = {
        "prompt_level_template": settings.get("prompt_level_template", "")
        or controls.get("Prompt level template", ""),
        "measurement": settings.get("measurement", "") or controls.get("Measurement", ""),
        "mastery_workflow": settings.get("mastery_workflow", "")
        or controls.get("Mastery Workflow", ""),
        "customize_workflow": settings.get("customize_workflow"),
    }
    if target_type_has_sub_targets(target_type):
        normalized_settings.update({
            "default_prompt_level_template": settings.get("default_prompt_level_template", "")
            or controls.get("Default prompt level template for sub-targets", ""),
            "default_mastery_workflow": settings.get("default_mastery_workflow", "")
            or controls.get("Default mastery workflow for sub-targets", ""),
            "mastery_percentage": settings.get("mastery_percentage", "")
            or controls.get("Mastery percentage", ""),
            "default_observation": settings.get("default_observation", "")
            or controls.get("Default observation", ""),
        })
    if target_type.lower() == "rate":
        normalized_settings["timer_type"] = settings.get("timer_type", "") or controls.get("Timer type", "")
    normalized_settings["raw"] = settings

    date = target.get("target_date") or target.get("date") or target.get("introduction_date") or ""
    result: dict[str, Any] = {
        "id": target.get("id", ""),
        "index": target.get("target_visible_index", target.get("index", target.get("order", ""))),
        "label": target.get("target_label") or target.get("label")
        or controls.get("Target label...") or controls.get("Target label") or "",
        "date": date,
        "introduction_date": target.get("introduction_date") or date,
        "type": target_type,
        "status": clean_target_status(target.get("target_status") or target.get("status", "")),
        "order": target.get("order", target.get("sub_target_index", "")),
        "mastery_date": target.get("mastery_date"),
        "aborted_date": target.get("aborted_date"),
        "hold_date": target.get("hold_date"),
        "settings_visible": target.get("target_settings_visible", target.get("settings_visible", "")),
        "settings": normalized_settings,
        "error": target.get("error", ""),
        "settings_warning": target.get("settings_warning", ""),
        "data": {
            "headers": headers,
            "average": average,
            "sessions": data.get("sessions") or data_table_objects(headers, data.get("rows") or []),
            "pagination": data.get("pagination", ""),
            "error": data.get("error", ""),
            "not_scraped": data.get("not_scraped", False),
        },
    }
    for index_key in ("parent_target_index", "sub_target_index"):
        if index_key in target:
            result[index_key] = target.get(index_key)
    result["sub_targets"] = (
        [normalized_target_json(item, include_sub_targets=False) for item in target.get("sub_targets") or []]
        if include_sub_targets and target_type_has_sub_targets(target_type)
        else []
    )
    return result


def target_json_records(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Return one nested JSON object per target instead of one row per data point."""
    target_objects: list[dict[str, Any]] = []
    for record in records:
        program = record["program"]
        detail = record.get("detail") or {}
        tabs = detail.get("tabs") or {}
        targets_tab = tabs.get("Targets") or {}
        program_id = program.get("id") or ""
        program_name = str(program.get("programName") or program.get("name") or "").strip()
        instructions = (tabs.get("Instructions") or {}).get("by_audience") or {}
        program_context = {
            "scraped_date": record.get("scraped_date", ""),
            "client": {
                "id": record.get("client_id", ""),
                "name": record.get("client_name", ""),
            },
            "program": {
                "id": program_id,
                "name": program_name,
                "type": detail.get("program_type") or program.get("type", ""),
                "status": program.get("status", ""),
                "folder_path": record.get("folder_path", ""),
                "hirasmus_id": detail.get("hirasmus_id", program_id),
                "hirasmus_parent_id": detail.get("hirasmus_parent_id", ""),
                "hirasmus_template_id": detail.get("hirasmus_template_id", ""),
                "instructions": instructions,
                "mastery_workflow_detail": (tabs.get("Treatment") or {}).get("mastery_workflow_detail"),
                "prompt_level_detail": (tabs.get("Data Recording") or {}).get("prompt_level_detail"),
                "abc_groups": targets_tab.get("abc_groups"),
            },
        }

        for target in targets_tab.get("visible_target_details") or []:
            target_objects.append({
                **program_context,
                "target": normalized_target_json(target),
            })
    return target_objects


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
            label = target.get("target_label") or target.get("label", "")
            target_type = clean_ui_text(target.get("target_type") or target.get("type", ""))
            target_status = clean_ui_text(target.get("target_status") or target.get("status", ""))
            data = target.get("target_data") or {}
            headers = data.get("headers") or []
            data_rows_list = data.get("rows") or []
            average_row = data.get("average_row")

            base = {
                "scraped_date": record.get("scraped_date", ""),
            "hirasmus_id": record.get("detail", {}).get("hirasmus_id", program.get("id")),
            "hirasmus_parent_id": record.get("detail", {}).get("hirasmus_parent_id", ""),
            "hirasmus_template_id": record.get("detail", {}).get("hirasmus_template_id", ""),
            "instructions_all": normalize_json_value(((tabs.get("Instructions") or {}).get("by_audience") or {}).get("ALL")),
            "instructions_professionals": normalize_json_value(((tabs.get("Instructions") or {}).get("by_audience") or {}).get("PROFESSIONALS")),
            "abc_groups_json": normalize_json_value((tabs.get("Targets") or {}).get("abc_groups")),
            "mastery_workflow_detail_json": normalize_json_value((tabs.get("Treatment") or {}).get("mastery_workflow_detail")),
            "prompt_level_detail_json": normalize_json_value((tabs.get("Data Recording") or {}).get("prompt_level_detail")),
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
            "hirasmus_id": record.get("detail", {}).get("hirasmus_id", program.get("id")),
            "hirasmus_parent_id": record.get("detail", {}).get("hirasmus_parent_id", ""),
            "hirasmus_template_id": record.get("detail", {}).get("hirasmus_template_id", ""),
            "instructions_all": normalize_json_value(((tabs.get("Instructions") or {}).get("by_audience") or {}).get("ALL")),
            "instructions_professionals": normalize_json_value(((tabs.get("Instructions") or {}).get("by_audience") or {}).get("PROFESSIONALS")),
            "abc_groups_json": normalize_json_value((tabs.get("Targets") or {}).get("abc_groups")),
            "mastery_workflow_detail_json": normalize_json_value((tabs.get("Treatment") or {}).get("mastery_workflow_detail")),
            "prompt_level_detail_json": normalize_json_value((tabs.get("Data Recording") or {}).get("prompt_level_detail")),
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


def save_xlsx(
    program_rows: list[dict[str, Any]],
    target_rows_data: list[dict[str, Any]],
    target_settings_data: list[dict[str, Any]] | None = None,
    target_data: list[dict[str, Any]] | None = None,
) -> None:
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
        "introduction_date": 16,
        "target_type": 22,
        "target_status": 18,
        "prompt_level_template": 34,
        "measurement": 24,
        "mastery_workflow": 45,
        "data_table_json": 60,
        "sub_targets_json": 60,
    }
    target_settings_widths = {
        "client_name": 24,
        "program_name": 34,
        "target_label": 42,
        "measurement": 24,
        "prompt_level_template_name": 34,
        "mastery_workflow_name": 45,
        "prompt_level_template_json": 60,
        "mastery_workflow_json": 60,
        "customize_workflow_json": 60,
    }
    target_data_widths = {
        "client_name": 24, "program_name": 34, "target_label": 42,
        "target_type": 22, "target_status": 18, "row_type": 12,
        "Date": 14, "Session": 20, "Trials": 12,
        "Min Trial Count": 16, "Percent Correct": 18,
    }

    if program_rows:
        write_sheet(wb, "Programs", program_rows, program_widths)
    if target_rows_data:
        write_sheet(wb, "Targets", target_rows_data, target_widths)
    if target_settings_data:
        write_sheet(wb, "Target Settings", target_settings_data, target_settings_widths)
    if target_data:
        write_sheet(wb, "Target Data", target_data, target_data_widths)

    EXCEL_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_XLSX)
    print(f"Saved XLSX: {OUTPUT_XLSX.resolve()}")


def save_json(data: Any, path: Path, label: str) -> None:
    temp_path = path.with_suffix(path.suffix + ".tmp")
    with temp_path.open("w", encoding="utf-8", newline="\n") as f:
        json.dump(data, f, indent=2, ensure_ascii=False, default=str)
    os.replace(temp_path, path)
    print(f"Saved {label}: {path.resolve()}")


def save_outputs(records: list[dict[str, Any]]) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    temp_json = OUTPUT_JSON.with_suffix(OUTPUT_JSON.suffix + ".tmp")
    with temp_json.open("w", encoding="utf-8", newline="\n") as f:
        json.dump(records, f, indent=2, ensure_ascii=False, default=str)
    os.replace(temp_json, OUTPUT_JSON)

    print(f"Saved JSON: {OUTPUT_JSON.resolve()}")
    rows = flat_rows(records)
    targets = target_rows(records)
    target_settings = target_settings_rows(records)
    target_json = target_json_records(records)
    tdata = target_data_rows(records)
    save_json(target_json, OUTPUT_TARGETS_JSON, "target JSON")
    save_csv(rows, OUTPUT_CSV, "program CSV")
    save_csv(targets, OUTPUT_TARGETS_CSV, "target CSV")
    save_csv(target_settings, OUTPUT_TARGET_SETTINGS_CSV, "target settings CSV")
    save_csv(tdata, OUTPUT_TARGET_DATA_CSV, "target data CSV")
    if rows or targets or target_settings or tdata:
        save_xlsx(rows, targets, target_settings, tdata)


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

















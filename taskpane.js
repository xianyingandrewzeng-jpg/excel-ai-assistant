/* global Office, Excel */

// ── State ──────────────────────────────────────────────────────────
let apiKey = '';
let model  = 'claude-haiku-4-5-20251001';

// ── Boot ───────────────────────────────────────────────────────────
Office.onReady(() => {
  apiKey = localStorage.getItem('excel_ai_key') || '';
  model  = localStorage.getItem('excel_ai_model') || 'claude-haiku-4-5-20251001';

  if (apiKey) showApp();
  bindEvents();
});

function showApp() {
  document.getElementById('apiGate').classList.add('hidden');
  document.getElementById('app').classList.remove('hidden');
  document.getElementById('modelSelect').value = model;
  refreshAllContext();
}

// ── Event Binding ──────────────────────────────────────────────────
function bindEvents() {
  // API Gate
  document.getElementById('gateSubmit').addEventListener('click', handleGateSubmit);
  document.getElementById('gateApiKey').addEventListener('keydown', e => {
    if (e.key === 'Enter') handleGateSubmit();
  });

  // Settings
  document.getElementById('settingsBtn').addEventListener('click', () => {
    const panel = document.getElementById('settingsPanel');
    panel.classList.toggle('hidden');
    if (!panel.classList.contains('hidden')) {
      document.getElementById('apiKeyInput').value = apiKey;
    }
  });
  document.getElementById('saveSettings').addEventListener('click', saveSettings);

  // Tabs
  document.querySelectorAll('.tab').forEach(tab => {
    tab.addEventListener('click', () => switchTab(tab.dataset.tab));
  });

  // Formula Generator
  document.querySelectorAll('.ex-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.getElementById('formulaPrompt').value = btn.dataset.text;
      document.getElementById('formulaPrompt').focus();
    });
  });
  document.getElementById('generateFormula').addEventListener('click', generateFormula);
  document.getElementById('formulaPrompt').addEventListener('keydown', e => {
    if (e.key === 'Enter' && e.ctrlKey) generateFormula();
  });
  document.getElementById('copyFormula').addEventListener('click', () => {
    const f = document.getElementById('formulaOutput').textContent;
    navigator.clipboard.writeText(f).then(() => toast('Copied to clipboard!', 'success'));
  });
  document.getElementById('insertFormula').addEventListener('click', insertFormula);

  // Explain
  document.getElementById('refreshCell').addEventListener('click', refreshCellContext);
  document.getElementById('explainFormula').addEventListener('click', explainFormula);

  // Insights
  document.getElementById('refreshRange').addEventListener('click', refreshRangeContext);
  document.getElementById('analyzeData').addEventListener('click', analyzeData);

  // Clean
  document.getElementById('refreshCleanRange').addEventListener('click', refreshRangeContext);
  document.getElementById('suggestClean').addEventListener('click', suggestClean);
}

// ── Auth ───────────────────────────────────────────────────────────
function handleGateSubmit() {
  const key = document.getElementById('gateApiKey').value.trim();
  if (!key.startsWith('sk-ant-')) {
    toast('Please enter a valid Anthropic API key (starts with sk-ant-)');
    return;
  }
  apiKey = key;
  localStorage.setItem('excel_ai_key', key);
  showApp();
}

function saveSettings() {
  const key = document.getElementById('apiKeyInput').value.trim();
  const mdl = document.getElementById('modelSelect').value;
  if (key && key !== '•'.repeat(key.length)) {
    if (!key.startsWith('sk-ant-')) { toast('Invalid API key format'); return; }
    apiKey = key;
    localStorage.setItem('excel_ai_key', key);
  }
  model = mdl;
  localStorage.setItem('excel_ai_model', mdl);
  document.getElementById('settingsPanel').classList.add('hidden');
  toast('Settings saved!', 'success');
}

// ── Tab Switching ──────────────────────────────────────────────────
function switchTab(name) {
  document.querySelectorAll('.tab').forEach(t => t.classList.toggle('active', t.dataset.tab === name));
  document.querySelectorAll('.tab-content').forEach(c => {
    c.classList.toggle('active', c.id === 'tab-' + name);
  });
  refreshAllContext();
}

// ── Context Refreshers ─────────────────────────────────────────────
async function refreshAllContext() {
  await Promise.allSettled([refreshCellContext(), refreshRangeContext()]);
}

async function refreshCellContext() {
  try {
    await Excel.run(async ctx => {
      const cell = ctx.workbook.getActiveCell();
      cell.load(['address', 'formulas', 'values']);
      await ctx.sync();

      document.getElementById('activeCellAddr').textContent = cell.address;
      const f = cell.formulas[0][0];
      document.getElementById('activeCellFormula').textContent =
        (f && String(f).startsWith('=')) ? f : '(no formula)';
    });
  } catch {
    document.getElementById('activeCellAddr').textContent = 'n/a';
    document.getElementById('activeCellFormula').textContent = '—';
  }
}

async function refreshRangeContext() {
  try {
    await Excel.run(async ctx => {
      const range = ctx.workbook.getSelectedRange();
      range.load(['address', 'rowCount', 'columnCount']);
      await ctx.sync();

      const label = `${range.address} (${range.rowCount}r × ${range.columnCount}c)`;
      document.getElementById('selectedRange').textContent = label;
      document.getElementById('cleanRange').textContent = label;
    });
  } catch {
    document.getElementById('selectedRange').textContent = 'n/a';
    document.getElementById('cleanRange').textContent = 'n/a';
  }
}

// ── Formula Generator ──────────────────────────────────────────────
async function generateFormula() {
  const prompt = document.getElementById('formulaPrompt').value.trim();
  if (!prompt) { toast('Describe what formula you need first'); return; }

  let cellAddr = 'A1';
  let headers  = '';

  try {
    await Excel.run(async ctx => {
      const cell = ctx.workbook.getActiveCell();
      cell.load('address');
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      const used  = sheet.getUsedRange(true);
      used.load(['rowCount', 'columnCount']);
      await ctx.sync();

      cellAddr = cell.address;
      if (used.rowCount > 0 && used.columnCount > 0) {
        const headerRow = used.getRow(0);
        headerRow.load('values');
        await ctx.sync();
        headers = (headerRow.values[0] || []).filter(v => v !== '' && v !== null).join(', ');
      }
    });
  } catch { /* no sheet context — proceed anyway */ }

  const system = [
    'You are an expert Excel formula engineer. Produce correct, efficient formulas.',
    `Active cell: ${cellAddr}`,
    headers ? `Sheet column headers: ${headers}` : '',
    '',
    'Reply in EXACTLY this format — no markdown fences, no extra text:',
    'FORMULA: =YOUR_FORMULA_HERE',
    'EXPLANATION: One sentence describing what it does.'
  ].filter(Boolean).join('\n');

  loading(true);
  try {
    const raw = await callClaude(system, prompt);
    const fMatch = raw.match(/FORMULA:\s*(.+)/i);
    const eMatch = raw.match(/EXPLANATION:\s*(.+)/i);

    let formula = fMatch ? fMatch[1].trim() : null;
    if (!formula) {
      // Fallback: grab first line starting with =
      formula = raw.split('\n').map(l => l.trim()).find(l => l.startsWith('=')) || null;
    }

    if (formula) {
      document.getElementById('formulaOutput').textContent = formula;
      document.getElementById('formulaExplanation').textContent = eMatch ? eMatch[1].trim() : '';
      document.getElementById('formulaResult').classList.remove('hidden');
    } else {
      toast('Could not parse a formula — try rephrasing your request');
    }
  } catch (e) {
    toast(e.message);
  } finally {
    loading(false);
  }
}

async function insertFormula() {
  const formula = document.getElementById('formulaOutput').textContent.trim();
  if (!formula) return;
  try {
    await Excel.run(async ctx => {
      const cell = ctx.workbook.getActiveCell();
      cell.formulas = [[formula]];
      await ctx.sync();
    });
    toast('Formula inserted into active cell!', 'success');
  } catch (e) {
    toast('Could not insert: ' + e.message);
  }
}

// ── Formula Explainer ──────────────────────────────────────────────
async function explainFormula() {
  await refreshCellContext();
  const formula = document.getElementById('activeCellFormula').textContent;

  if (!formula || formula === '(no formula)' || formula === '—') {
    toast('Select a cell that contains a formula, then click ↻ Refresh.');
    return;
  }

  loading(true);
  try {
    const text = await callClaude(
      'You are an Excel expert helping business users understand spreadsheet formulas. ' +
      'Explain the formula clearly in plain English (no jargon). ' +
      'Structure your answer as: (1) what the formula does overall, (2) what each main part does. ' +
      'Keep it under 6 sentences.',
      `Explain this Excel formula: ${formula}`
    );
    document.getElementById('explainOutput').textContent = text;
    document.getElementById('explainResult').classList.remove('hidden');
  } catch (e) {
    toast(e.message);
  } finally {
    loading(false);
  }
}

// ── Data Insights ──────────────────────────────────────────────────
async function analyzeData() {
  const { data, address, error } = await getSelectionData(500);
  if (error) { toast(error); return; }

  loading(true);
  try {
    const text = await callClaude(
      'You are a sharp business data analyst. Analyze the Excel data and respond in HTML using only ' +
      '<h4>, <ul>, <li>, <p>, <code> tags (no <html>/<body>/<style> tags). ' +
      'Include these sections: <h4>Summary</h4>, <h4>Key Statistics</h4>, ' +
      '<h4>Patterns &amp; Trends</h4>, <h4>Recommendations</h4>. Be concise and actionable.',
      `Analyze this Excel data from range ${address}:\n\n${data}`
    );
    document.getElementById('insightsOutput').innerHTML = sanitizeHtml(text);
    document.getElementById('insightsResult').classList.remove('hidden');
  } catch (e) {
    toast(e.message);
  } finally {
    loading(false);
  }
}

// ── Data Cleaner ───────────────────────────────────────────────────
async function suggestClean() {
  const { data, address, error } = await getSelectionData(500);
  if (error) { toast(error); return; }

  loading(true);
  try {
    const text = await callClaude(
      'You are a data quality expert for Excel. Analyze the data for issues and respond in HTML using only ' +
      '<h4>, <ul>, <li>, <p>, <code> tags. Include: ' +
      '<h4>Issues Found</h4> (specific problems with column/row references), ' +
      '<h4>Suggested Fixes</h4> (Excel functions to fix each issue — use <code> for formulas), ' +
      '<h4>Quick Win Formulas</h4> (ready-to-paste formulas for the most common fixes). ' +
      'Be specific and practical.',
      `Check this Excel data from range ${address} for data quality problems:\n\n${data}`
    );
    document.getElementById('cleanOutput').innerHTML = sanitizeHtml(text);
    document.getElementById('cleanResult').classList.remove('hidden');
  } catch (e) {
    toast(e.message);
  } finally {
    loading(false);
  }
}

// ── Helpers ────────────────────────────────────────────────────────
async function getSelectionData(maxCells) {
  try {
    let data, address;
    await Excel.run(async ctx => {
      const range = ctx.workbook.getSelectedRange();
      range.load(['address', 'values', 'rowCount', 'columnCount']);
      await ctx.sync();

      const count = range.rowCount * range.columnCount;
      if (count > maxCells) {
        throw new Error(`Selection has ${count} cells. Please select up to ${maxCells} cells.`);
      }
      if (count === 0) throw new Error('No cells selected.');

      address = range.address;
      data = range.values
        .map(row => row.map(v => (v === null || v === undefined) ? '' : v).join('\t'))
        .join('\n');
    });
    if (!data.trim()) return { error: 'The selected range appears to be empty.' };
    return { data, address };
  } catch (e) {
    return { error: e.message };
  }
}

function sanitizeHtml(html) {
  // Only allow safe tags — strip anything else
  const allowed = new Set(['h4','ul','li','p','code','strong','em','br']);
  const div = document.createElement('div');
  div.innerHTML = html;

  function walk(node) {
    if (node.nodeType === Node.TEXT_NODE) return;
    if (node.nodeType === Node.ELEMENT_NODE) {
      if (!allowed.has(node.tagName.toLowerCase())) {
        node.replaceWith(...node.childNodes);
        return;
      }
      // Remove all attributes except harmless ones
      [...node.attributes].forEach(attr => node.removeAttribute(attr.name));
    }
    [...node.childNodes].forEach(walk);
  }
  walk(div);
  return div.innerHTML;
}

// ── Claude API ─────────────────────────────────────────────────────
async function callClaude(system, userMessage) {
  const res = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01',
      'anthropic-dangerous-direct-browser-access': 'true'
    },
    body: JSON.stringify({
      model,
      max_tokens: 1024,
      system,
      messages: [{ role: 'user', content: userMessage }]
    })
  });

  if (!res.ok) {
    let msg = `API error ${res.status}`;
    try { msg = (await res.json()).error?.message || msg; } catch {}
    if (res.status === 401) throw new Error('Invalid API key. Update it in Settings ⚙');
    if (res.status === 429) throw new Error('Rate limit hit — wait a moment and try again.');
    if (res.status === 400) throw new Error('Bad request: ' + msg);
    throw new Error(msg);
  }

  const json = await res.json();
  return json.content[0].text;
}

// ── UI Utilities ───────────────────────────────────────────────────
function loading(show) {
  document.getElementById('loading').classList.toggle('hidden', !show);
}

function toast(message, type = 'error') {
  document.querySelectorAll('.toast').forEach(t => t.remove());
  const el = document.createElement('div');
  el.className = `toast ${type}`;
  el.textContent = message;
  document.body.appendChild(el);
  setTimeout(() => el.remove(), 3800);
}

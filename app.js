/* HomeFinance phone app.
 *
 * The screens mirror the desktop GUI in app.py. All workbook logic runs in
 * the browser with Pyodide: bridge.py loads the real app.py from the
 * repository and calls its WorkbookManager. After each change the workbook
 * is committed back to GitHub through the GitHub API, using a fine-grained
 * token that is stored only in this browser (localStorage).
 */
'use strict';

const PYODIDE_VERSION = '0.27.7';
const PYODIDE_URL = `https://cdn.jsdelivr.net/pyodide/v${PYODIDE_VERSION}/full/`;
const WHEELS = ['vendor/et_xmlfile-2.0.0-py3-none-any.whl', 'vendor/openpyxl-3.1.5-py2.py3-none-any.whl'];
const XLSX_PATH = 'HomeFinanceExcel.xlsx';
const APP_PATH = 'app.py';
const WORK_XLSX = '/work/HomeFinanceExcel.xlsx';
const DEFAULTS = { owner: 'alonw11', repo: 'HomeFinance', branch: '' };

const $ = (id) => document.getElementById(id);

const app = {
  py: null,
  bridge: null,
  state: null,
  sha: null,
  branch: null,
  selectedMonth: null,
  selectedYear: null,
  selectedRow: null,
  selectedButton: null,
  currentChartIndex: 0,
  unsaved: false,
  unsavedMessages: [],
  hidden: { visible: [], hidden: [], selVisible: new Set(), selHidden: new Set() },
};

/* ------------------------------------------------------------------ */
/* Settings                                                            */
/* ------------------------------------------------------------------ */

function settings() {
  return {
    token: localStorage.getItem('hf_token') || '',
    owner: localStorage.getItem('hf_owner') || DEFAULTS.owner,
    repo: localStorage.getItem('hf_repo') || DEFAULTS.repo,
    branch: localStorage.getItem('hf_branch') || DEFAULTS.branch,
  };
}

function openSettings(canGoBack) {
  const s = settings();
  $('set-token').value = s.token;
  $('set-owner').value = s.owner;
  $('set-repo').value = s.repo;
  $('set-branch').value = s.branch;
  $('btn-settings-back').classList.toggle('hidden', !canGoBack);
  showScreen('settings');
}

/* ------------------------------------------------------------------ */
/* GitHub API                                                          */
/* ------------------------------------------------------------------ */

class GitHubError extends Error {
  constructor(status, message) { super(message); this.status = status; }
}

async function gh(path, options = {}) {
  const s = settings();
  const url = `https://api.github.com/repos/${encodeURIComponent(s.owner)}/${encodeURIComponent(s.repo)}${path}`;
  const response = await fetch(url, {
    ...options,
    cache: 'no-store',
    headers: {
      Accept: 'application/vnd.github+json',
      Authorization: `Bearer ${s.token}`,
      'X-GitHub-Api-Version': '2022-11-28',
      ...(options.headers || {}),
    },
  });
  if (!response.ok) {
    let detail = '';
    try { detail = (await response.json()).message || ''; } catch (_) { /* ignore */ }
    throw new GitHubError(response.status, explainGitHubError(response.status, detail));
  }
  return response;
}

function explainGitHubError(status, detail) {
  if (status === 401) return 'GitHub did not accept the token. Check it in Settings (⚙).';
  if (status === 403) return `GitHub refused the request. The token may be missing "Contents: Read and write" for this repository. (${detail})`;
  if (status === 404) return 'Repository or file not found. Check the owner, repository and that the token has access to it.';
  if (status === 409 || status === 422) return 'The file changed in GitHub since it was loaded.';
  return `GitHub error ${status}: ${detail}`;
}

async function resolveBranch() {
  const s = settings();
  if (s.branch) return s.branch;
  const info = await (await gh('')).json();
  return info.default_branch;
}

function base64ToBytes(b64) {
  const binary = atob(b64.replace(/\s/g, ''));
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

function bytesToBase64(bytes) {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

async function getFile(path) {
  const ref = encodeURIComponent(app.branch);
  const meta = await (await gh(`/contents/${path}?ref=${ref}`)).json();
  let bytes;
  if (meta.content) {
    bytes = base64ToBytes(meta.content);
  } else {
    const raw = await gh(`/contents/${path}?ref=${ref}`, { headers: { Accept: 'application/vnd.github.raw' } });
    bytes = new Uint8Array(await raw.arrayBuffer());
  }
  return { bytes, sha: meta.sha };
}

async function putXlsx(message) {
  const bytes = app.py.FS.readFile(WORK_XLSX);
  const body = { message, content: bytesToBase64(bytes), sha: app.sha, branch: app.branch };
  const result = await (await gh(`/contents/${XLSX_PATH}`, { method: 'PUT', body: JSON.stringify(body) })).json();
  app.sha = result.content.sha;
}

/* ------------------------------------------------------------------ */
/* Python engine                                                       */
/* ------------------------------------------------------------------ */

function loadScript(src) {
  return new Promise((resolve, reject) => {
    const el = document.createElement('script');
    el.src = src;
    el.onload = resolve;
    el.onerror = () => reject(new Error(`Could not load ${src}. Check the internet connection.`));
    document.head.appendChild(el);
  });
}

async function startEngine() {
  if (app.py) return;
  setLoading('Loading the Python engine (first time can take a little while)…');
  await loadScript(`${PYODIDE_URL}pyodide.js`);
  const py = await window.loadPyodide({ indexURL: PYODIDE_URL });
  setLoading('Loading Excel support…');
  await py.loadPackage(WHEELS.map((w) => new URL(w, location.href).href));
  const bridgeSource = await (await fetch('bridge.py', { cache: 'no-cache' })).text();
  py.FS.mkdirTree('/work');
  py.FS.writeFile('/work/bridge.py', bridgeSource);
  py.runPython("import sys\nif '/work' not in sys.path: sys.path.insert(0, '/work')");
  app.py = py;
  app.bridge = py.pyimport('bridge');
}

function call(fn, ...args) {
  const result = app.bridge[fn](...args);
  return JSON.parse(result);
}

async function loadFromGitHub() {
  setLoading('Reading the workbook from GitHub…');
  app.branch = await resolveBranch();
  const [xlsx, source] = await Promise.all([getFile(XLSX_PATH), getFile(APP_PATH)]);
  app.py.FS.writeFile(WORK_XLSX, xlsx.bytes);
  app.sha = xlsx.sha;
  const sourceText = new TextDecoder('utf-8').decode(source.bytes);
  call('load_app_source', sourceText);
  app.state = call('open_workbook');
  app.unsaved = false;
  app.unsavedMessages = [];
  updateSaveIndicator();
}

function refreshState() {
  app.state = call('state');
}

/* ------------------------------------------------------------------ */
/* Running an action and saving it to GitHub                           */
/* ------------------------------------------------------------------ */

function isConflict(err) {
  return err instanceof GitHubError && (err.status === 409 || err.status === 422);
}

async function save(message) {
  const fullMessage = app.unsavedMessages.length ? [...app.unsavedMessages, message].join('\n') : message;
  try {
    await putXlsx(fullMessage);
    app.unsaved = false;
    app.unsavedMessages = [];
    updateSaveIndicator();
    return true;
  } catch (err) {
    if (isConflict(err)) throw err;
    app.unsaved = true;
    if (!app.unsavedMessages.includes(message)) app.unsavedMessages.push(message);
    updateSaveIndicator();
    notify('Not saved to GitHub', `The change is kept on this phone but was not saved to GitHub yet.\n${err.message}\nTap "Retry save" at the bottom.`, 'warning');
    return false;
  }
}

/** Run a bridge action; if it changed the workbook, commit it. */
async function runAction(fn, args, { replayOnConflict = true, quiet = false } = {}) {
  const result = call(fn, ...args);
  if (!result.ok) {
    notify(result.title, result.message, result.icon);
    return null;
  }
  if (result.commit && result.changed !== false) {
    showBusy('Saving to GitHub…');
    try {
      await save(result.commit);
    } catch (err) {
      if (!isConflict(err)) throw err;
      // Someone (the desktop app or another phone) saved a newer file.
      showBusy('The file changed in GitHub. Loading the latest version…');
      await loadFromGitHub();
      if (!replayOnConflict) {
        hideBusy();
        notify('Reloaded', 'The file changed in GitHub, so the latest version was loaded. Please try again.', 'warning');
        return null;
      }
      const again = call(fn, ...args);
      if (!again.ok) {
        hideBusy();
        notify(again.title, again.message, again.icon);
        return null;
      }
      showBusy('Saving to GitHub…');
      await save(again.commit);
      Object.assign(result, again);
    } finally {
      hideBusy();
    }
  }
  refreshState();
  if (result.status) setStatus(result.status + (app.unsaved ? ' (not saved yet)' : ''));
  if (!quiet && result.title) notify(result.title, result.message, iconFor(result.title));
  return result;
}

function iconFor(title) {
  return ['Success', 'Saved', 'Undone'].includes(title) ? 'check' : 'info';
}

/* ------------------------------------------------------------------ */
/* UI helpers                                                          */
/* ------------------------------------------------------------------ */

function showScreen(name) {
  document.querySelectorAll('.screen').forEach((el) => el.classList.remove('active'));
  $(`screen-${name}`).classList.add('active');
  window.scrollTo(0, 0);
}

function setLoading(text) {
  $('loading-text').textContent = text;
  showScreen('loading');
}

function setStatus(text) { $('status-text').textContent = text; }

function updateSaveIndicator() {
  $('btn-retry-save').classList.toggle('hidden', !app.unsaved);
}

const ICONS = { info: 'ℹ️', check: '✅', warning: '⚠️', cancel: '⛔' };
let modalResolve = null;

function notify(title, message, icon = 'info') {
  $('modal-icon').textContent = ICONS[icon] || ICONS.info;
  $('modal-title').textContent = title;
  $('modal-message').textContent = message;
  $('modal').classList.remove('hidden');
  return new Promise((resolve) => { modalResolve = resolve; });
}

function closeModal() {
  $('modal').classList.add('hidden');
  if (modalResolve) { modalResolve(); modalResolve = null; }
}

function showBusy(text) { $('busy-text').textContent = text; $('busy').classList.remove('hidden'); }
function hideBusy() { $('busy').classList.add('hidden'); }

function makeButton(text, onClick, extraClass = '') {
  const b = document.createElement('button');
  b.className = `btn ${extraClass}`.trim();
  b.textContent = text;
  b.dir = 'auto';
  b.addEventListener('click', onClick);
  return b;
}

function formatAmount(value) {
  const n = Number(value);
  if (Number.isInteger(n)) return String(n);
  return n.toFixed(10).replace(/0+$/, '').replace(/\.$/, '');
}

async function guarded(fn) {
  try {
    await fn();
  } catch (err) {
    hideBusy();
    console.error(err);
    notify('Error', err.message || String(err), 'cancel');
  }
}

/* ------------------------------------------------------------------ */
/* Welcome screen                                                      */
/* ------------------------------------------------------------------ */

function buildWelcome() {
  const s = app.state;
  if (!app.selectedMonth) app.selectedMonth = s.default_month;
  if (!app.selectedYear) app.selectedYear = s.default_year;

  const month = $('sel-month');
  month.innerHTML = '';
  s.months.forEach((m) => month.add(new Option(m, m)));
  month.value = app.selectedMonth;

  const year = $('sel-year');
  year.innerHTML = '';
  const choices = new Set(s.year_choices);
  choices.add(app.selectedYear);
  [...choices].sort((a, b) => a - b).forEach((y) => year.add(new Option(String(y), String(y))));
  year.value = String(app.selectedYear);

  const box = $('workspace-status');
  box.innerHTML = '';
  const cfg = settings();
  const fileLine = document.createElement('div');
  fileLine.className = 'line ltr';
  fileLine.textContent = `File: ${cfg.owner}/${cfg.repo}/${XLSX_PATH} (${app.branch})`;
  box.appendChild(fileLine);
  const yearsLine = document.createElement('div');
  yearsLine.className = 'line ltr';
  yearsLine.textContent = `Existing years: ${s.years.join(', ')}`;
  box.appendChild(yearsLine);
  for (const [title, description] of s.main_descriptions) {
    const t = document.createElement('div');
    t.className = 'line proc-title';
    t.textContent = title;
    const d = document.createElement('div');
    d.className = 'line proc-desc';
    d.textContent = description;
    box.append(t, d, document.createElement('hr'));
  }
}

function readWelcomeSelection() {
  app.selectedMonth = $('sel-month').value;
  app.selectedYear = parseInt($('sel-year').value, 10);
}

async function ensureYearReady() {
  const result = await runAction('ensure_year', [app.selectedYear], { quiet: true });
  return result !== null;
}

async function openEntry() {
  readWelcomeSelection();
  if (!(await ensureYearReady())) return;
  buildEntry();
  showScreen('entry');
}

async function openChart() {
  readWelcomeSelection();
  if (!(await ensureYearReady())) return;
  refreshChart();
  showScreen('chart');
}

function openExcel() {
  const bytes = app.py.FS.readFile(WORK_XLSX);
  const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = XLSX_PATH;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

/* ------------------------------------------------------------------ */
/* Data entry screen                                                   */
/* ------------------------------------------------------------------ */

function buildEntry() {
  app.selectedRow = null;
  app.selectedButton = null;
  $('entry-selection').textContent = 'No item selected';
  $('entry-title').textContent = `Data Entry - ${app.selectedMonth} ${app.selectedYear}`;

  const catSelect = $('new-item-category');
  const previous = catSelect.value;
  catSelect.innerHTML = '';
  app.state.categories.forEach((c) => catSelect.add(new Option(c.name, c.name)));
  if (app.state.categories.some((c) => c.name === previous)) catSelect.value = previous;

  const grid = $('entry-grid');
  grid.innerHTML = '';
  for (const category of app.state.categories) {
    const card = document.createElement('div');
    card.className = 'category';
    const h = document.createElement('h3');
    h.textContent = category.name;
    h.dir = 'rtl';
    const items = document.createElement('div');
    items.className = 'items';
    for (const item of category.items) {
      let button;
      if (category.name === 'בית' && item.label === 'כללי') {
        button = makeButton(item.label, () => openKlaliDialog(item.row));
      } else {
        button = makeButton(item.label, () => selectItem(item.row, category.name, button));
      }
      items.appendChild(button);
    }
    card.append(h, items);
    grid.appendChild(card);
  }
}

function selectItem(row, categoryName, button) {
  if (app.selectedButton) {
    app.selectedButton.classList.remove('selected');
    app.selectedButton.classList.add('was-selected');
  }
  app.selectedRow = row;
  app.selectedButton = button;
  button.classList.remove('was-selected');
  button.classList.add('selected');
  const label = app.state.categories.flatMap((c) => c.items).find((i) => i.row === row)?.label || '';
  $('entry-selection').textContent = `Selected: ${label} | Category: ${categoryName}`;
  $('amount').focus();
}

async function confirmEntry() {
  if (app.selectedRow === null) {
    notify('Missing selection', 'Select an item before confirming.', 'warning');
    return;
  }
  const result = await runAction('confirm', [app.selectedRow, app.selectedYear, app.selectedMonth, $('amount').value]);
  if (result) $('amount').value = '';
}

async function undoEntry() {
  const result = await runAction('undo', [], { replayOnConflict: false });
  if (result) buildEntry();
}

function toggleAdmin() {
  $('admin').classList.toggle('hidden');
  if (!$('admin').classList.contains('hidden')) $('admin').scrollIntoView({ behavior: 'smooth', block: 'center' });
}

async function createItem() {
  const result = await runAction('create_item', [$('new-item-category').value, $('new-item').value]);
  if (result) {
    $('new-item').value = '';
    $('admin').classList.add('hidden');
    buildEntry();
  }
}

/* כללי dialog (EntryFrame.open_klali_dialog) */
let klaliRow = null;

function openKlaliDialog(row) {
  klaliRow = row;
  $('klali-year').textContent = `Year: ${app.selectedYear}`;
  $('klali-month').textContent = `Month: ${app.selectedMonth}`;
  $('klali-amount').textContent = $('amount').value.trim() || '(enter amount in the main field)';
  const notes = $('klali-notes');
  notes.innerHTML = '';
  notes.add(new Option('', ''));
  app.state.klali_notes.forEach((n) => notes.add(new Option(n, n)));
  $('klali-note').value = '';
  $('klali').classList.remove('hidden');
}

function closeKlali() { $('klali').classList.add('hidden'); }

async function submitKlali() {
  const args = [klaliRow, app.selectedYear, app.selectedMonth, $('amount').value, $('klali-note').value];
  const result = await runAction('add_klali', args);
  if (result) {
    $('amount').value = '';
    closeKlali();
  }
}

/* ------------------------------------------------------------------ */
/* Chart screen (ChartFrame)                                           */
/* ------------------------------------------------------------------ */

const CHART_LABELS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December', 'Current Year Average', 'Previous Year Average'];
const CHART_COLORS = Array(12).fill('#4a90e2').concat(['#2ecc71', '#f39c12']);

function refreshChart() {
  const rows = app.state.chart_rows;
  if (!rows.length) { $('chart').innerHTML = ''; return; }
  if (app.currentChartIndex >= rows.length || app.currentChartIndex === 0) {
    app.currentChartIndex = call('best_chart_index', app.selectedYear).index;
  }
  renderChart();
}

function renderChart() {
  const info = app.state.chart_rows[app.currentChartIndex];
  const year = app.selectedYear;
  const data = call('chart', info.row, year);
  const values = data.values.concat([data.current_average, data.previous_average]);

  $('chart-row-label').textContent = info.label;
  let subtitle = `Current year: ${year} | Current average: ${formatAmount(data.current_average)}`;
  if (data.previous_year !== null) subtitle += ` | Previous year average (${data.previous_year}): ${formatAmount(data.previous_average)}`;
  $('chart-subtitle').textContent = subtitle;

  drawBars($('chart'), `${info.label} | ${year}`, values);
}

function niceStep(max) {
  const raw = max / 5;
  const mag = Math.pow(10, Math.floor(Math.log10(raw || 1)));
  const norm = raw / mag;
  return (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10) * mag;
}

function drawBars(container, title, values) {
  const W = Math.max(320, container.clientWidth || 360);
  const H = Math.round(Math.min(520, Math.max(380, W * 0.8)));
  const m = { top: 44, right: 8, bottom: 118, left: 46 };
  const plotW = W - m.left - m.right;
  const plotH = H - m.top - m.bottom;
  const maxV = Math.max(...values, 0);
  const minV = Math.min(...values, 0);
  const step = niceStep(Math.max(maxV - minV, 1));
  const top = Math.ceil((maxV * 1.12) / step) * step || step;
  const bottom = Math.floor(minV / step) * step;
  const y = (v) => m.top + plotH - ((v - bottom) / (top - bottom)) * plotH;
  const slot = plotW / values.length;
  const barW = slot * 0.68;
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.setAttribute('viewBox', `0 0 ${W} ${H}`);
  const el = (tag, attrs, text) => {
    const e = document.createElementNS(ns, tag);
    for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v);
    if (text !== undefined) e.textContent = text;
    svg.appendChild(e);
    return e;
  };

  el('text', { x: W - 6, y: 26, 'text-anchor': 'end', 'font-size': 18, 'font-weight': 700, direction: 'rtl', 'unicode-bidi': 'plaintext' }, title);

  for (let v = bottom; v <= top + 1e-9; v += step) {
    el('line', { x1: m.left, x2: W - m.right, y1: y(v), y2: y(v), class: 'grid' });
    el('text', { x: m.left - 4, y: y(v) + 4, 'text-anchor': 'end', 'font-size': 11 }, formatAmount(Math.round(v * 100) / 100));
  }
  el('line', { x1: m.left, x2: W - m.right, y1: y(0), y2: y(0), class: 'axis' });

  const vertical = barW < 34;
  values.forEach((v, i) => {
    const x = m.left + slot * i + (slot - barW) / 2;
    const y0 = y(Math.max(v, 0));
    const h = Math.abs(y(v) - y(0));
    el('rect', { x, y: y0, width: barW, height: Math.max(h, 0), fill: CHART_COLORS[i], rx: 2 });
    const cx = x + barW / 2;
    const label = formatAmount(Math.round(v * 100) / 100);
    if (vertical) {
      el('text', { x: cx + 3.5, y: y0 - 4, 'font-size': 10, transform: `rotate(-90 ${cx + 3.5} ${y0 - 4})` }, label);
    } else {
      el('text', { x: cx, y: y0 - 5, 'text-anchor': 'middle', 'font-size': 11 }, label);
    }
    const ly = m.top + plotH + 12;
    el('text', { x: cx, y: ly, 'text-anchor': 'end', 'font-size': 11, transform: `rotate(-45 ${cx} ${ly})` }, CHART_LABELS[i]);
  });

  container.innerHTML = '';
  container.appendChild(svg);
}

function moveChart(delta) {
  const n = app.state.chart_rows.length;
  if (!n) return;
  app.currentChartIndex = (app.currentChartIndex + delta + n) % n;
  renderChart();
}

/* ------------------------------------------------------------------ */
/* Hidden manager screen (HiddenManagerFrame)                          */
/* ------------------------------------------------------------------ */

function openHiddenManager() {
  const data = call('hidden_data');
  app.hidden.visible = data.visible;
  app.hidden.hidden = data.hidden;
  app.hidden.selVisible.clear();
  app.hidden.selHidden.clear();
  renderHiddenLists();
  showScreen('hidden');
}

function renderHiddenLists() {
  const fill = (listEl, items, selected) => {
    listEl.innerHTML = '';
    for (const [row, label] of items) {
      const b = makeButton(label, () => {
        if (selected.has(row)) selected.delete(row); else selected.add(row);
        b.classList.toggle('selected', selected.has(row));
      });
      b.classList.toggle('selected', selected.has(row));
      listEl.appendChild(b);
    }
  };
  fill($('visible-list'), app.hidden.visible, app.hidden.selVisible);
  fill($('hidden-list'), app.hidden.hidden, app.hidden.selHidden);
}

function moveHidden(toHidden) {
  const h = app.hidden;
  const [from, to, sel] = toHidden ? [h.visible, h.hidden, h.selVisible] : [h.hidden, h.visible, h.selHidden];
  if (!sel.size) return;
  const moving = from.filter(([row]) => sel.has(row));
  for (const item of moving) { from.splice(from.indexOf(item), 1); to.push(item); }
  sel.clear();
  renderHiddenLists();
}

async function saveHidden() {
  const result = await runAction('save_hidden', [JSON.stringify(app.hidden.hidden)], { replayOnConflict: true });
  if (result) { buildWelcome(); showScreen('welcome'); }
}

/* ------------------------------------------------------------------ */
/* Startup and wiring                                                  */
/* ------------------------------------------------------------------ */

async function connect() {
  if (!settings().token) { openSettings(false); return; }
  try {
    await startEngine();
    await loadFromGitHub();
    buildWelcome();
    setStatus('Ready');
    showScreen('welcome');
  } catch (err) {
    console.error(err);
    openSettings(Boolean(app.state));
    notify('Could not connect', err.message || String(err), 'cancel');
  }
}

function wire() {
  const on = (id, fn) => $(id).addEventListener('click', () => guarded(fn));

  on('modal-ok', closeModal);
  on('btn-settings-save', async () => {
    localStorage.setItem('hf_token', $('set-token').value.trim());
    localStorage.setItem('hf_owner', $('set-owner').value.trim() || DEFAULTS.owner);
    localStorage.setItem('hf_repo', $('set-repo').value.trim() || DEFAULTS.repo);
    localStorage.setItem('hf_branch', $('set-branch').value.trim());
    await connect();
  });
  on('btn-settings-back', () => showScreen('welcome'));
  on('btn-settings-forget', () => {
    localStorage.removeItem('hf_token');
    $('set-token').value = '';
    notify('Done', 'The token was removed from this phone.', 'check');
  });
  on('btn-open-settings', () => openSettings(true));

  on('btn-enter', openEntry);
  on('btn-charts', openChart);
  on('btn-hidden', openHiddenManager);
  on('btn-excel', openExcel);
  on('btn-reload', async () => {
    if (app.unsaved && !confirm('There are changes that were not saved to GitHub. Reload anyway?')) return;
    showBusy('Reading the workbook from GitHub…');
    await loadFromGitHub();
    hideBusy();
    buildWelcome();
    showScreen('welcome');
    setStatus('Reloaded from GitHub');
  });

  on('btn-confirm', confirmEntry);
  on('btn-undo', undoEntry);
  on('btn-toggle-admin', toggleAdmin);
  on('btn-create-item', createItem);
  on('btn-entry-back', () => { buildWelcome(); showScreen('welcome'); });
  $('amount').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); guarded(confirmEntry); } });

  on('klali-cancel', closeKlali);
  on('klali-add', submitKlali);
  $('klali-notes').addEventListener('change', (e) => { $('klali-note').value = e.target.value; });

  on('btn-prev', () => moveChart(-1));
  on('btn-next', () => moveChart(1));
  on('btn-chart-back', () => { buildWelcome(); showScreen('welcome'); });
  on('btn-chart-refresh', refreshChart);

  on('btn-to-hidden', () => moveHidden(true));
  on('btn-to-visible', () => moveHidden(false));
  on('btn-hidden-save', saveHidden);
  on('btn-hidden-back', () => { buildWelcome(); showScreen('welcome'); });

  on('btn-retry-save', async () => {
    showBusy('Saving to GitHub…');
    try {
      const message = app.unsavedMessages.pop() || 'Phone: save';
      await save(message);
      if (!app.unsaved) setStatus('Saved to GitHub');
    } catch (err) {
      if (!isConflict(err)) throw err;
      hideBusy();
      notify('Not saved', 'The file changed in GitHub since these changes were made, so they cannot be saved over it. Tap "Reload from GitHub" and enter them again.', 'warning');
    } finally {
      hideBusy();
    }
  });

  window.addEventListener('beforeunload', (e) => {
    if (app.unsaved) { e.preventDefault(); e.returnValue = ''; }
  });
  let resizeTimer;
  window.addEventListener('resize', () => {
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => { if ($('screen-chart').classList.contains('active')) renderChart(); }, 200);
  });
}

if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => navigator.serviceWorker.register('sw.js').catch(() => {}));
}

wire();
connect();

import { readSpreadsheet } from './lib/xlsx-read.js';
import { detectReport, buildLabelData, REPORT, REPORT_LABEL } from './lib/mapper.js';
import { buildWorkbook, outputFileName, COLUMNS } from './lib/xlsx-write.js';

// ---------------------------------------------------------------- layout mode
// Default: Chrome's fixed toolbar popup (anchored under the icon, like other extensions).
// "?view=tab" (the ↗ button) = full-tab layout, which also supports drag & drop from File Explorer
// (the toolbar popup closes as soon as you click outside it, so files cannot be dragged into it).
const IS_TAB = new URLSearchParams(location.search).get('view') === 'tab';
document.body.classList.add(IS_TAB ? 'tab' : 'popup');
const EMPTY_SLOT_HTML = IS_TAB ? 'Drop .xlsx here or <u>browse</u>' : '<u>Click to choose</u> the .xlsx file';
if (!IS_TAB) {
  document.querySelector('.lead').innerHTML = 'Click a box and select <b>both files at once</b> (Ctrl+click). Each is recognised from its column headings. '
    + 'For drag &amp; drop, open Kelly in a tab with ↗.'; // static markup only
}
for (const s of document.querySelectorAll('.drop-status')) s.innerHTML = EMPTY_SLOT_HTML;

// ---------------------------------------------------------------- settings storage

const DEFAULT_SETTINGS = Object.freeze({
  contact: 'KATE ZENG KOLB , MICHELLE ESTRELLA',
  phone: '',
  email: 'kate@ullajohnson.com, michelle.estrella@ullajohnson.com',
});

const hasChromeStorage = typeof chrome !== 'undefined' && chrome.storage?.local;
const store = {
  async get() {
    try {
      const saved = hasChromeStorage
        ? (await chrome.storage.local.get('settings')).settings
        : JSON.parse(localStorage.getItem('settings') || 'null');
      const merged = { ...DEFAULT_SETTINGS };
      for (const k of Object.keys(DEFAULT_SETTINGS)) if (typeof saved?.[k] === 'string') merged[k] = saved[k];
      return merged;
    } catch {
      return { ...DEFAULT_SETTINGS };
    }
  },
  async set(settings) {
    try {
      if (hasChromeStorage) await chrome.storage.local.set({ settings });
      else localStorage.setItem('settings', JSON.stringify(settings));
    } catch { /* storage full / unavailable: non-fatal */ }
  },
};

// ---------------------------------------------------------------- session (survives popup close)
// The toolbar popup is destroyed whenever it closes, so loaded files and edits are kept in
// chrome.storage.session (memory only, cleared when Chrome exits) and restored on reopen.
const sessionStore = typeof chrome !== 'undefined' ? chrome.storage?.session : null;
const SESSION_KEY = 'kelly-session';
const MAX_SESSION_BYTES = 6 * 1024 * 1024; // chrome.storage.session quota is 10 MB

function toB64(buffer) {
  const u8 = new Uint8Array(buffer);
  let s = '';
  for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000));
  return btoa(s);
}
const fromB64 = (b64) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));

// ---------------------------------------------------------------- state & DOM

const state = {
  settings: { ...DEFAULT_SETTINGS },
  reports: { [REPORT.PICK_TICKET]: null, [REPORT.EXPORT_UPC]: null },
  data: null,
  pickerSlot: null,
  templatePromise: null,
};

const $ = (sel, root = document) => root.querySelector(sel);
const el = {
  fileInput: $('#fileInput'),
  review: $('#review'),
  stats: $('#stats'),
  form: $('#headerForm'),
  issues: $('#issues'),
  issuesSummary: $('#issuesSummary'),
  issuesList: $('#issuesList'),
  thead: $('#preview thead tr'),
  tbody: $('#preview tbody'),
  actionbar: $('#actionbar'),
  outName: $('#outName'),
  download: $('#downloadBtn'),
  reset: $('#resetBtn'),
  toasts: $('#toasts'),
  settings: $('#settings'),
  settingsForm: $('#settingsForm'),
  settingsBtn: $('#settingsBtn'),
};
const slotEl = (slot) => $(`#drop-${slot}`);

const PREVIEW_LIMIT = 1000;
const nf2 = new Intl.NumberFormat('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const nf0 = new Intl.NumberFormat('en-US');

function toast(message, kind = '') {
  const t = document.createElement('div');
  t.className = `toast ${kind}`;
  t.textContent = message;
  el.toasts.append(t);
  setTimeout(() => t.remove(), kind === 'error' ? 7000 : 3500);
}

let sessionTimer;
function saveSession() {
  clearTimeout(sessionTimer);
  sessionTimer = setTimeout(saveSessionNow, 250);
}

async function saveSessionNow() {
  clearTimeout(sessionTimer);
  if (!sessionStore || state.restoring) return;
  try {
    const files = {};
    let total = 0;
    for (const [slot, entry] of Object.entries(state.reports)) {
      if (!entry) continue;
      entry.b64 ??= toB64(await entry.file.arrayBuffer());
      total += entry.b64.length;
      if (total > MAX_SESSION_BYTES) break; // very large reports: keep the form only
      files[slot] = { name: entry.file.name, b64: entry.b64 };
    }
    const form = state.data ? Object.fromEntries(new FormData(el.form)) : null;
    await sessionStore.set({ [SESSION_KEY]: { files, form, dateTouched: !!state.dateTouched } });
  } catch (e) {
    console.warn('Could not save session', e);
  }
}

async function restoreSession() {
  if (!sessionStore) return;
  let saved;
  try { saved = (await sessionStore.get(SESSION_KEY))[SESSION_KEY]; } catch { return; }
  if (!saved?.files || !Object.keys(saved.files).length) return;
  state.restoring = true;
  try {
    for (const [slot, f] of Object.entries(saved.files)) {
      try {
        const file = new File([fromB64(f.b64)], f.name);
        const { report } = await processFile(file);
        if (report.type !== slot) continue;
        state.reports[slot] = { file, report, b64: f.b64 };
        setSlotStatus(slot, 'loaded', describeReport(state.reports[slot]));
      } catch { /* ignore a file that no longer parses */ }
    }
    state.dateTouched = !!saved.dateTouched;
    recompute({ resetHeader: true });
    if (state.data && saved.form) {
      for (const [k, v] of Object.entries(saved.form)) {
        if (k === 'date' && !state.dateTouched) continue; // an untouched date always means "today"
        if (el.form.elements[k]) el.form.elements[k].value = v;
      }
      updateOutput();
    }
  } finally {
    state.restoring = false;
  }
}

function loadTemplate() {
  state.templatePromise ??= fetch('assets/template.xlsx').then((r) => {
    if (!r.ok) throw new Error('Bundled template could not be loaded.');
    return r.arrayBuffer();
  });
  return state.templatePromise;
}

// ---------------------------------------------------------------- file intake

/** Restarts a one-shot CSS animation class (used for the bounce / shake feedback). */
function replay(node, cls) {
  node.classList.remove('just-loaded', 'just-failed');
  if (!cls) return;
  void node.offsetWidth; // force reflow so the animation runs again
  node.classList.add(cls);
  node.addEventListener('animationend', () => node.classList.remove(cls), { once: true });
}

function setSlotStatus(slot, status, message) {
  const node = slotEl(slot);
  replay(node, status === 'loaded' ? 'just-loaded' : status === 'failed' ? 'just-failed' : null);
  node.classList.toggle('loaded', status === 'loaded');
  node.classList.toggle('failed', status === 'failed');
  node.classList.toggle('busy', status === 'busy');
  $('.clear-btn', node).hidden = status !== 'loaded' && status !== 'failed';
  const msg = $('.drop-status', node);
  if (status === 'empty') {
    msg.innerHTML = EMPTY_SLOT_HTML; // static markup only
  } else {
    msg.textContent = message;
  }
}

function describeReport(entry) {
  const { report, file } = entry;
  let lines = 0;
  for (let r = report.headerRow + 1; r < report.rows.length; r++) {
    const row = report.rows[r];
    if (row && row[report.cols.upc] != null && /\d{6,}/.test(String(row[report.cols.upc]))) lines++;
  }
  return `${file.name} · ${nf0.format(lines)} item line${lines === 1 ? '' : 's'}`;
}

async function processFile(file, preferredSlot) {
  const sheets = await readSpreadsheet(file, file.name);
  const report = detectReport(sheets);
  return { file, report, preferredSlot };
}

async function handleFiles(fileList, preferredSlot = null) {
  const files = [...fileList].filter((f) => f && f.size >= 0);
  if (!files.length) return;
  if (files.length > 2) toast(`Only two reports are needed — using the first two of ${files.length} files.`);
  const batch = files.slice(0, 2);
  $('#savedBanner').hidden = true; // a new order has started

  if (preferredSlot && batch.length === 1) setSlotStatus(preferredSlot, 'busy', `Reading ${batch[0].name}…`);

  const results = await Promise.allSettled(batch.map((f) => processFile(f, preferredSlot)));
  const placed = new Set();
  let changed = false;

  results.forEach((res, i) => {
    const file = batch[i];
    if (res.status === 'rejected') {
      const message = res.reason?.message || String(res.reason);
      if (preferredSlot && batch.length === 1 && !state.reports[preferredSlot]) {
        setSlotStatus(preferredSlot, 'failed', `${file.name}: ${message}`);
      } else {
        // keep whatever good report is already loaded; just explain why this file was refused
        if (preferredSlot && state.reports[preferredSlot]) {
          setSlotStatus(preferredSlot, 'loaded', describeReport(state.reports[preferredSlot]));
          replay(slotEl(preferredSlot), 'just-failed');
        }
        toast(`${file.name}: ${message}`, 'error');
      }
      return;
    }
    const { report } = res.value;
    const slot = report.type;
    if (placed.has(slot)) {
      toast(`Both files look like "${REPORT_LABEL[slot]}". Please add one of each report.`, 'error');
      return;
    }
    placed.add(slot);
    if (preferredSlot && preferredSlot !== slot) {
      toast(`"${file.name}" is an ${REPORT_LABEL[slot]} report — placed in the right slot.`);
      if (!state.reports[preferredSlot]) setSlotStatus(preferredSlot, 'empty');
    }
    state.reports[slot] = { file, report };
    setSlotStatus(slot, 'loaded', describeReport(state.reports[slot]));
    changed = true;
  });

  // A slot that showed "Reading…" but received a file of the other type: restore it.
  if (preferredSlot && slotEl(preferredSlot).classList.contains('busy')) {
    const current = state.reports[preferredSlot];
    if (current) setSlotStatus(preferredSlot, 'loaded', describeReport(current));
    else setSlotStatus(preferredSlot, 'empty');
  }

  if (changed) recompute({ resetHeader: true });
  saveSession();
}

function clearSlot(slot) {
  state.reports[slot] = null;
  setSlotStatus(slot, 'empty');
  recompute({ resetHeader: true });
  saveSession();
}

// ---------------------------------------------------------------- compute & render

const isoOf = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const todayIso = () => isoOf(new Date());
const fmtLong = new Intl.DateTimeFormat('en-US', { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' });

/** Sets the template date (YYYY-MM-DD). `touched` = the user chose it, so keep it when files change. */
function setDate(iso, touched) {
  el.form.elements.date.value = iso;
  state.dateTouched = touched;
  updateOutput();
  saveSession();
}

function renderDateUi() {
  const d = formDate();
  const iso = el.form.elements.date.value;
  $('#dateHuman').textContent = d ? fmtLong.format(d) : 'Pick a date';
  $('#notToday').hidden = !d || iso === todayIso();
  for (const chip of document.querySelectorAll('.date-quick .chip')) {
    const t = new Date();
    t.setDate(t.getDate() + Number(chip.dataset.days));
    chip.setAttribute('aria-pressed', String(iso === isoOf(t)));
  }
}

function openCalendar() {
  const input = el.form.elements.date;
  try { input.showPicker(); } catch { input.focus(); } // showPicker needs a user gesture; fall back to focus
}

function formDate() {
  const v = el.form.elements.date.value;
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
}

function readHeader() {
  const f = el.form.elements;
  return {
    company: f.company.value.trim(),
    date: formDate(),
    tradingPartner: f.tradingPartner.value.trim(),
    contact: f.contact.value.trim(),
    po: f.po.value.trim(),
    phone: f.phone.value.trim(),
    rush: f.rush.value.trim(),
    email: f.email.value.trim(),
  };
}

function recompute({ resetHeader = false } = {}) {
  const pt = state.reports[REPORT.PICK_TICKET];
  const ex = state.reports[REPORT.EXPORT_UPC];
  if (!pt || !ex) {
    state.data = null;
    el.review.hidden = true;
    el.actionbar.hidden = true;
    return;
  }

  try {
    state.data = buildLabelData(pt.report, ex.report);
  } catch (e) {
    console.error(e);
    toast(`Could not combine the reports: ${e.message}`, 'error');
    return;
  }

  if (resetHeader) {
    const f = el.form.elements;
    const h = state.data.header;
    f.company.value = h.company;
    f.tradingPartner.value = h.tradingPartner;
    f.po.value = h.po;
    if (!state.dateTouched || !f.date.value) f.date.value = todayIso(); // keep a date the user picked
    f.contact.value = state.settings.contact;
    f.phone.value = state.settings.phone;
    f.email.value = state.settings.email;
    f.rush.value = '';
  }

  el.review.hidden = false;

  // Files are not for one and the same PO: stop, explain, offer nothing to download.
  const blocked = state.data.blocked;
  $('#blockPanel').hidden = !blocked;
  for (const n of [el.stats, el.form, $('.table-wrap')]) n.hidden = !!blocked;
  if (blocked) {
    el.issues.hidden = true;
    el.actionbar.hidden = true;
    $('#blockTitle').textContent = blocked.title;
    $('#blockLines').replaceChildren(...blocked.lines.map((t) => { const li = document.createElement('li'); li.textContent = t; return li; }));
    $('#blockFix').textContent = blocked.fix;
    return;
  }

  el.actionbar.hidden = false;
  renderStats();
  renderIssues();
  renderPreview();
  updateOutput();
}

function stat(value, label, cls = '') {
  const d = document.createElement('div');
  d.className = `stat ${cls}`;
  const b = document.createElement('b');
  b.textContent = value;
  const s = document.createElement('span');
  s.textContent = label;
  d.append(b, s);
  return d;
}

function renderStats() {
  const { stats } = state.data;
  const nodes = [
    stat(nf0.format(stats.lines), stats.lines === 1 ? 'label line' : 'label lines'),
    stat(nf0.format(stats.units), 'units'),
  ];
  if (stats.totalCheck) {
    const ok = stats.totalCheck === 'ok';
    nodes.push(stat(ok ? '✓' : '✗', ok ? 'matches pick ticket total' : `pick ticket total is ${stats.reportedTotal}`, ok ? 'ok' : 'err'));
  }
  if (stats.errors) nodes.push(stat(stats.errors, stats.errors === 1 ? 'error' : 'errors', 'err'));
  if (stats.warnings) nodes.push(stat(stats.warnings, stats.warnings === 1 ? 'warning' : 'warnings', 'warn'));
  if (!stats.errors && !stats.warnings) nodes.push(stat('✓', 'all checks passed', 'ok'));
  nodes.forEach((n, i) => n.style.setProperty('--i', i)); // staggered pop-in
  el.stats.replaceChildren(...nodes);
}

function renderIssues() {
  const { issues } = state.data;
  el.issues.hidden = !issues.length;
  if (!issues.length) return;
  const counts = { error: 0, warning: 0, info: 0 };
  const items = issues.map((i) => {
    counts[i.level]++;
    const li = document.createElement('li');
    li.className = i.level;
    li.textContent = i.message;
    return li;
  });
  el.issuesList.replaceChildren(...items);
  const parts = [];
  if (counts.error) parts.push(`${counts.error} error${counts.error > 1 ? 's' : ''}`);
  if (counts.warning) parts.push(`${counts.warning} warning${counts.warning > 1 ? 's' : ''}`);
  if (counts.info) parts.push(`${counts.info} note${counts.info > 1 ? 's' : ''}`);
  el.issuesSummary.textContent = `Checks — ${parts.join(', ')}`;
  el.issues.open = counts.error + counts.warning > 0;
}

function renderPreview() {
  if (!el.thead.childElementCount) {
    el.thead.append(...COLUMNS.map((c) => {
      const th = document.createElement('th');
      th.scope = 'col';
      th.textContent = c.label;
      return th;
    }));
  }
  const frag = document.createDocumentFragment();
  const rows = state.data.rows;
  const n = Math.min(rows.length, PREVIEW_LIMIT);
  for (let i = 0; i < n; i++) {
    const r = rows[i];
    const tr = document.createElement('tr');
    if (r.status !== 'ok') tr.className = r.status;
    if (i < 25) tr.style.setProperty('--i', i); // cascade the first rows in
    else tr.style.animation = 'none';           // no per-row animation cost on big orders
    if (r.notes.length) tr.title = r.notes.join('\n');
    for (const c of COLUMNS) {
      const td = document.createElement('td');
      const v = r[c.key];
      if (c.key === 'msrp') {
        if (v == null) { td.textContent = 'missing'; td.className = 'missing'; } else { td.textContent = nf2.format(v); td.className = 'num'; }
      } else if (c.key === 'qty') {
        if (v == null) { td.textContent = 'missing'; td.className = 'missing'; } else { td.textContent = nf0.format(v); td.className = 'num'; }
      } else if (c.key === 'upc') {
        td.textContent = v; td.className = 'mono';
      } else if (c.key === 'styleDesc') {
        td.textContent = v; td.className = 'left';
      } else {
        td.textContent = v ?? '';
      }
      tr.append(td);
    }
    frag.append(tr);
  }
  if (rows.length > n) {
    const tr = document.createElement('tr');
    const td = document.createElement('td');
    td.colSpan = COLUMNS.length;
    td.className = 'empty';
    td.textContent = `Showing the first ${nf0.format(n)} of ${nf0.format(rows.length)} rows — every row is included in the download.`;
    tr.append(td);
    frag.append(tr);
  }
  el.tbody.replaceChildren(frag);
}

function updateOutput() {
  const h = readHeader();
  el.outName.textContent = outputFileName(h.po, h.date || new Date());
  renderDateUi();
  for (const name of ['company', 'po', 'date']) {
    const input = el.form.elements[name];
    input.setAttribute('aria-invalid', String(!input.value.trim()));
  }
}

// ---------------------------------------------------------------- download

async function download() {
  if (!state.data || state.busy || state.data.blocked) return;
  const h = readHeader();
  const missing = [];
  if (!h.company) missing.push('Company Name');
  if (!h.po) missing.push('PO#');
  if (!h.date) missing.push('Date');
  if (missing.length) {
    toast(`Please fill in: ${missing.join(', ')}.`, 'error');
    el.form.elements[missing[0] === 'Company Name' ? 'company' : missing[0] === 'PO#' ? 'po' : 'date'].focus();
    return;
  }
  // Errors present: require a second, deliberate click (native confirm() is unreliable in popups).
  const { errors } = state.data.stats;
  if (errors && !state.confirmArmed) {
    armConfirm(errors);
    return;
  }
  disarmConfirm();

  state.busy = true;
  el.download.disabled = true;
  el.download.classList.remove('done');
  el.download.classList.add('loading');
  $('#downloadLabel').textContent = 'Building…';
  let ok = false;
  try {
    const template = await loadTemplate();
    const bytes = await buildWorkbook(template, { header: h, rows: state.data.rows });
    const name = outputFileName(h.po, h.date);
    const url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
    state.lastSaved = name;
    ok = true;
    // The order is done: forget it right away (the popup may close as Chrome shows the download).
    clearTimeout(sessionTimer);
    sessionStore?.remove(SESSION_KEY).catch(() => {});
  } catch (e) {
    console.error(e);
    toast(`Could not create the file: ${e.message}`, 'error');
  } finally {
    el.download.disabled = false;
    el.download.classList.remove('loading');
    if (ok) {
      // Show "✓ Saved" briefly, then clear the whole panel for the next order.
      // Stay busy until then so Ctrl+S / extra clicks can't save the same order twice.
      el.download.classList.add('done');
      $('#downloadLabel').textContent = 'Saved';
      setTimeout(() => {
        resetAll();
        showSavedBanner(state.lastSaved); // stays until the next files are loaded
        state.busy = false;
      }, 1200);
    } else {
      state.busy = false;
      $('#downloadLabel').textContent = 'Download .xlsx';
    }
  }
}

let confirmTimer;
function armConfirm(errors) {
  state.confirmArmed = true;
  el.download.classList.add('danger');
  $('#downloadLabel').textContent = `Download anyway (${errors} error${errors === 1 ? '' : 's'})`;
  toast('There are errors in the checks (shown in red). Click again to download anyway.', 'error');
  clearTimeout(confirmTimer);
  confirmTimer = setTimeout(disarmConfirm, 6000);
}
function disarmConfirm() {
  clearTimeout(confirmTimer);
  state.confirmArmed = false;
  el.download.classList.remove('danger');
  $('#downloadLabel').textContent = 'Download .xlsx';
}

function showSavedBanner(name) {
  const b = $('#savedBanner');
  b.textContent = `Saved ${name} — ready for the next order.`;
  b.hidden = false;
}

function resetAll() {
  $('#savedBanner').hidden = true;
  for (const slot of Object.keys(state.reports)) {
    state.reports[slot] = null;
    setSlotStatus(slot, 'empty');
  }
  el.form.reset();
  state.dateTouched = false;
  clearTimeout(sessionTimer);
  sessionStore?.remove(SESSION_KEY).catch(() => {});
  el.download.classList.remove('done', 'loading');
  disarmConfirm();
  recompute();
  $('#main').scrollTop = 0;
  window.scrollTo({ top: 0 });
}

async function openInTab() {
  await saveSessionNow(); // the tab picks up exactly where the popup was
  const url = typeof chrome !== 'undefined' && chrome.runtime?.getURL
    ? chrome.runtime.getURL('app.html?view=tab') : 'app.html?view=tab';
  if (typeof chrome !== 'undefined' && chrome.tabs?.create) chrome.tabs.create({ url });
  else window.open(url, '_blank');
  if (!IS_TAB) window.close();
}

// ---------------------------------------------------------------- settings dialog

function openSettings() {
  const f = el.settingsForm.elements;
  f.contact.value = state.settings.contact;
  f.phone.value = state.settings.phone;
  f.email.value = state.settings.email;
  el.settings.showModal();
}

el.settingsForm.addEventListener('submit', async (e) => {
  if (e.submitter?.value !== 'save') return;
  const f = el.settingsForm.elements;
  const before = state.settings;
  state.settings = {
    contact: f.contact.value.trim(),
    phone: f.phone.value.trim(),
    email: f.email.value.trim(),
  };
  await store.set(state.settings);
  if (state.data) {
    const hf = el.form.elements;
    // Refresh sender fields that still hold the previous defaults.
    for (const k of ['contact', 'phone', 'email']) if (hf[k].value.trim() === before[k]) hf[k].value = state.settings[k];
    updateOutput();
  }
  toast('Settings saved');
});

$('#cancelSettings').addEventListener('click', () => el.settings.close());

$('#restoreDefaults').addEventListener('click', () => {
  const f = el.settingsForm.elements;
  f.contact.value = DEFAULT_SETTINGS.contact;
  f.phone.value = DEFAULT_SETTINGS.phone;
  f.email.value = DEFAULT_SETTINGS.email;
});

// ---------------------------------------------------------------- events

let saveTimer;
el.form.addEventListener('input', (e) => {
  updateOutput();
  saveSession();
  const name = e.target.name;
  if (['contact', 'phone', 'email'].includes(name)) {
    state.settings[name] = e.target.value.trim();
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => store.set(state.settings), 400);
  }
});
el.form.addEventListener('submit', (e) => e.preventDefault());

// Date: click anywhere on the field or the calendar button to open the calendar; quick chips for Today/Tomorrow.
el.form.elements.date.addEventListener('click', openCalendar);
el.form.elements.date.addEventListener('input', () => { state.dateTouched = el.form.elements.date.value !== todayIso(); });
$('#calBtn').addEventListener('click', openCalendar);
for (const chip of document.querySelectorAll('.date-quick .chip')) {
  chip.addEventListener('click', () => {
    const d = new Date();
    d.setDate(d.getDate() + Number(chip.dataset.days));
    setDate(isoOf(d), chip.dataset.days !== '0');
  });
}

for (const slot of Object.keys(state.reports)) {
  const node = slotEl(slot);
  const open = () => { state.pickerSlot = slot; el.fileInput.click(); };
  node.addEventListener('click', (e) => { if (!e.target.closest('.clear-btn')) open(); });
  node.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); open(); }
  });
  $('.clear-btn', node).addEventListener('click', (e) => { e.stopPropagation(); clearSlot(slot); });
  node.addEventListener('dragover', (e) => { e.preventDefault(); node.classList.add('dragover'); });
  node.addEventListener('dragleave', () => node.classList.remove('dragover'));
  node.addEventListener('drop', (e) => {
    e.preventDefault();
    e.stopPropagation();
    node.classList.remove('dragover');
    endDrag();
    handleFiles(e.dataTransfer.files, e.dataTransfer.files.length === 1 ? slot : null);
  });
}

el.fileInput.addEventListener('change', () => {
  const files = [...el.fileInput.files];
  el.fileInput.value = '';
  handleFiles(files, files.length === 1 ? state.pickerSlot : null);
});

// Page-wide drag & drop
let dragDepth = 0;
const isFileDrag = (e) => [...(e.dataTransfer?.types || [])].includes('Files');
function endDrag() { dragDepth = 0; document.body.classList.remove('dragging'); }
window.addEventListener('dragenter', (e) => { if (isFileDrag(e)) { dragDepth++; document.body.classList.add('dragging'); } });
window.addEventListener('dragleave', () => { if (--dragDepth <= 0) endDrag(); });
window.addEventListener('dragover', (e) => { if (isFileDrag(e)) e.preventDefault(); });
window.addEventListener('drop', (e) => {
  if (!isFileDrag(e)) return;
  e.preventDefault();
  endDrag();
  handleFiles(e.dataTransfer.files);
});

el.download.addEventListener('click', download);
el.reset.addEventListener('click', resetAll);
el.settingsBtn.addEventListener('click', openSettings);
$('#expandBtn').addEventListener('click', openInTab);

window.addEventListener('keydown', (e) => {
  const mod = e.ctrlKey || e.metaKey;
  if (mod && e.key.toLowerCase() === 's' && state.data) { e.preventDefault(); download(); }
  if (mod && e.key.toLowerCase() === 'o') { e.preventDefault(); state.pickerSlot = null; el.fileInput.click(); }
});

// ---------------------------------------------------------------- boot

(async () => {
  state.settings = await store.get();
  loadTemplate().catch((e) => toast(e.message, 'error')); // warm the cache
  await restoreSession();
})();

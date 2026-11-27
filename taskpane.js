/* global Office, Excel, msal */
/**
 * Outlook Mail Merge — Excel add-in (works in Excel for Windows, Mac and Excel on the web).
 * Same sheet layout as the Google Sheets version: "Contacts" + "Template".
 */

const SHEET = { CONTACTS: 'Contacts', TEMPLATE: 'Template' };
const COL = {
  CHECK: 'Email Check', STATUS: 'Status', SENT: 'Sent At', OPENED: 'Opened At', OPENS: 'Opens',
  REPLIED: 'Replied At', BOUNCED: 'Bounced At', NOTES: 'Notes', TRACK: 'Tracking ID', CONV: 'Conversation ID',
};
const TOOL_COLS = Object.values(COL);
const ST = { SENT: 'Sent', OPENED: 'Opened', REPLIED: 'Replied', WRONG: 'Wrong email', BOUNCED: 'Bounced', FAILED: 'Failed' };
const SCOPES = ['User.Read', 'Mail.Send', 'Mail.ReadWrite'];
const GRAPH = 'https://graph.microsoft.com/v1.0';
const FMT_ROWS = 10000; // rows covered by formatting
const DATE_FMT = 'dd mmm yyyy hh:mm';

const EMAIL_RE = /^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?)+$/;
const EMAIL_RE_G = /[A-Za-z0-9._%+'-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}/g;
const TYPOS = {
  'gmial.com': 'gmail.com', 'gmal.com': 'gmail.com', 'gmaill.com': 'gmail.com', 'gamil.com': 'gmail.com',
  'gnail.com': 'gmail.com', 'gmai.com': 'gmail.com', 'gmail.co': 'gmail.com', 'gmail.con': 'gmail.com',
  'gmail.cm': 'gmail.com', 'gmail.om': 'gmail.com', 'gmail.comm': 'gmail.com',
  'hotmial.com': 'hotmail.com', 'hotmal.com': 'hotmail.com', 'hotmai.com': 'hotmail.com',
  'hotmail.co': 'hotmail.com', 'hotmail.con': 'hotmail.com',
  'yaho.com': 'yahoo.com', 'yahooo.com': 'yahoo.com', 'yahoo.con': 'yahoo.com', 'yahoo.co': 'yahoo.com',
  'outlok.com': 'outlook.com', 'outllook.com': 'outlook.com', 'outlook.co': 'outlook.com', 'outlook.con': 'outlook.com',
  'rediffmal.com': 'rediffmail.com', 'redifmail.com': 'rediffmail.com', 'icloud.co': 'icloud.com', 'iclod.com': 'icloud.com',
};
const DISPOSABLE = ['mailinator.com', 'guerrillamail.com', '10minutemail.com', 'tempmail.com', 'temp-mail.org', 'yopmail.com',
  'trashmail.com', 'sharklasers.com', 'getnada.com', 'dispostable.com', 'maildrop.cc', 'throwawaymail.com'];

let pca = null;          // MSAL (nested app auth = uses the account Excel is signed into)
let dialogToken = null;  // fallback token from the sign-in window
let me = '';
let busy = false;
let validating = false;

// ───────────────────────── Start-up ─────────────────────────

Office.onReady(async info => {
  if (info.host !== Office.HostType.Excel) {
    document.body.innerHTML = '<p style="padding:16px">Open this add-in inside Excel.</p>';
    return;
  }
  bindUi();
  loadSettingsIntoForm();
  try { await Office.addin.setStartupBehavior(Office.StartupBehavior.load); } catch (e) { /* older Excel */ }
  try {
    await Excel.run(async ctx => { ctx.workbook.worksheets.onChanged.add(onSheetChanged); await ctx.sync(); });
  } catch (e) { log('Could not watch for edits: ' + e.message); }
  await initAuth();
  setTimeout(() => backgroundTick(), 20000);
  setInterval(() => backgroundTick(), 15 * 60 * 1000);
});

function bindUi() {
  const on = (id, fn) => document.getElementById(id).addEventListener('click', () => run(fn));
  on('btnConnect', connect);
  on('btnSetup', setup);
  on('btnValidate', validateAll);
  on('btnTest', sendTest);
  on('btnSelected', () => sendMerge('selected'));
  on('btnAll', () => sendMerge('all'));
  on('btnCheck', checkNow);
  on('btnReset', resetSelected);
  on('btnSave', saveSettings);
}

async function run(fn) {
  if (busy) return log('Busy — wait for the current task to finish.');
  busy = true;
  document.querySelectorAll('button').forEach(b => { if (!b.closest('#modal')) b.disabled = true; });
  try { await fn(); } catch (e) { log('⚠ ' + (e.message || e)); }
  finally {
    busy = false;
    document.querySelectorAll('button').forEach(b => { b.disabled = false; });
  }
}

async function backgroundTick() {
  if (busy) return;
  try {
    await getToken(false);
  } catch (e) { return; } // not connected / needs sign-in → skip quietly
  try {
    const o = await pollOpens();
    const r = await checkInbox();
    if (o || r.replied || r.bounced) log(`Auto-check: ${o} new open(s), ${r.replied} reply(ies), ${r.bounced} bounce(s).`);
  } catch (e) { /* try again next tick */ }
}

// ───────────────────────── Settings ─────────────────────────

const DOC_KEYS = { sTrack: 'trackUrl', sMax: 'maxPerRun', sDelay: 'delaySec', sCc: 'cc', sBcc: 'bcc' };

function settings() {
  const ds = Office.context.document.settings;
  const g = (k, d) => { const v = ds.get(k); return v === null || v === undefined || v === '' ? d : v; };
  return {
    trackUrl: String(g('trackUrl', '')).split('?')[0],
    maxPerRun: Number(g('maxPerRun', 100)) || 100,
    delaySec: Number(g('delaySec', 2.1)),
    cc: g('cc', ''), bcc: g('bcc', ''),
    zbKey: lsGet('mm_zb_key') || '',
  };
}

function loadSettingsIntoForm() {
  const s = settings();
  Object.entries(DOC_KEYS).forEach(([id, k]) => { document.getElementById(id).value = s[k]; });
  document.getElementById('sZb').value = s.zbKey;
}

async function saveSettings() {
  const ds = Office.context.document.settings;
  Object.entries(DOC_KEYS).forEach(([id, k]) => ds.set(k, document.getElementById(id).value.trim()));
  lsSet('mm_zb_key', document.getElementById('sZb').value.trim());
  await new Promise(res => ds.saveAsync(res));
  log('Settings saved.');
}

// ───────────────────────── Outlook sign-in ─────────────────────────

async function initAuth() {
  const cfg = window.MAILMERGE_CONFIG || {};
  if (!cfg.clientId || /PASTE/.test(cfg.clientId)) {
    setAuth(false, 'Add your Azure Client ID to config.js (see README).');
    return;
  }
  if (naaSupported()) {
    try {
      pca = await msal.createNestablePublicClientApplication({
        auth: { clientId: cfg.clientId, authority: 'https://login.microsoftonline.com/' + (cfg.tenant || 'common') },
      });
    } catch (e) { pca = null; }
  }
  try {
    await getToken(false);
    await loadMe();
  } catch (e) {
    setAuth(false, 'Not connected');
  }
}

function naaSupported() {
  try { return Office.context.requirements.isSetSupported('NestedAppAuth', '1.1'); } catch (e) { return false; }
}

async function connect() {
  await getToken(true);
  await loadMe();
  log('Connected as ' + me);
}

async function loadMe() {
  const r = await graph('GET', '/me?$select=mail,userPrincipalName');
  me = String(r.mail || r.userPrincipalName || '').toLowerCase();
  setAuth(true, 'Sending as ' + me);
}

function setAuth(ok, text) {
  document.getElementById('authDot').className = 'dot' + (ok ? ' ok' : '');
  document.getElementById('authText').textContent = text;
  document.getElementById('btnConnect').textContent = ok ? 'Reconnect / switch account' : 'Connect Outlook';
}

async function getToken(interactive) {
  if (pca) {
    try {
      return (await pca.acquireTokenSilent({ scopes: SCOPES })).accessToken;
    } catch (e) {
      if (!interactive) throw e;
      return (await pca.acquireTokenPopup({ scopes: SCOPES })).accessToken;
    }
  }
  if (dialogToken && Date.now() < dialogToken.exp - 120000) return dialogToken.token;
  if (!interactive) throw new Error('Not connected');
  dialogToken = await dialogLogin();
  return dialogToken.token;
}

function dialogLogin() {
  return new Promise((resolve, reject) => {
    const url = new URL('dialog.html', location.href).href;
    Office.context.ui.displayDialogAsync(url, { height: 60, width: 35, promptBeforeOpen: false }, res => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(res.error.message));
      const dlg = res.value;
      dlg.addEventHandler(Office.EventType.DialogMessageReceived, arg => {
        dlg.close();
        const m = JSON.parse(arg.message);
        if (m.error) reject(new Error(m.error)); else resolve(m);
      });
      dlg.addEventHandler(Office.EventType.DialogEventReceived, () => reject(new Error('Sign-in window was closed.')));
    });
  });
}

async function graph(method, path, body) {
  const token = await getToken(false).catch(() => { throw new Error('Outlook is not connected. Click "Connect Outlook".'); });
  const url = path.startsWith('http') ? path : GRAPH + path;
  for (let attempt = 0; attempt < 4; attempt++) {
    const opt = { method, headers: { Authorization: 'Bearer ' + token } };
    if (body !== undefined) { opt.headers['Content-Type'] = 'application/json'; opt.body = JSON.stringify(body); }
    const r = await fetch(url, opt);
    if (r.status === 429 || r.status === 503 || r.status === 504) {
      const wait = Number(r.headers.get('Retry-After')) || 5 * (attempt + 1);
      await sleep(Math.min(wait, 30) * 1000);
      continue;
    }
    const txt = await r.text();
    let json = {};
    try { json = txt ? JSON.parse(txt) : {}; } catch (e) { json = {}; }
    if (!r.ok) {
      const err = new Error((json.error && json.error.message) || ('HTTP ' + r.status));
      err.code = (json.error && json.error.code) || '';
      err.status = r.status;
      throw err;
    }
    return json;
  }
  throw new Error('Microsoft is throttling requests. Try again in a few minutes.');
}

// ───────────────────────── Sheet helpers ─────────────────────────

async function readContacts(ctx) {
  const ws = ctx.workbook.worksheets.getItemOrNullObject(SHEET.CONTACTS);
  await ctx.sync();
  if (ws.isNullObject) throw new Error('No "Contacts" sheet. Click "Set up sheets" first.');
  const used = ws.getUsedRangeOrNullObject(true);
  used.load('rowIndex,rowCount,columnIndex,columnCount');
  await ctx.sync();
  if (used.isNullObject) return { ws, values: [[]], hdr: headersFrom([]), rows: 0 };
  const rows = used.rowIndex + used.rowCount, cols = used.columnIndex + used.columnCount;
  const rg = ws.getRangeByIndexes(0, 0, rows, cols);
  rg.load('values');
  await ctx.sync();
  return { ws, values: rg.values, hdr: headersFrom(rg.values[0]), rows };
}

function headersFrom(row) {
  const list = (row || []).map(v => String(v).trim());
  const idx = {};
  list.forEach((h, i) => { if (h && !(h in idx)) idx[h] = i + 1; });
  return { list, idx };
}

function emailCol(hdr) {
  const i = hdr.list.findIndex(h => /^e-?mail( address| id)?$/i.test(h));
  return i >= 0 ? i + 1 : 0;
}

function rowObj(hdr, row) {
  const o = {};
  hdr.list.forEach((h, i) => { if (h) o[h.toLowerCase()] = row[i]; });
  return o;
}

/** Queue writes for row r (1-based). Dates are converted to Excel serial numbers. */
function setCells(ws, r, hdr, vals) {
  Object.keys(vals).forEach(k => {
    if (!hdr.idx[k]) return;
    const v = vals[k] instanceof Date ? toSerial(vals[k]) : vals[k];
    ws.getCell(r - 1, hdr.idx[k] - 1).values = [[v]];
  });
}

async function writeRow(r, vals) {
  await Excel.run(async ctx => {
    const { ws, hdr } = await readContactsHeader(ctx);
    setCells(ws, r, hdr, vals);
    await ctx.sync();
  });
}

async function readContactsHeader(ctx) {
  const ws = ctx.workbook.worksheets.getItem(SHEET.CONTACTS);
  const h = ws.getRange('1:1').getUsedRangeOrNullObject(true);
  h.load('values,columnIndex,columnCount');
  await ctx.sync();
  if (h.isNullObject) return { ws, hdr: headersFrom([]) };
  const row = new Array(h.columnIndex).fill('').concat(h.values[0]);
  return { ws, hdr: headersFrom(row) };
}

async function selectedRows(ctx) {
  const active = ctx.workbook.worksheets.getActiveWorksheet();
  active.load('name');
  const areas = ctx.workbook.getSelectedRanges().areas;
  areas.load('items/rowIndex,items/rowCount');
  await ctx.sync();
  if (active.name !== SHEET.CONTACTS) return null;
  const set = new Set();
  areas.items.forEach(a => { for (let r = Math.max(a.rowIndex + 1, 2); r <= a.rowIndex + a.rowCount; r++) set.add(r); });
  return set.size ? [...set].sort((a, b) => a - b) : null;
}

const toSerial = d => d.getTime() / 864e5 + 25569 - d.getTimezoneOffset() / 1440;
const fromSerial = n => {
  const approx = new Date(Math.round((n - 25569) * 864e5));
  return new Date(Math.round((approx.getTime() + approx.getTimezoneOffset() * 60000) / 1000) * 1000);
};
const asDate = v => (typeof v === 'number' && v > 0 ? fromSerial(v) : null);

// ───────────────────────── Setup ─────────────────────────

async function setup() {
  await Excel.run(async ctx => {
    let ws = ctx.workbook.worksheets.getItemOrNullObject(SHEET.CONTACTS);
    await ctx.sync();
    if (ws.isNullObject) {
      ws = ctx.workbook.worksheets.add(SHEET.CONTACTS);
      ws.getRange('A1:D1').values = [['Email', 'First Name', 'Last Name', 'Company']];
      await ctx.sync();
    }
    let { hdr } = await readContacts(ctx);
    if (!emailCol(hdr)) throw new Error('Add a column headed "Email" in row 1 of "Contacts", then click Setup again.');
    const missing = TOOL_COLS.filter(c => !hdr.idx[c]);
    if (missing.length) {
      const start = hdr.list.filter(Boolean).length ? hdr.list.length : 0;
      ws.getRangeByIndexes(0, start, 1, missing.length).values = [missing];
      await ctx.sync();
      ({ hdr } = await readContacts(ctx));
    }

    const header = ws.getRangeByIndexes(0, 0, 1, hdr.list.length);
    header.format.font.bold = true;
    header.format.fill.color = '#F1F3F4';
    ws.freezePanes.freezeRows(1);

    const col = name => ws.getRangeByIndexes(1, hdr.idx[name] - 1, FMT_ROWS, 1);
    const fmt = new Array(FMT_ROWS).fill([DATE_FMT]);
    [COL.SENT, COL.OPENED, COL.REPLIED, COL.BOUNCED].forEach(c => { col(c).numberFormat = fmt; });
    [COL.TRACK, COL.CONV].forEach(c => { col(c).getEntireColumn().columnHidden = true; });

    const ec = emailCol(hdr);
    const emailR = ws.getRangeByIndexes(1, ec - 1, FMT_ROWS, 1);
    const checkR = col(COL.CHECK), statusR = col(COL.STATUS);
    const C = colLetter(hdr.idx[COL.CHECK]), S = colLetter(hdr.idx[COL.STATUS]);
    [emailR, checkR, statusR].forEach(r => r.conditionalFormats.clearAll());

    const bad = `=OR(LEFT($${C}2,7)="Invalid",$${S}2="${ST.WRONG}",$${S}2="${ST.BOUNCED}")`;
    const risky = `=LEFT($${C}2,5)="Risky"`;
    const ok = `=LEFT($${C}2,5)="Valid"`;
    [emailR, checkR].forEach(r => { addCf(r, bad, '#F4C7C3', '#A50E0E'); addCf(r, risky, '#FEEFC3', '#8A4B00'); });
    addCf(checkR, ok, null, '#137333');
    const stColors = {
      [ST.SENT]: ['#D2E3FC', '#174EA6'], [ST.OPENED]: ['#CEEAD6', '#137333'], [ST.REPLIED]: ['#81C995', '#0D652D', true],
      [ST.WRONG]: ['#F4C7C3', '#A50E0E'], [ST.BOUNCED]: ['#F6AEA9', '#A50E0E', true], [ST.FAILED]: ['#FEEFC3', '#B06000'],
    };
    Object.entries(stColors).forEach(([s, [fill, font, bold]]) => addCf(statusR, `=$${S}2="${s}"`, fill, font, bold));

    try {
      statusR.dataValidation.clear();
      statusR.dataValidation.rule = { list: { inCellDropDown: true, source: Object.values(ST).join(',') } };
      statusR.dataValidation.errorAlert = { showAlert: false };
    } catch (e) { /* optional */ }

    let tpl = ctx.workbook.worksheets.getItemOrNullObject(SHEET.TEMPLATE);
    await ctx.sync();
    if (tpl.isNullObject) {
      tpl = ctx.workbook.worksheets.add(SHEET.TEMPLATE);
      tpl.getRange('A1:B4').values = [
        ['Subject', 'Quick note for {{Company}}'],
        ['Body', 'Hi {{First Name}},\n\nI wanted to reach out about ...\n\nBest regards,\nYour Name\nYour Company | +91 00000 00000'],
        ['', ''],
        ['How to use', 'Write {{Column Name}} to insert any column from Contacts (e.g. {{First Name}}, {{Company}}). ' +
          'The body can be plain text (line breaks are kept) or HTML. Outlook does NOT add your signature automatically, so include it here.'],
      ];
      tpl.getRange('A1:A4').format.font.bold = true;
      tpl.getRange('A1:B4').format.verticalAlignment = 'Top';
      tpl.getRange('B1:B4').format.wrapText = true;
      tpl.getRange('A:A').format.columnWidth = 80;
      tpl.getRange('B:B').format.columnWidth = 460;
      tpl.getRange('2:2').format.rowHeight = 190;
    }
    await ctx.sync();
  });
  log('Setup done. Bad emails in Contacts now turn red. Next: Connect Outlook, write your Template, then Send test.');
}

function addCf(range, formula, fill, font, bold) {
  const cf = range.conditionalFormats.add(Excel.ConditionalFormatType.custom);
  cf.custom.rule.formula = formula;
  if (fill) cf.custom.format.fill.color = fill;
  if (font) cf.custom.format.font.color = font;
  if (bold) cf.custom.format.font.bold = true;
}

// ───────────────────────── 1. Email validation ─────────────────────────

async function onSheetChanged(ev) {
  if (ev.source && ev.source !== Excel.EventSource.local) return;   // co-author edits are checked on their machine
  if (ev.triggerSource === 'ThisLocalAddin') return;                // our own writes
  if (validating) return;
  try {
    let job = null;
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(ev.worksheetId);
      ws.load('name');
      await ctx.sync();
      if (ws.name !== SHEET.CONTACTS) return;
      const { hdr } = await readContactsHeader(ctx);
      const ec = emailCol(hdr);
      if (!ec || !hdr.idx[COL.CHECK]) return;
      const rg = ws.getRange(ev.address);
      rg.load('rowIndex,rowCount,columnIndex,columnCount');
      await ctx.sync();
      const c0 = ec - 1;
      if (c0 < rg.columnIndex || c0 > rg.columnIndex + rg.columnCount - 1) return;
      const start = Math.max(rg.rowIndex + 1, 2);
      const end = Math.min(rg.rowIndex + rg.rowCount, start + 299);
      if (end >= start) job = { start, n: end - start + 1 };
    });
    if (job) await validateRows(job.start, job.n, false);
  } catch (e) { /* ignore event errors */ }
}

async function validateAll() {
  let rows = 0;
  await Excel.run(async ctx => { rows = (await readContacts(ctx)).rows; });
  if (rows < 2) return log('No contacts yet.');
  log(`Checking ${rows - 1} row(s)…`);
  const r = await validateRows(2, rows - 1, true);
  log(`Checked ${r.checked} email(s): ${r.bad} invalid, ${r.risky} risky.`);
}

async function validateRows(start, n, skipValid) {
  validating = true;
  try {
    let snap;
    await Excel.run(async ctx => {
      const { ws, hdr } = await readContactsHeader(ctx);
      const ec = emailCol(hdr);
      if (!ec || !hdr.idx[COL.CHECK]) throw new Error('Click "Set up sheets" first.');
      const get = c => { const r = ws.getRangeByIndexes(start - 1, c - 1, n, 1); r.load('values'); return r; };
      const e = get(ec), c = get(hdr.idx[COL.CHECK]), s = get(hdr.idx[COL.STATUS]), no = get(hdr.idx[COL.NOTES]);
      await ctx.sync();
      snap = { hdr, emails: e.values, checks: c.values, status: s.values, notes: no.values };
    });

    const zb = settings().zbKey;
    let checked = 0, bad = 0, risky = 0;
    const tasks = snap.emails.map((row, i) => async () => {
      const email = String(row[0]).trim();
      if (!email) { snap.checks[i][0] = ''; return; }
      if (skipValid && /^Valid/.test(snap.checks[i][0])) return;
      const res = await validateEmail(email, zb);
      snap.checks[i][0] = res;
      checked++;
      if (/^Invalid/.test(res)) bad++;
      if (/^Risky/.test(res)) risky++;
      if (snap.status[i][0] === ST.WRONG && !/^Invalid/.test(res)) { snap.status[i][0] = ''; snap.notes[i][0] = ''; }
    });
    await pool(tasks, 6);

    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(SHEET.CONTACTS);
      const put = (c, v) => { ws.getRangeByIndexes(start - 1, c - 1, n, 1).values = v; };
      put(snap.hdr.idx[COL.CHECK], snap.checks);
      put(snap.hdr.idx[COL.STATUS], snap.status);
      put(snap.hdr.idx[COL.NOTES], snap.notes);
      await ctx.sync();
    });
    return { checked, bad, risky };
  } finally {
    validating = false;
  }
}

async function validateEmail(raw, zbKey) {
  const email = String(raw || '').trim();
  if (!email) return '';
  const at = email.lastIndexOf('@');
  const local = email.slice(0, at), domain = email.slice(at + 1).toLowerCase();
  if (email.length > 254 || !EMAIL_RE.test(email) || email.includes('..') ||
      local.length > 64 || local.startsWith('.') || local.endsWith('.')) return 'Invalid: bad format';
  if (TYPOS[domain]) return `Invalid: typo? did you mean @${TYPOS[domain]}`;
  const mx = await domainHasMail(domain);
  if (mx === 'no') return 'Invalid: domain can\'t receive email';
  if (DISPOSABLE.includes(domain)) return 'Risky: disposable address';
  if (zbKey) {
    const r = await zeroBounce(email, zbKey);
    if (r) return r;
  }
  if (mx === 'unknown') return 'Risky: couldn\'t check domain';
  return zbKey ? 'Valid' : 'Valid (domain ok)';
}

const memCache = new Map();
function cacheGet(k) {
  if (memCache.has(k)) return memCache.get(k);
  const raw = lsGet('mmc:' + k);
  if (!raw) return null;
  try { const o = JSON.parse(raw); if (Date.now() < o.until) { memCache.set(k, o.v); return o.v; } } catch (e) { /* ignore */ }
  return null;
}
function cachePut(k, v, seconds) { memCache.set(k, v); lsSet('mmc:' + k, JSON.stringify({ v, until: Date.now() + seconds * 1000 })); }

async function domainHasMail(domain) {
  const hit = cacheGet('mx:' + domain);
  if (hit) return hit;
  let res = 'unknown';
  try {
    const mx = await dns(domain, 'MX');
    if (mx.Status === 3) res = 'no';
    else if (mx.Status === 0) {
      const ans = (mx.Answer || []).filter(a => a.type === 15);
      if (ans.length) res = ans.every(a => /^\s*0\s+\.\s*$/.test(a.data)) ? 'no' : 'yes';
      else {
        const a = await dns(domain, 'A');
        res = (a.Status === 0 && (a.Answer || []).some(x => x.type === 1)) ? 'yes' : 'no';
      }
    }
  } catch (e) { /* unknown */ }
  if (res !== 'unknown') cachePut('mx:' + domain, res, 21600);
  return res;
}

async function dns(name, type) {
  const q = `name=${encodeURIComponent(name)}&type=${type}`;
  try {
    const r = await fetch('https://dns.google/resolve?' + q);
    if (r.ok) return r.json();
  } catch (e) { /* try Cloudflare */ }
  const r = await fetch('https://cloudflare-dns.com/dns-query?' + q, { headers: { accept: 'application/dns-json' } });
  if (!r.ok) throw new Error('DNS lookup failed');
  return r.json();
}

async function zeroBounce(email, key) {
  const ck = 'zb:' + email.toLowerCase();
  const hit = cacheGet(ck);
  if (hit) return hit;
  try {
    const r = await fetch('https://api.zerobounce.net/v2/validate?api_key=' + encodeURIComponent(key) +
      '&email=' + encodeURIComponent(email) + '&ip_address=');
    if (!r.ok) return null;
    const j = await r.json();
    if (j.error) return null;
    const s = String(j.status || '').toLowerCase();
    const sub = String(j.sub_status || '').replace(/_/g, ' ');
    const out = {
      'valid': 'Valid (mailbox exists)',
      'invalid': 'Invalid: mailbox doesn\'t exist' + (sub ? ` (${sub})` : ''),
      'catch-all': 'Risky: domain accepts everything (catch-all)',
      'unknown': 'Risky: mailbox couldn\'t be verified',
      'spamtrap': 'Invalid: spam trap',
      'abuse': 'Risky: known complainer',
      'do_not_mail': 'Risky: ' + (sub || 'do not mail'),
    }[s];
    if (out) cachePut(ck, out, 21600);
    return out || null;
  } catch (e) { return null; }
}

// ───────────────────────── 2. Mail merge ─────────────────────────

async function readTemplate() {
  let t = null;
  await Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(SHEET.TEMPLATE);
    await ctx.sync();
    if (ws.isNullObject) return;
    const r = ws.getRange('B1:B2');
    r.load('values');
    await ctx.sync();
    t = { subject: String(r.values[0][0]).trim(), body: String(r.values[1][0]) };
  });
  if (!t || !t.subject || !t.body.trim()) throw new Error('Write your Subject (B1) and Body (B2) on the "Template" sheet first.');
  return t;
}

async function sendMerge(mode) {
  const s = settings();
  const tpl = await readTemplate();
  await getToken(false).catch(() => { throw new Error('Connect Outlook first.'); });

  let snap, rows;
  await Excel.run(async ctx => {
    snap = await readContacts(ctx);
    rows = mode === 'selected' ? await selectedRows(ctx) : null;
  });
  const { values, hdr } = snap;
  const ec = emailCol(hdr);
  if (!ec || !hdr.idx[COL.STATUS]) throw new Error('Click "Set up sheets" first.');
  if (mode === 'selected') {
    if (!rows) throw new Error('Select the rows to send to on the "Contacts" sheet first.');
    rows = rows.filter(r => r <= values.length);
  } else {
    rows = [];
    for (let r = 2; r <= values.length; r++) rows.push(r);
  }
  const stI = hdr.idx[COL.STATUS] - 1;
  const queue = rows.filter(r => {
    const row = values[r - 1];
    return String(row[ec - 1]).trim() && (row[stI] === '' || row[stI] === ST.FAILED);
  });
  if (!queue.length) {
    return log('Nothing to send. Rows that already have a Status are skipped so nobody gets the email twice. ' +
      'To resend, select them and click "Reset tracking".');
  }
  const batch = queue.slice(0, s.maxPerRun);
  const unknown = unknownFields(tpl, hdr);
  let msg = `Send "${tpl.subject}" to ${batch.length} contact(s) from ${me || 'your Outlook'}?`;
  if (queue.length > batch.length) msg += `\n\n${queue.length - batch.length} more will wait for the next run.`;
  if (unknown.length) msg += `\n\n⚠ No column matches: ${unknown.map(u => '{{' + u + '}}').join(', ')} (will be blank)`;
  if (!s.trackUrl) msg += '\n\n⚠ Open tracking is OFF (no Tracking URL in Settings).';
  if (!(await confirmBox(msg))) return;

  let sent = 0, wrong = 0, failed = 0;
  for (let i = 0; i < batch.length; i++) {
    const r = batch[i];
    const row = values[r - 1];
    const email = String(row[ec - 1]).trim();
    let check = String(row[hdr.idx[COL.CHECK] - 1] || '');
    if (!check) {
      check = await validateEmail(email, s.zbKey);
      await writeRow(r, { [COL.CHECK]: check });
    }
    if (/^Invalid/.test(check)) {
      await writeRow(r, { [COL.STATUS]: ST.WRONG, [COL.NOTES]: 'Not sent — ' + check });
      wrong++;
      continue;
    }
    const id = uuid();
    try {
      const m = buildMessage(tpl, rowObj(hdr, row), email, s, s.trackUrl ? `${s.trackUrl}?t=${id}` : '');
      const draft = await graph('POST', '/me/messages', m);
      await graph('POST', `/me/messages/${draft.id}/send`);
      await writeRow(r, {
        [COL.STATUS]: ST.SENT, [COL.SENT]: new Date(), [COL.OPENS]: 0, [COL.NOTES]: '',
        [COL.TRACK]: id, [COL.CONV]: draft.conversationId || '',
      });
      sent++;
    } catch (e) {
      const badRcpt = /recipient/i.test(e.code + ' ' + e.message);
      await writeRow(r, { [COL.STATUS]: badRcpt ? ST.WRONG : ST.FAILED, [COL.NOTES]: String(e.message).slice(0, 300) });
      if (badRcpt) wrong++; else failed++;
      if (e.status === 401 || e.status === 403) { log('Stopped: Microsoft refused access. Click Reconnect.'); break; }
    }
    log(`Sending… ${i + 1}/${batch.length}`);
    await sleep(Math.max(0, s.delaySec) * 1000);
  }
  log(`Done. Sent ${sent}, wrong email ${wrong}, failed ${failed}.`);
}

async function sendTest() {
  const tpl = await readTemplate();
  let snap, sel;
  await Excel.run(async ctx => { snap = await readContacts(ctx); sel = await selectedRows(ctx); });
  const r = (sel && sel[0]) || 2;
  const row = snap.values[r - 1] || [];
  if (!me) await loadMe();
  const m = buildMessage(tpl, rowObj(snap.hdr, row), me, {}, '');
  m.subject = '[TEST] ' + m.subject;
  await graph('POST', '/me/sendMail', { message: m, saveToSentItems: true });
  log(`Test sent to ${me} using row ${r}'s data.`);
}

function buildMessage(tpl, rec, to, s, pixelUrl) {
  const isHtml = /<\/?[a-z][^>]*>/i.test(tpl.body);
  let body = isHtml ? tpl.body : esc(tpl.body).replace(/\r?\n/g, '<br>');
  body = merge(body, rec, true);
  if (!isHtml) body = `<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt">${body}</div>`;
  if (pixelUrl) body += `<img src="${esc(pixelUrl)}" width="1" height="1" alt="" style="width:1px;height:1px;border:0;opacity:0">`;
  const list = v => String(v || '').split(/[,;]/).map(x => x.trim()).filter(Boolean).map(a => ({ emailAddress: { address: a } }));
  const m = {
    subject: merge(tpl.subject, rec, false),
    body: { contentType: 'HTML', content: body },
    toRecipients: [{ emailAddress: { address: to } }],
  };
  if (list(s.cc).length) m.ccRecipients = list(s.cc);
  if (list(s.bcc).length) m.bccRecipients = list(s.bcc);
  return m;
}

function merge(text, rec, escape) {
  return String(text).replace(/{{\s*([^}]+?)\s*}}/g, (m, key) => {
    const v = rec[key.toLowerCase()];
    if (v === undefined || v === null) return '';
    const sv = String(v);
    return escape ? esc(sv) : sv;
  });
}

function unknownFields(tpl, hdr) {
  const known = hdr.list.map(h => h.toLowerCase());
  const found = new Set();
  (tpl.subject + ' ' + tpl.body).replace(/{{\s*([^}]+?)\s*}}/g, (m, k) => { found.add(k); return m; });
  return [...found].filter(k => !known.includes(k.toLowerCase()));
}

// ───────────────────────── 3. Tracking ─────────────────────────

async function checkNow() {
  await getToken(false).catch(() => { throw new Error('Connect Outlook first.'); });
  const o = await pollOpens();
  const r = await checkInbox();
  log(`Checked: ${o} new open(s), ${r.replied} reply(ies), ${r.bounced} bounce(s) (${r.scanned} new Outlook messages scanned).`);
}

/** Asks the tracker (Tracker.gs web app) which emails were opened. */
async function pollOpens() {
  const s = settings();
  if (!s.trackUrl) return 0;
  let snap;
  await Excel.run(async ctx => { snap = await readContacts(ctx); });
  const { values, hdr } = snap;
  if (!hdr.idx[COL.TRACK]) return 0;
  const I = k => hdr.idx[k] - 1;
  const watch = [];
  for (let r = 2; r <= values.length; r++) {
    const row = values[r - 1];
    const id = String(row[I(COL.TRACK)] || '');
    if (id && [ST.SENT, ST.OPENED, ST.REPLIED].includes(row[I(COL.STATUS)])) watch.push({ r, id, row });
  }
  let updated = 0;
  for (let i = 0; i < watch.length; i += 40) {
    const chunk = watch.slice(i, i + 40);
    let data = {};
    try {
      const res = await fetch(`${s.trackUrl}?opens=${chunk.map(x => x.id).join(',')}`);
      data = await res.json();
    } catch (e) { continue; }
    const writes = [];
    chunk.forEach(x => {
      const sentAt = asDate(x.row[I(COL.SENT)]);
      // Ignore hits in the first 20s after sending: usually security scanners, not people.
      const times = (data[x.id] || []).filter(t => !sentAt || t > sentAt.getTime() + 20000);
      const prev = Number(x.row[I(COL.OPENS)]) || 0;
      if (times.length > prev) {
        const vals = { [COL.OPENS]: times.length };
        if (!x.row[I(COL.OPENED)]) vals[COL.OPENED] = new Date(Math.min(...times));
        if (x.row[I(COL.STATUS)] === ST.SENT) vals[COL.STATUS] = ST.OPENED;
        writes.push([x.r, vals]);
        if (!prev) updated++;
      }
    });
    if (writes.length) {
      await Excel.run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(SHEET.CONTACTS);
        writes.forEach(([r, v]) => setCells(ws, r, hdr, v));
        await ctx.sync();
      });
    }
  }
  return updated;
}

/** Reads new Outlook mail and marks Bounced / Replied. */
async function checkInbox() {
  const result = { scanned: 0, replied: 0, bounced: 0 };
  let snap;
  await Excel.run(async ctx => { snap = await readContacts(ctx); });
  const { values, hdr } = snap;
  const ec = emailCol(hdr);
  if (!ec || !hdr.idx[COL.STATUS]) return result;
  const I = k => hdr.idx[k] - 1;

  const byEmail = {}, byConv = {};
  let oldest = null;
  for (let r = 2; r <= values.length; r++) {
    const row = values[r - 1];
    const sentAt = asDate(row[I(COL.SENT)]);
    if (![ST.SENT, ST.OPENED, ST.REPLIED].includes(row[I(COL.STATUS)]) || !sentAt) continue;
    const email = String(row[ec - 1]).trim().toLowerCase();
    (byEmail[email] = byEmail[email] || []).push({ r, sentAt });
    const conv = row[I(COL.CONV)];
    if (conv) byConv[conv] = { r, sentAt };
    if (!oldest || sentAt < oldest) oldest = sentAt;
  }
  if (!oldest) return result;
  if (!me) await loadMe();

  const ds = Office.context.document.settings;
  const since = new Date(Math.max(Number(ds.get('inboxSince')) || oldest.getTime() - 60000, Date.now() - 30 * 864e5));
  const status = {};
  const statusOf = r => status[r] || values[r - 1][I(COL.STATUS)];
  const writes = [];
  const set = (r, vals) => { writes.push([r, vals]); if (vals[COL.STATUS]) status[r] = vals[COL.STATUS]; };

  let url = '/me/messages?$filter=' + encodeURIComponent('receivedDateTime ge ' + since.toISOString()) +
    '&$orderby=receivedDateTime asc&$top=50&$select=id,subject,from,receivedDateTime,conversationId,bodyPreview';
  let lastSeen = since.getTime();
  while (url && result.scanned < 1500) {
    const page = await graph('GET', url);
    for (const m of page.value || []) {
      result.scanned++;
      const recv = new Date(m.receivedDateTime);
      lastSeen = Math.max(lastSeen, recv.getTime());
      const from = String((m.from && m.from.emailAddress && m.from.emailAddress.address) || '').toLowerCase();
      if (from && from === me) continue;
      const subj = String(m.subject || '');
      const conv = byConv[m.conversationId];

      if (isBounce(from, subj)) {
        const full = await graph('GET', `/me/messages/${m.id}?$select=body`);
        const text = ((full.body && full.body.content) || '') + ' ' + (m.bodyPreview || '');
        const hit = new Set();
        (text.match(EMAIL_RE_G) || []).forEach(a =>
          (byEmail[a.toLowerCase()] || []).forEach(x => { if (recv > x.sentAt) hit.add(x.r); }));
        if (conv && recv > conv.sentAt) hit.add(conv.r);
        hit.forEach(r => {
          if (statusOf(r) === ST.BOUNCED) return;
          set(r, { [COL.STATUS]: ST.BOUNCED, [COL.BOUNCED]: recv, [COL.NOTES]: 'Bounce: ' + bounceReason(text) });
          result.bounced++;
        });
        continue;
      }
      const hit = new Set();
      (byEmail[from] || []).forEach(x => { if (recv > x.sentAt) hit.add(x.r); });
      if (conv && recv > conv.sentAt) hit.add(conv.r);
      const auto = /^(automatic reply|auto(matic)?[- ]?(reply|response)|out of (the )?office|autoreply)/i.test(subj);
      hit.forEach(r => {
        const st = statusOf(r);
        if (st === ST.BOUNCED || st === ST.REPLIED) return;
        if (auto) set(r, { [COL.NOTES]: 'Auto-reply: ' + subj.slice(0, 120) });
        else {
          set(r, { [COL.STATUS]: ST.REPLIED, [COL.REPLIED]: recv,
            [COL.NOTES]: 'Reply: ' + String(m.bodyPreview || '').replace(/\s+/g, ' ').slice(0, 160) });
          result.replied++;
        }
      });
    }
    url = page['@odata.nextLink'] || null;
  }
  if (writes.length) {
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(SHEET.CONTACTS);
      writes.forEach(([r, v]) => setCells(ws, r, hdr, v));
      await ctx.sync();
    });
  }
  ds.set('inboxSince', String(url ? lastSeen : Math.max(lastSeen, Date.now() - 10 * 60000)));
  await new Promise(res => ds.saveAsync(res));
  return result;
}

function isBounce(from, subject) {
  return /mailer-daemon|postmaster|microsoftexchange|mail delivery subsystem/i.test(from) ||
    /^(undeliverable|undelivered|delivery status notification|delivery has failed|mail delivery failed|returned mail|failure notice|message not delivered|delivery failure)/i.test(subject);
}

function bounceReason(text) {
  const plain = String(text).replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ');
  const m = plain.match(/(5\.\d\.\d+[^.]{0,120}|(user|mailbox|recipient|address)[^.]{0,40}(not found|unknown|doesn't exist|does not exist|unavailable|rejected|full)[^.]{0,60})/i);
  return (m ? m[0] : plain.slice(0, 140)).trim();
}

async function resetSelected() {
  let rows = null, hdr;
  await Excel.run(async ctx => { rows = await selectedRows(ctx); ({ hdr } = await readContactsHeader(ctx)); });
  if (!rows) throw new Error('Select rows on the "Contacts" sheet first.');
  if (!(await confirmBox(`Clear tracking for ${rows.length} row(s) so they can be emailed again?`, 'Clear'))) return;
  const clear = [COL.STATUS, COL.SENT, COL.OPENED, COL.OPENS, COL.REPLIED, COL.BOUNCED, COL.NOTES, COL.TRACK, COL.CONV];
  await Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets.getItem(SHEET.CONTACTS);
    rows.forEach(r => clear.forEach(c => { if (hdr.idx[c]) ws.getCell(r - 1, hdr.idx[c] - 1).values = [['']]; }));
    await ctx.sync();
  });
  log(`Reset ${rows.length} row(s).`);
}

// ───────────────────────── Small helpers ─────────────────────────

function log(msg) {
  const el = document.getElementById('log');
  const t = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  if (el.textContent === 'Ready.') el.textContent = '';
  if (/^Sending… /.test(msg) && el.lastChild && /Sending… /.test(el.lastChild.textContent)) el.lastChild.remove();
  const line = document.createElement('div');
  line.textContent = `${t}  ${msg}`;
  el.appendChild(line);
  el.scrollTop = el.scrollHeight;
}

function confirmBox(text, yesLabel) {
  return new Promise(resolve => {
    const modal = document.getElementById('modal');
    document.getElementById('modalText').textContent = text;
    const yes = document.getElementById('modalYes'), no = document.getElementById('modalNo');
    yes.textContent = yesLabel || 'Send';
    yes.disabled = false; no.disabled = false;
    modal.style.display = 'flex';
    const done = v => { modal.style.display = 'none'; yes.onclick = no.onclick = null; resolve(v); };
    yes.onclick = () => done(true);
    no.onclick = () => done(false);
  });
}

async function pool(tasks, size) {
  let i = 0;
  const worker = async () => { while (i < tasks.length) { const t = tasks[i++]; await t(); } };
  await Promise.all(Array.from({ length: Math.min(size, tasks.length) }, worker));
}

function colLetter(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function uuid() {
  if (crypto.randomUUID) return crypto.randomUUID();
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => {
    const r = crypto.getRandomValues(new Uint8Array(1))[0] % 16;
    return (c === 'x' ? r : (r & 0x3) | 0x8).toString(16);
  });
}

const sleep = ms => new Promise(r => setTimeout(r, ms));
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
function lsGet(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }
function lsSet(k, v) { try { localStorage.setItem(k, v); } catch (e) { /* storage blocked */ } }

// Rejection Entry: Scrap Note Photo -> Rows in DATA tab
// Master lists (items, machines, defects) are built into Lists.gs. A Master tab is optional
// (A Item Code | B Item Name | C Key | D Machine | E Defect Master) and is read too if it exists.
// Script Properties > GEMINI_API_KEY, then Deploy > Web app.

const DATA_TAB = 'DATA ';
const MASTER_TAB = 'Master';

// Fast uses the lightest model first (it does not "think", so it answers in seconds).
// More accurate uses the stronger model first.
const FAST_MODELS = ['gemini-3.1-flash-lite', 'gemini-flash-latest', 'gemini-3.5-flash'];
const ACCURATE_MODELS = ['gemini-3.5-flash', 'gemini-flash-latest', 'gemini-3.1-flash-lite'];

const MASTER_SOURCE_ID = 'PASTE_MASTER_SHEET_ID_HERE';
const MASTER_SOURCE_TAB = 'Master';

const SHED_MACHINES = {
  'Shed-A': ['ROLLING', 'HD', 'BM', 'CLG', 'CR', 'TRM', 'CA'],
  'Shed-B': ['NUT', 'DRILL', 'PRESS', 'TAPPING', 'CNC', 'TB'],
  'Final': []
};

const SECTION_ALIAS = {
  RL: 'ROLLING', PE: 'ROLLING', CLS: 'CLG', TM: 'TRM',
  DD: 'PRESS', PP: 'PRESS', D: 'DRILL', DR: 'DRILL', TA: 'TAPPING',
  NT: 'NUT', UT: 'NUT', NU: 'NUT', N: 'NUT'
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Rejection Entry')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getTab(name) {
  const tabs = SpreadsheetApp.getActive().getSheets();
  const tab = tabs.find(t => t.getName().trim().toLowerCase() === name.trim().toLowerCase());
  if (!tab) {
    throw new Error('Tab "' + name.trim() + '" not found. Available tabs: ' +
      tabs.map(t => '"' + t.getName() + '"').join(', '));
  }
  return tab;
}

function setupMaster() {
  if (MASTER_SOURCE_ID === 'PASTE_MASTER_SHEET_ID_HERE') {
    throw new Error('Please replace MASTER_SOURCE_ID with the real Sheet ID.');
  }
  const src = SpreadsheetApp.openById(MASTER_SOURCE_ID).getSheetByName(MASTER_SOURCE_TAB);
  if (!src) throw new Error('Source tab "' + MASTER_SOURCE_TAB + '" not found.');
  const lastRow = src.getLastRow();
  if (lastRow < 1) throw new Error('The source Master sheet is empty.');
  const values = src.getRange(1, 1, lastRow, 5).getValues();
  const ss = SpreadsheetApp.getActive();
  let tab = ss.getSheets().find(t => t.getName().trim().toLowerCase() === MASTER_TAB.toLowerCase());
  if (!tab) tab = ss.insertSheet(MASTER_TAB);
  tab.clearContents();
  tab.getRange(1, 1, values.length, 5).setValues(values);
  tab.setFrozenRows(1);
  clearMasterCache();
  Logger.log('Master tab ready with ' + Math.max(0, values.length - 1) + ' rows.');
}

// ---------- master lists ----------

function readMaster_() {
  const rows = getTab(MASTER_TAB).getDataRange().getValues().slice(1);
  const items = [], machines = [], defects = [];
  rows.forEach(r => {
    if (r[0]) items.push({ code: String(r[0]).trim(), key: String(r[2] || (r[0] + ' : ' + r[1])).trim() });
    if (r[3]) machines.push(String(r[3]).trim());
    if (r[4]) defects.push(String(r[4]).trim());
  });
  return { items: items, machines: [...new Set(machines)], defects: [...new Set(defects)] };
}

function builtInMaster_() {
  return {
    items: MASTER_ITEMS.map(k => {
      const p = k.indexOf(' :');
      return { code: (p < 0 ? k : k.slice(0, p)).trim(), key: k.trim() };
    }),
    machines: MASTER_MACHINES.slice(),
    defects: MASTER_DEFECTS.slice()
  };
}

function mergeMaster_(a, b) {
  const seen = new Set(a.items.map(i => i.key));
  const items = a.items.slice();
  b.items.forEach(i => { if (!seen.has(i.key)) { seen.add(i.key); items.push(i); } });
  return {
    items: items,
    machines: [...new Set(a.machines.concat(b.machines))],
    defects: [...new Set(a.defects.concat(b.defects))]
  };
}

// Built-in lists (Lists.gs) plus whatever is in the optional Master tab.
// The tab part is cached for 5 minutes. After editing the tab by hand run clearMasterCache() or wait 5 minutes.
function loadMaster() {
  const cache = CacheService.getScriptCache();
  let tab = null;
  try { const hit = cache.get('master_v1'); if (hit) tab = JSON.parse(hit); } catch (e) { /* read the sheet */ }
  if (!tab) {
    try { tab = readMaster_(); } catch (e) { tab = { items: [], machines: [], defects: [] }; } // no Master tab is fine
    try { cache.put('master_v1', JSON.stringify(tab), 300); } catch (e) { /* too big for cache, fine */ }
  }
  return mergeMaster_(builtInMaster_(), tab);
}

function clearMasterCache() {
  CacheService.getScriptCache().remove('master_v1');
}

function getFormData(shed) {
  const m = loadMaster();
  const families = SHED_MACHINES[shed] || [];
  return {
    items: m.items.map(i => i.key),
    machines: m.machines.filter(x => families.some(f => x.toUpperCase().startsWith(f.toUpperCase()))),
    defects: m.defects,
    needMachine: families.length > 0
  };
}

// ---------- Gemini ----------

function readPhoto(base64, mime, shed, mode, dateText) {
  if (!base64) throw new Error('Photo data is missing.');
  if (!SHED_MACHINES.hasOwnProperty(shed)) throw new Error('Invalid shed selected: ' + shed);
  const m = loadMaster();

  const where = shed === 'Final'
    ? '- section and machine_no: this page has no machines, use null for both.'
    : '- section and machine_no: the machine is written at the left edge of the line, in or next to the S.No. column, for example NUT-04, D-2 or D2 (drill), PP-03 (press), TA 1 (tapping), RL 02, HD 01, BM 4, CLS 2. It is either on every line or once for a group of lines (then it applies to every line below until the next label). Put the letters in section and the number in machine_no. The left edge of the photo may be cut, write only the letters you can see.';

  const prompt = [
    'This is a handwritten Scrap Note page from a forging plant. Shed: ' + shed + '.',
    'Return ONLY a JSON array, one object per filled line, nothing before or after it:',
    '{"section":"NUT","machine_no":4,"drg_no":"309(A)","produced":12000,"scrap":150,"defects":[{"written":"Setting PC","name":"SETTING PC","qty":150}],"unsure":["produced"]}',
    'Rules:',
    where,
    '- Running totals written under a group of lines (a number with no drawing number) are not lines, skip them.',
    '- drg_no: exactly as written, keep letters, brackets or slash after the number (309(A), 247/T, 1005A) and leading zeros. Never guess. If a digit is unclear add "drg_no" to unsure.',
    '- produced and scrap: plain numbers exactly as written. A dash or nil is 0. Empty cell is null. A line with a dash for scrap and no defect is still a line, return it with defects [].',
    '- Keep every value on the horizontal line of its own row, never take a number from the row above or below.',
    '- Every line is its own object. The same drawing can appear twice, return both, never merge or skip.',
    '- defects: "written" is the handwriting copied letter by letter, do not fix or shorten it. "name" is the spelling from the defect list only if it is clearly the same defect, otherwise null. Never force a match.',
    '- If a defect has no separate quantity, qty is null.',
    '- unsure: names of the fields you are not sure about.',
    '- Skip completely empty lines.',
    'Defect list: ' + m.defects.join(', ')
  ].join('\n');

  const models = mode === 'accurate' ? ACCURATE_MODELS : FAST_MODELS;
  const rows = matchRows(parseRows_(callGemini_(base64, mime, prompt, models)), shed, m);
  // the result is also kept in the Inbox tab, so the page open on the computer shows it too
  return { id: storeBatch_(rows, shed, dateText), rows: rows };
}

function parseRows_(text) {
  const s = text.indexOf('['), e = text.lastIndexOf(']');
  if (s < 0 || e < 0) throw new Error('Could not read a table from this photo. Try a clearer photo.');
  try {
    const out = JSON.parse(text.slice(s, e + 1));
    if (!Array.isArray(out)) throw new Error('not an array');
    return out;
  } catch (x) {
    throw new Error('Gemini answer was not valid JSON. Please try again.');
  }
}

function callGemini_(base64, mime, prompt, models) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) throw new Error('GEMINI_API_KEY is missing in Script Properties.');
  models = models || FAST_MODELS;

  // "thinking" makes reading slow and is not needed for copying handwriting. Lite models do not think.
  // Other models switch it off in different ways, so the settings are tried in order (and are kept per model).
  const THINK_ALL = [{ thinkingBudget: 0 }, { thinkingLevel: 'low' }, null];
  const bodyFor = t => {
    const cfg = { temperature: 0, responseMimeType: 'application/json', maxOutputTokens: 8192 };
    if (t) cfg.thinkingConfig = t;
    return JSON.stringify({
      contents: [{ parts: [
        { inline_data: { mime_type: mime || 'image/jpeg', data: base64 } },
        { text: prompt }
      ] }],
      generationConfig: cfg
    });
  };

  const started = Date.now();
  const errors = [];
  for (let i = 0; i < models.length; i++) {
    const model = models[i];
    const thinkList = /lite/i.test(model) ? [null] : THINK_ALL;
    let think = 0, attempt = 0;
    while (attempt < 2) {
      if (Date.now() - started > 200000) throw new Error('Gemini is too slow right now. Try again later. Errors: ' + errors.join(' | '));
      let res;
      try {
        res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true,
          headers: { 'x-goog-api-key': apiKey }, payload: bodyFor(thinkList[think])
        });
      } catch (e) {
        errors.push(model + ' -> ' + String(e).slice(0, 120));
        break;
      }
      const code = res.getResponseCode();
      const body = res.getContentText();
      if (code === 200) {
        const data = JSON.parse(body);
        const parts = (((data.candidates || [])[0] || {}).content || {}).parts || [];
        const text = parts.filter(p => !p.thought).map(p => p.text || '').join('');
        if (text.trim()) return text;
        errors.push(model + ' -> empty answer');
        break;
      }
      errors.push(model + ' -> ' + code + ': ' + body.slice(0, 200));
      if (code === 400 && /think/i.test(body) && think < thinkList.length - 1) { think++; continue; } // this model wants another thinking setting
      if (code === 400 || code === 401 || code === 403) throw new Error('Gemini error ' + errors[errors.length - 1]);
      if (code === 429 || code === 500 || code === 502 || code === 503 || code === 504) {
        attempt++;
        if (attempt < 2) Utilities.sleep(2000);
        continue;
      }
      break;
    }
  }
  throw new Error('Gemini is busy or the model was not found. Errors: ' + errors.join(' | '));
}

// Run once from the Apps Script editor (Run > testModels, then View > Logs).
// It shows which model names work with your key and how many seconds each takes.
function testModels() {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) throw new Error('GEMINI_API_KEY is missing in Script Properties.');
  const all = FAST_MODELS.concat(ACCURATE_MODELS).filter((x, i, a) => a.indexOf(x) === i);
  all.forEach(model => {
    const t = Date.now();
    let out;
    try {
      const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'x-goog-api-key': apiKey },
        payload: JSON.stringify({ contents: [{ parts: [{ text: 'Reply with the word OK' }] }] })
      });
      out = res.getResponseCode() + ' ' + res.getContentText().replace(/\s+/g, ' ').slice(0, 150);
    } catch (e) {
      out = 'ERROR ' + String(e).slice(0, 100);
    }
    Logger.log(model + ': ' + ((Date.now() - t) / 1000) + ' s -> ' + out);
  });
}

// ---------- inbox: a photo read on one device shows up on every open page ----------

const INBOX_TAB = 'Inbox';   // columns: id | created (ms) | shed | date | status | rows (json)

function inboxSheet_(create) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(INBOX_TAB);
  if (!sh && create) {
    sh = ss.insertSheet(INBOX_TAB);
    sh.appendRow(['id', 'created (ms)', 'shed', 'date', 'status', 'rows (json)']);
    sh.getRange('D:D').setNumberFormat('@');   // keep the date as text
  }
  return sh;
}

function findBatchRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

// returns the batch id, or '' when it could not be stored (the page then works on this device only)
function storeBatch_(rows, shed, dateText) {
  try {
    const json = JSON.stringify(rows);
    if (json.length > 45000) return '';   // a cell holds 50,000 characters
    const id = 'b' + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36);
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sh = inboxSheet_(true);
      if (sh.getLastRow() > 300) sh.deleteRows(2, 150);   // keep the tab small, oldest go first
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 4).setNumberFormat('@');
      sh.getRange(row, 1, 1, 6).setValues([[id, Date.now(), shed, String(dateText || ''), 'pending', json]]);
    } finally {
      lock.releaseLock();
    }
    return id;
  } catch (e) {
    return '';
  }
}

// called by every open page every few seconds. known = batch ids the page already has.
// Returns all ids that are still waiting, and the full data of the ones the page does not have yet.
function getInbox(known) {
  const sh = inboxSheet_(false);
  const out = { pending: [], batches: [] };
  if (!sh) return out;
  const last = sh.getLastRow();
  if (last < 2) return out;
  const from = Math.max(2, last - 199);
  const have = new Set(known || []);
  const cutoff = Date.now() - 24 * 3600 * 1000;
  sh.getRange(from, 1, last - from + 1, 6).getValues().forEach(v => {
    if (String(v[4]) !== 'pending' || Number(v[1]) < cutoff) return;
    const id = String(v[0]);
    out.pending.push(id);
    if (have.has(id)) return;
    try {
      out.batches.push({ id: id, created: Number(v[1]), shed: String(v[2]), date: String(v[3]), rows: JSON.parse(String(v[5])) });
    } catch (e) { /* unreadable row, ignore */ }
  });
  return out;
}

// the person removed a batch on one device (wrong photo), it disappears everywhere
function discardBatch(id) {
  const sh = inboxSheet_(false);
  if (!sh || !id) return;
  const row = findBatchRow_(sh, id);
  if (row) { sh.getRange(row, 5).setValue('discarded'); sh.getRange(row, 6).clearContent(); }
}

// ---------- matching ----------

function norm_(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }

function dist_(a, b) {
  const dp = [];
  for (let i = 0; i <= a.length; i++) dp[i] = [i];
  for (let j = 1; j <= b.length; j++) dp[0][j] = j;
  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    }
  }
  return dp[a.length][b.length];
}

// "AFL-4-309(A)", "309(A)", "025" -> {n:'309', suf:'A'} / {n:'25', suf:''}
function splitDrg_(text) {
  const t = String(text == null ? '' : text).toUpperCase().trim().replace(/^\(?AFL3?-[A-Z0-9]+-/, '');
  const k = t.match(/^\(?\s*0*(\d+)\s*(.*)$/);
  return k ? { n: k[1], suf: k[2].replace(/[^A-Z0-9]/g, '') } : null;
}

function matchDefect_(written, list) {
  // Register shorthand: "o/s" means oversize, the master spells it OVER
  const n = norm_(String(written == null ? '' : written).replace(/O\/S/gi, 'OVER'));
  if (!n) return { name: '', note: '' };
  const exact = list.find(x => norm_(x) === n);
  if (exact) return { name: exact, note: '' };
  let best = null, bestD = 99, tie = false;
  list.forEach(x => {
    const d = dist_(n, norm_(x));
    if (d < bestD) { bestD = d; best = x; tie = false; } else if (d === bestD) { tie = true; }
  });
  if (best && !tie && bestD <= (n.length <= 6 ? 1 : 2)) return { name: best, note: '"' + written + '" read as ' + best };
  return { name: '', note: '' };
}

function matchRows(raw, shed, m) {
  const families = SHED_MACHINES[shed] || [];
  const hasMachines = families.length > 0;
  const isBlank = v => v == null || /^\s*(["'\u201c\u201d]|do|same|-)?\s*$/i.test(String(v));
  let lastSection = '';

  const perLine = raw.map(r => {
    const flags = [];
    if (Array.isArray(r.unsure) && r.unsure.length) flags.push('Model is unsure about: ' + r.unsure.join(', '));

    // item
    let key = '', cands = [];
    const want = splitDrg_(r.drg_no);
    if (!want) {
      flags.push('Drawing no unreadable');
    } else {
      const same = m.items.filter(i => { const p = splitDrg_(i.code); return p && p.n === want.n; });
      const exact = same.filter(i => splitDrg_(i.code).suf === want.suf);
      if (exact.length === 1) {
        key = exact[0].key;
        if (!want.suf && same.length > 1) { cands = same.map(i => i.key); flags.push('Other variants of this number exist, check the item'); }
      } else if (exact.length > 1) {
        cands = exact.map(i => i.key);
        flags.push('More than one item has this drawing number, pick one');
      } else if (same.length === 1) {
        key = same[0].key;
        flags.push('Item ' + r.drg_no + ' has a different variant in master, check it');
      } else if (same.length > 1) {
        cands = same.map(i => i.key);
        flags.push('This variant of ' + r.drg_no + ' is not in master, pick one');
      } else {
        flags.push('Item ' + r.drg_no + ' not in master');
      }
    }

    // machine
    if (!isBlank(r.section)) lastSection = String(r.section).toUpperCase().replace(/[^A-Z]/g, '');
    let machine = '';
    if (hasMachines) {
      const family = SECTION_ALIAS[lastSection] || lastSection;
      let no = parseInt(r.machine_no, 10);
      if (isNaN(no)) { const d = String(r.section || '').match(/\d+/); if (d) no = parseInt(d[0], 10); }
      if (!family || isNaN(no)) {
        flags.push('Section or machine number missing');
      } else {
        machine = m.machines.find(x => {
          const p = x.toUpperCase().split('-');
          return p[0] === family.toUpperCase() && parseInt(p[1], 10) === no;
        }) || '';
      }
      if (!machine) flags.push('Machine not matched');
    }

    // defects: the sheet takes one defect per row, so a line with two defects becomes two rows
    const list = Array.isArray(r.defects) ? r.defects : [];
    const found = list.map(d => {
      const written = String((d && (d.written || d.name)) || '').trim();
      const res = matchDefect_(written, m.defects);
      let name = res.name, note = res.note;
      if (!name && d && d.name) {
        const guess = m.defects.find(x => norm_(x) === norm_(d.name));
        if (guess) { name = guess; note = '"' + written + '" read as ' + guess + ', check'; }
      }
      return { written: written, name: name, note: note, qty: (d && d.qty != null) ? d.qty : null };
    });
    if (found.length === 1 && found[0].qty == null && r.scrap != null) found[0].qty = r.scrap;
    // a dash for scrap is a normal line (production, no rejection), only a line with scrap needs a defect
    if (!found.length && Number(r.scrap) !== 0) flags.push('No defect found on this line');
    if (found.some(d => d.qty == null)) {
      flags.push('Defect quantity missing');
    } else if (found.length && found.reduce((sum, d) => sum + Number(d.qty), 0) !== Number(r.scrap)) {
      flags.push('Defects do not add up to scrap ' + r.scrap);
    }

    // quantities
    const produced = Number(r.produced), scrap = Number(r.scrap);
    if (r.produced == null || !(produced > 0)) flags.push('Produced qty missing');
    if (produced > 0 && scrap > produced) flags.push('Scrap is more than produced, check');

    const base = { key: key, cands: cands, machine: machine, produced: r.produced == null ? '' : r.produced };
    const parts = found.length ? found : [{ written: '', name: '', note: '', qty: null }];
    return parts.map(d => {
      const f = flags.slice();
      if (found.length) {
        if (!d.name) f.push('Defect "' + d.written + '" not in master');
        else if (d.note) f.push(d.note);
      }
      return Object.assign({}, base, { defect: { name: d.name || d.written, qty: d.qty == null ? '' : d.qty }, flags: f });
    });
  });
  return [].concat.apply([], perLine);
}

// ---------- save ----------

// A typed item can be a full key, a code, or just a number. A number that is not in master follows the AFL-D-<number> rule.
function fixKey_(text, m) {
  const t = String(text == null ? '' : text).trim();
  if (!t) return { key: '', note: '' };
  const exact = m.items.find(i => i.key === t);
  if (exact) return { key: exact.key, note: '' };
  const at = t.indexOf(' :');
  let code = (at >= 0 ? t.slice(0, at) : t).trim();
  const name = at >= 0 ? t.slice(at + 2).trim() : '';

  const byCode = m.items.find(i => i.code.toUpperCase() === code.toUpperCase());
  if (byCode) return { key: byCode.key, note: '' };

  if (/^\d/.test(code)) {
    const want = splitDrg_(code);
    const same = want ? m.items.filter(i => { const p = splitDrg_(i.code); return p && p.n === want.n && p.suf === want.suf; }) : [];
    if (same.length === 1) return { key: same[0].key, note: '' };
    if (same.length > 1) return { key: '', note: 'skipped: several items have number ' + code + ', pick the item' };
    code = 'AFL-D-' + code;
  }
  return { key: code + ' : ' + name, note: 'new item ' + code + ' saved as typed (not in master)' };
}

// Saves what it can and returns notes instead of stopping. Only a missing item makes a line unusable.
function saveRows(rows, shed, dateText, batchId) {
  if (!dateText) throw new Error('Pick the date first.');
  if (!SHED_MACHINES.hasOwnProperty(shed)) throw new Error('Invalid shed selected.');
  if (!Array.isArray(rows) || !rows.length) throw new Error('No rows to save.');

  const m = loadMaster();
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  let date;
  try { date = Utilities.parseDate(String(dateText), tz, 'yyyy-MM-dd'); }
  catch (e) { throw new Error('Invalid date format.'); }
  const day = Utilities.formatDate(date, tz, 'yyyy-MM-dd');

  const notes = [], clean = [];
  rows.forEach((r, i) => {
    const n = i + 1;
    const k = fixKey_(r.key, m);
    if (!k.key) { notes.push('Line ' + n + ' ' + (k.note || 'skipped: no item')); return; }
    if (k.note) notes.push('Line ' + n + ': ' + k.note);

    const d = r.defect || {};
    const typed = String(d.name == null ? '' : d.name).trim();
    const inMaster = m.defects.find(x => norm_(x) === norm_(typed));
    const defect = inMaster || typed.toUpperCase();
    if (typed && !inMaster) notes.push('Line ' + n + ': defect "' + typed + '" saved as typed (not in master)');
    if (!typed) notes.push('Line ' + n + ': no defect name');

    const produced = Number(r.produced), qty = Number(d.qty);
    if (!(produced > 0)) notes.push('Line ' + n + ': produced qty missing');
    if (!(qty > 0)) notes.push('Line ' + n + ': defect qty missing');
    clean.push({ n: n, key: k.key, machine: String(r.machine || '').trim(), produced: produced > 0 ? produced : '', defect: defect, qty: qty > 0 ? qty : '' });
  });
  if (!clean.length) return { saved: 0, notes: notes, done: false };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // a batch saved on another device in the meantime must not be saved again
    let inboxSh = null, inboxRow = 0;
    if (batchId) {
      inboxSh = inboxSheet_(false);
      if (inboxSh) {
        inboxRow = findBatchRow_(inboxSh, batchId);
        if (inboxRow && String(inboxSh.getRange(inboxRow, 5).getValue()) !== 'pending') {
          throw new Error('This batch was already saved or removed on another device.');
        }
      }
    }
    const finish = () => {
      if (inboxRow) { inboxSh.getRange(inboxRow, 5).setValue('saved'); inboxSh.getRange(inboxRow, 6).clearContent(); }
    };

    const sh = getTab(DATA_TAB);
    const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

    // last record is found from column A, the formula columns run down to the last row
    let lastRow = 1, lastNo = 0;
    const lastSheetRow = sh.getLastRow();
    if (lastSheetRow >= 2) {
      sh.getRange(2, 1, lastSheetRow - 1, 1).getValues().forEach((v, i) => {
        if (v[0] !== '' && v[0] != null) { lastRow = i + 2; lastNo = Math.max(lastNo, Number(v[0]) || 0); }
      });
    }

    // lines already saved earlier (date, shed, item, machine, produced, defect) are skipped
    const seen = {};
    const from = Math.max(2, lastRow - 299);
    if (lastRow >= from) {
      sh.getRange(from, 1, lastRow - from + 1, 14).getValues().forEach(v => {
        const dd = v[2] instanceof Date ? Utilities.formatDate(v[2], tz, 'yyyy-MM-dd') : String(v[2]);
        seen[[dd, v[3], v[4], v[6], Number(v[7]), v[8]].join('|')] = true;
      });
    }
    const todo = clean.filter(r => {
      if (seen[[day, shed, r.key, r.machine, Number(r.produced), r.defect].join('|')]) {
        notes.push('Line ' + r.n + ' skipped: already in DATA tab');
        return false;
      }
      return true;
    });
    if (!todo.length) { finish(); return { saved: 0, notes: notes, done: true }; }

    const left = [], right = [];
    todo.forEach((r, n) => {
      left.push([lastNo + 1 + n, stamp, date, shed, r.key]);
      right.push([r.machine, r.produced, r.defect, r.qty, '', '', '', '']);   // G:N, one defect per row
    });
    const start = lastRow + 1;
    const lastNeeded = start + todo.length - 1;
    if (lastNeeded > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), lastNeeded - sh.getMaxRows() + 200);
    sh.getRange(start, 1, todo.length, 5).setValues(left);          // A:E
    sh.getRange(start, 3, todo.length, 1).setNumberFormat('dd-MMM-yy');
    sh.getRange(start, 7, todo.length, 8).setValues(right);         // G:N
    SpreadsheetApp.flush();
    finish();
    return { saved: todo.length, notes: notes, done: true };
  } finally {
    lock.releaseLock();
  }
}

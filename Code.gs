/**
 * צל״ם פלוגה — שרת על Google Apps Script.
 * כל הנתונים נשמרים בגיליון "צל״ם פלוגה". צוות שמקורו "אתר הצוות" (סולומון)
 * נקרא ונכתב ישירות לגיליון של אתר הצוות, כך ששני האתרים תמיד מסונכרנים.
 * כל פעולה דורשת את קוד הסמ״פ.
 */
const ADMIN_CODE = 'CHANGE-ME';

const SHEET_ID = '1Y83QlqAHPMcWbNp7Qv1162cGIGeQKdP-ZBBplJl4Qhs';  // הגיליון "צל״ם פלוגה"
const TEAM_SHEET_ID = '17TuftZ3VdzZVhR4QuNDOTctFZqcOnSPz5gngAuJMxR4';  // אתר הצוות
const TEAM_TAB = 'צלם';

// חייב להתאים ל-index.html. התוויות זהות לכותרות בגיליון של אתר הצוות.
const ITEMS = [
  ['m5', 'M5'], ['mt', 'מטול'], ['shaa', 'שח״ע'], ['mik', 'מיקרון'], ['adi', 'עדי'],
  ['trij', 'טריג׳'], ['shm', 'שח״מ (4)'], ['amral', 'אמר״ל'], ['mag', 'מאג'], ['knsp', 'קנספ'],
  ['mtl', 'מטלון'], ['zv', 'זאבון'], ['r710', 'קשר 710'], ['olr', 'אולר'], ['mgb', 'מגבר'],
  ['bino', 'משקפת 10/50'], ['tzyn', 'ציין'], ['mtzp', 'מצפן'], ['ido', 'עידו'], ['mpr', 'מפרו']
];
const HAS = 'יש';
const SEP = ' | ';   // תא של פריט: "צ׳" או "יש", ואחרי " | " הערה

const S_TAB = 'חיילים', T_TAB = 'צוותים', N_TAB = 'הערות לשוניות';
const HEAD = ['מזהה', 'צוות', 'שם', 'מ.א', 'סוג נשק', 'צ׳ נשק']
  .concat(ITEMS.map(([, t]) => t), ['פריטים נוספים', 'הערות', 'סימון', 'עודכן']);
const C_ITEMS = 6, C_EXTRA = C_ITEMS + ITEMS.length, C_DATE = C_EXTRA + 3;
const T_HEAD = ['שם', 'צבע', 'מקור'];
const TEAM_SRC = 'אתר הצוות';
const TABLES = ['רחפנים', 'פערי נשקייה', 'פערי תחמושת', 'רכב', 'קשר'];
// עמודות בגיליון של אתר הצוות שאתר הצוות לא מכיר — נוספות בסוף השורה ולא נדרסות שם.
const TEAM_EXTRA = ['מ.א', 'עידו', 'מפרו', 'סימון'];

/* ---------- API ---------- */

const API_ = { load: load, saveSoldier: saveSoldier, deleteSoldier: deleteSoldier, saveTeam: saveTeam,
  tableSave: tableSave, tableDelete: tableDelete, tableNotes: tableNotes,
  gdudSave: gdudSave, gdudGet: gdudGet, gdudStatus: gdudStatus };

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = API_[req.fn];
    if (!fn) throw new Error('פעולה לא מוכרת.');
    const args = req.args || [];
    checkAdmin_(args[0]);
    out = { ok: true, data: fn.apply(null, args.slice(1)) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput('צל״ם פלוגה — שרת פעיל.');
}

function checkAdmin_(code) {
  if (ADMIN_CODE === 'CHANGE-ME') throw new Error('צריך לקבוע קוד סמ״פ בקובץ Code.gs לפני השימוש.');
  if (String(code || '') !== ADMIN_CODE) { Utilities.sleep(1500); throw new Error('קוד שגוי.'); }
}

/* ---------- עזר ---------- */

function ss_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }

function tab_(name, head) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.setRightToLeft(true);
    if (head) {
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}

function values_(sh, width) {
  const n = sh.getLastRow() - 1;
  const w = width || sh.getLastColumn();
  if (n < 1 || w < 1) return [];
  return sh.getRange(2, 1, n, w).getValues().map((v, i) => ({ row: i + 2, v: v }));
}

function clean_(v) {
  let s = String(v == null ? '' : v).trim().slice(0, 500);
  if (/^[=+\-@]/.test(s)) s = "'" + s;  // מונע הזרקת נוסחאות
  return s;
}

const norm_ = s => String(s || '').trim().replace(/\s+/g, ' ').replace(/['"״׳]/g, '');

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function parseCell_(v) {
  v = String(v == null ? '' : v).trim();
  if (!v) return null;
  const i = v.indexOf(SEP.trim());
  let val = i < 0 ? v : v.slice(0, i).trim();
  const note = i < 0 ? '' : v.slice(i + 1).trim();
  if (val === HAS || /^v$/i.test(val)) val = '';
  return { has: !!(val || i < 0 || v.slice(0, i).trim()), v: val, note: note };
}

function fmtCell_(it) {
  if (!it) return '';
  const v = clean_(it.v).replace(/\|/g, '/');
  const note = clean_(it.note).replace(/\|/g, '/');
  const base = it.has ? (v || HAS) : '';
  if (!base && !note) return '';
  return note ? (base + SEP + note).trim() : base;
}

function date_(u) { return u instanceof Date ? u.toISOString() : String(u || ''); }

/* ---------- צוותים ---------- */

function teams_() {
  return values_(tab_(T_TAB, T_HEAD), T_HEAD.length).filter(x => x.v[0])
    .map(x => ({ row: x.row, name: String(x.v[0]), color: String(x.v[1] || '#888888'), source: String(x.v[2] || '') }));
}

function isTeamSite_(team) {
  return teams_().some(t => t.name === team && t.source === TEAM_SRC);
}

function saveTeam(oldName, team) {
  const name = clean_(team && team.name);
  if (!name) throw new Error('חסר שם צוות.');
  const color = /^#[0-9a-f]{6}$/i.test(team.color) ? team.color : '#888888';
  return withLock_(() => {
    const sh = tab_(T_TAB, T_HEAD);
    const all = teams_();
    const t = oldName ? all.find(x => x.name === oldName) : null;
    if ((!t || name !== oldName) && all.some(x => x.name === name)) throw new Error('כבר יש צוות בשם הזה.');
    if (t) {
      sh.getRange(t.row, 1, 1, 2).setValues([[name, color]]);
      if (name !== oldName && t.source !== TEAM_SRC) {
        const s = tab_(S_TAB, HEAD);
        values_(s, 2).forEach(x => { if (String(x.v[1]) === oldName) s.getRange(x.row, 2).setValue(name); });
      }
    } else {
      sh.appendRow([name, color, '']);
    }
    return true;
  });
}

/* ---------- חיילים: גיליון הפלוגה ---------- */

function sheetRec_(r) {
  const rec = { id: String(r[0]), team: String(r[1]), name: String(r[2]), ma: String(r[3] || ''),
    wtype: String(r[4] || ''), wserial: String(r[5] || ''), items: {}, src: '' };
  ITEMS.forEach(([k], i) => { const it = parseCell_(r[C_ITEMS + i]); if (it) rec.items[k] = it; });
  rec.extras = String(r[C_EXTRA] || '');
  rec.notes = String(r[C_EXTRA + 1] || '');
  rec.mark = String(r[C_EXTRA + 2] || '');
  rec.updatedAt = date_(r[C_DATE]);
  return rec;
}

function sheetRow_(rec, id) {
  const r = [id, clean_(rec.team), clean_(rec.name), clean_(rec.ma), clean_(rec.wtype), clean_(rec.wserial)];
  ITEMS.forEach(([k]) => r.push(fmtCell_((rec.items || {})[k])));
  r.push(clean_(rec.extras), clean_(rec.notes), clean_(rec.mark), new Date());
  return r;
}

/* ---------- חיילים: גיליון אתר הצוות ---------- */

function teamSheet_() {
  const sh = SpreadsheetApp.openById(TEAM_SHEET_ID).getSheetByName(TEAM_TAB);
  if (!sh) throw new Error('לא נמצאה הלשונית של אתר הצוות.');
  let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const missing = TEAM_EXTRA.concat(ITEMS.map(([, t]) => t)).filter((h, i, a) => head.indexOf(h) < 0 && a.indexOf(h) === i);
  if (missing.length) {
    sh.getRange(1, head.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
    head = head.concat(missing);
  }
  const col = {};
  head.forEach((h, i) => { if (!(h in col)) col[h] = i; });
  return { sh: sh, head: head, col: col };
}

function teamRows_(t) {
  return values_(t.sh, t.head.length).filter(x => x.v[t.col['מזהה']]);
}

function teamRec_(t, r, team) {
  const c = t.col, g = h => (c[h] == null ? '' : String(r[c[h]] == null ? '' : r[c[h]]));
  const rec = { id: 'T:' + g('מזהה'), team: team, name: g('שם'), ma: g('מ.א'), wtype: g('סוג נשק'),
    wserial: g('צ׳ נשק'), items: {}, extras: g('שונות'), notes: g('הערות'), mark: g('סימון'),
    status: g('תקינות'), updatedAt: date_(r[c['עודכן']]), src: 'team' };
  ITEMS.forEach(([k, label]) => { const it = parseCell_(g(label)); if (it) rec.items[k] = it; });
  return rec;
}

/** כותב לשורה באתר הצוות רק את העמודות שהסמ״פ עורך. שאר העמודות (אפסנאות, תקינות) נשארות. */
function teamWrite_(t, row, rec, id) {
  const width = t.head.length;
  const cur = row ? t.sh.getRange(row, 1, 1, width).getValues()[0] : new Array(width).fill('');
  const set = (h, v) => { if (t.col[h] != null) cur[t.col[h]] = v; };
  set('מזהה', id); set('שם', clean_(rec.name)); set('מ.א', clean_(rec.ma));
  set('סוג נשק', clean_(rec.wtype)); set('צ׳ נשק', clean_(rec.wserial));
  ITEMS.forEach(([k, label]) => set(label, fmtCell_((rec.items || {})[k])));
  set('שונות', clean_(rec.extras)); set('הערות', clean_(rec.notes)); set('סימון', clean_(rec.mark));
  if (!row) set('תקינות', 'תקין');
  set('עודכן', new Date());
  const at = row || t.sh.getLastRow() + 1;
  const range = t.sh.getRange(at, 1, 1, width);
  range.setNumberFormat('@');
  range.setValues([cur]);
  if (t.col['עודכן'] != null) t.sh.getRange(at, t.col['עודכן'] + 1).setNumberFormat('dd/MM/yyyy HH:mm');
}

/* ---------- טבלאות כלליות ---------- */

function table_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh || sh.getLastColumn() < 2) return { head: [], rows: [] };
  const head = sh.getRange(1, 2, 1, sh.getLastColumn() - 1).getValues()[0].map(String);
  const rows = values_(sh).filter(x => x.v[0]).map(x => ({ id: String(x.v[0]), vals: x.v.slice(1).map(v => (v instanceof Date ? Utilities.formatDate(v, 'Asia/Jerusalem', 'dd/MM/yyyy') : String(v))) }));
  return { head: head, rows: rows };
}

function notes_() {
  const out = {};
  values_(tab_(N_TAB, ['לשונית', 'הערות']), 2).forEach(x => { if (x.v[0]) out[String(x.v[0])] = String(x.v[1] || ''); });
  return out;
}

/* ---------- פעולות ---------- */

function load() {
  const teams = teams_();
  const soldiers = values_(tab_(S_TAB, HEAD), HEAD.length).filter(x => x.v[0]).map(x => sheetRec_(x.v));
  const ts = teams.find(t => t.source === TEAM_SRC);
  let teamErr = '';
  if (ts) {
    try {
      const t = teamSheet_();
      teamRows_(t).forEach(x => soldiers.push(teamRec_(t, x.v, ts.name)));
    } catch (e) { teamErr = 'לא הצלחתי לקרוא את אתר הצוות: ' + e.message; }
  }
  const notes = notes_();
  const tables = {};
  TABLES.forEach(n => { tables[n] = table_(n); tables[n].notes = notes[n] || ''; });
  return { teams: teams.map(t => ({ name: t.name, color: t.color, source: t.source })),
    soldiers: soldiers, tables: tables, teamErr: teamErr, sheetUrl: ss_().getUrl() };
}

function saveSoldier(rec) {
  if (!rec || !String(rec.name || '').trim()) throw new Error('חסר שם.');
  if (!String(rec.team || '').trim()) throw new Error('חסר צוות.');
  return withLock_(() => {
    const toTeamSite = isTeamSite_(rec.team);
    const wasTeamSite = /^T:/.test(String(rec.id || ''));
    // החייל עבר בין צוות רגיל לצוות של אתר הצוות: מוחקים מהמקום הישן ויוצרים בחדש
    if (rec.id && toTeamSite !== wasTeamSite) { deleteSoldier_(rec.id); rec.id = ''; }
    if (toTeamSite) {
      const t = teamSheet_();
      const tid = String(rec.id || '').replace(/^T:/, '');
      const x = tid ? teamRows_(t).find(x => String(x.v[t.col['מזהה']]) === tid) : null;
      if (!x && teamRows_(t).some(x => norm_(x.v[t.col['שם']]) === norm_(rec.name))) throw new Error('כבר יש באתר הצוות חייל בשם הזה.');
      const id = x ? tid : Utilities.getUuid();
      teamWrite_(t, x ? x.row : null, rec, id);
      return { id: 'T:' + id };
    }
    const sh = tab_(S_TAB, HEAD);
    const x = rec.id ? values_(sh, 1).find(x => String(x.v[0]) === String(rec.id)) : null;
    const id = x ? String(rec.id) : Utilities.getUuid();
    const at = x ? x.row : sh.getLastRow() + 1;
    const range = sh.getRange(at, 1, 1, HEAD.length);
    range.setNumberFormat('@');
    range.setValues([sheetRow_(rec, id)]);
    sh.getRange(at, C_DATE + 1).setNumberFormat('dd/MM/yyyy HH:mm');
    return { id: id };
  });
}

function deleteSoldier_(id) {
  id = String(id || '');
  if (/^T:/.test(id)) {
    const t = teamSheet_();
    const x = teamRows_(t).find(x => String(x.v[t.col['מזהה']]) === id.slice(2));
    if (x) t.sh.deleteRow(x.row);
  } else {
    const sh = tab_(S_TAB, HEAD);
    const x = values_(sh, 1).find(x => String(x.v[0]) === id);
    if (x) sh.deleteRow(x.row);
  }
}

function deleteSoldier(id) { return withLock_(() => { deleteSoldier_(id); return true; }); }

function tableSave(name, id, vals) {
  if (TABLES.indexOf(name) < 0) throw new Error('לשונית לא מוכרת.');
  return withLock_(() => {
    const sh = ss_().getSheetByName(name);
    const w = sh.getLastColumn() - 1;
    const row = [id || Utilities.getUuid()].concat((vals || []).slice(0, w).map(clean_));
    while (row.length < w + 1) row.push('');
    const x = id ? values_(sh, 1).find(x => String(x.v[0]) === String(id)) : null;
    const at = x ? x.row : sh.getLastRow() + 1;
    sh.getRange(at, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    return { id: row[0] };
  });
}

function tableDelete(name, id) {
  if (TABLES.indexOf(name) < 0) throw new Error('לשונית לא מוכרת.');
  return withLock_(() => {
    const sh = ss_().getSheetByName(name);
    const x = values_(sh, 1).find(x => String(x.v[0]) === String(id));
    if (x) sh.deleteRow(x.row);
    return true;
  });
}

function tableNotes(name, text) {
  if (TABLES.indexOf(name) < 0) throw new Error('לשונית לא מוכרת.');
  return withLock_(() => {
    const sh = tab_(N_TAB, ['לשונית', 'הערות']);
    const x = values_(sh, 1).find(x => String(x.v[0]) === name);
    const at = x ? x.row : sh.getLastRow() + 1;
    sh.getRange(at, 1, 1, 2).setNumberFormat('@').setValues([[name, String(text || '').replace(/^[=+\-@]/, "'$&").slice(0, 5000)]]);
    return true;
  });
}

/* ---------- השוואה לגדוד ---------- */
// הסמ״פ לוחץ על הסימנייה באתר הגדוד; הדף שלנו מקבל את מה שהיה כתוב שם ושומר כאן.
const G_TAB = 'גדוד - קליטה', GS_TAB = 'פערי גדוד';
const G_HEAD = ['נקלט', 'כתובת', 'נתונים'];
const GS_HEAD = ['מפתח', 'פער', 'סטטוס', 'הערה', 'עודכן'];
const G_CHUNK = 45000, G_KEEP = 5;

function gdudSave(cap) {
  if (!cap || typeof cap !== 'object') throw new Error('אין נתונים.');
  const json = JSON.stringify({ url: String(cap.url || '').slice(0, 500), title: String(cap.title || '').slice(0, 300),
    tables: Array.isArray(cap.tables) ? cap.tables : [], text: String(cap.text || '').slice(0, 400000) });
  if (json.length > 1500000) throw new Error('הדף בגדוד גדול מדי.');
  const parts = [];
  for (let i = 0; i < json.length; i += G_CHUNK) parts.push("'" + json.slice(i, i + G_CHUNK));
  return withLock_(() => {
    const sh = tab_(G_TAB, G_HEAD);
    sh.insertRowAfter(1);
    sh.getRange(2, 1, 1, 2 + parts.length).setValues([[new Date(), clean_(cap.url)].concat(parts)]);
    const extra = sh.getLastRow() - 1 - G_KEEP;
    if (extra > 0) sh.deleteRows(2 + G_KEEP, extra);
    return gdudGet();
  });
}

function gdudGet() {
  const sh = ss_().getSheetByName(G_TAB);
  let cap = null;
  if (sh && sh.getLastRow() >= 2) {
    const v = sh.getRange(2, 1, 1, sh.getLastColumn()).getValues()[0];
    try { cap = JSON.parse(v.slice(2).map(String).join('')); cap.at = date_(v[0]); } catch (e) { cap = null; }
  }
  const st = {};
  values_(tab_(GS_TAB, GS_HEAD), GS_HEAD.length).forEach(x => {
    if (x.v[0]) st[String(x.v[0])] = { status: String(x.v[2] || ''), note: String(x.v[3] || '') };
  });
  return { cap: cap, status: st };
}

function gdudStatus(key, desc, status, note) {
  key = String(key || '').trim();
  if (!key) throw new Error('חסר מפתח.');
  return withLock_(() => {
    const sh = tab_(GS_TAB, GS_HEAD);
    const row = [clean_(key), clean_(desc), clean_(status), clean_(note), new Date()];
    const hit = values_(sh, 1).find(x => String(x.v[0]) === key);
    if (hit) sh.getRange(hit.row, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return true;
  });
}

/**
 * אינדקס (Google Sheet) + תיקיות Drive
 */

const IDX_COLS = [
  'מזהה הודעה', 'מזהה שרשור', 'התקבל', 'שולח', 'נושא', 'סטטוס',
  'פרויקט', 'driveId', 'תחום', 'ספק', 'מס׳ הצעה', 'תאריך הצעה',
  'סה"כ לפני מע"מ', 'סה"כ כולל מע"מ', 'קבצים', 'מזהי קבצים', 'ביטחון שיוך', 'סיכום', 'נתונים (JSON)',
];
const C = {}; IDX_COLS.forEach(function (n, i) { C[n] = i; });

const STATUS = {
  FILED: 'תויק',
  PENDING: 'ממתין לשיוך',
  NOT_QUOTE: 'לא הצעה',
  ERROR: 'שגיאה',
  REASSIGN: 'שייך מחדש',   // המשתמש כותב את זה אחרי שתיקן פרויקט/תחום ידנית
};

/* ------------------------------------------------------------------ */
/* Index sheet                                                        */
/* ------------------------------------------------------------------ */

function getIndexSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('INDEX_SHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id).getSheets()[0]; } catch (e) { /* נמחק — ניצור מחדש */ }
  }
  const ss = SpreadsheetApp.create(CONFIG.INDEX_SHEET_NAME);
  const sh = ss.getSheets()[0];
  sh.setName('אינדקס');
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 1, IDX_COLS.length).setValues([IDX_COLS])
    .setFontWeight('bold').setBackground('#1f4e3d').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.hideColumns(C['מזהה הודעה'] + 1, 2);
  sh.hideColumns(C['מזהי קבצים'] + 1);
  sh.hideColumns(C['נתונים (JSON)'] + 1);
  // רשימה נפתחת לסטטוס ולתחום — כדי שיהיה נוח לתקן ידנית
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([STATUS.FILED, STATUS.PENDING, STATUS.NOT_QUOTE, STATUS.ERROR, STATUS.REASSIGN], true).build();
  sh.getRange(2, C['סטטוס'] + 1, 2000, 1).setDataValidation(statusRule);
  const tradeRule = SpreadsheetApp.newDataValidation().requireValueInList(TRADES, true).build();
  sh.getRange(2, C['תחום'] + 1, 2000, 1).setDataValidation(tradeRule);
  const projRule = SpreadsheetApp.newDataValidation().requireValueInList(PROJECTS.map(function (p) { return p.name; }), true)
    .setAllowInvalid(true).build();
  sh.getRange(2, C['פרויקט'] + 1, 2000, 1).setDataValidation(projRule);
  props.setProperty('INDEX_SHEET_ID', ss.getId());
  return sh;
}

/** מחזיר את כל השורות כאובייקטים {row, values} */
function readIndex_() {
  const sh = getIndexSheet_();
  const last = sh.getLastRow();
  if (last < 2) return {sheet: sh, rows: []};
  const values = sh.getRange(2, 1, last - 1, IDX_COLS.length).getValues();
  return {
    sheet: sh,
    rows: values.map(function (v, i) { return {row: i + 2, v: v}; }),
  };
}

function rowToRecord_(r) {
  let data = null;
  try { data = JSON.parse(r.v[C['נתונים (JSON)']] || 'null'); } catch (e) { data = null; }
  return {
    row: r.row,
    messageId: String(r.v[C['מזהה הודעה']]),
    threadId: String(r.v[C['מזהה שרשור']]),
    status: String(r.v[C['סטטוס']]),
    projectName: String(r.v[C['פרויקט']]),
    driveId: String(r.v[C['driveId']]),
    trade: String(r.v[C['תחום']]),
    vendor: String(r.v[C['ספק']]),
    fileIds: String(r.v[C['מזהי קבצים']] || '').split(',').filter(String),
    data: data,
  };
}

function writeIndexRow_(sheet, rowNum, rec) {
  const v = new Array(IDX_COLS.length).fill('');
  Object.keys(rec).forEach(function (k) { if (k in C) v[C[k]] = rec[k]; });
  if (rowNum) sheet.getRange(rowNum, 1, 1, v.length).setValues([v]);
  else sheet.appendRow(v);
}

/** מעדכן רק עמודות מסוימות בשורה קיימת */
function patchIndexRow_(sheet, rowNum, patch) {
  Object.keys(patch).forEach(function (k) {
    sheet.getRange(rowNum, C[k] + 1).setValue(patch[k]);
  });
}

/* ------------------------------------------------------------------ */
/* Drive folders                                                      */
/* ------------------------------------------------------------------ */

function findChildFolder_(parent, names) {
  for (let i = 0; i < names.length; i++) {
    const it = parent.getFoldersByName(names[i]);
    if (it.hasNext()) return it.next();
  }
  return null;
}

function getOrCreateChild_(parent, name, created) {
  const f = findChildFolder_(parent, [name]);
  if (f) return f;
  if (created) created.push(name);
  return parent.createFolder(name);
}

/** פרויקט → "הצעות מחיר והשוואת הצעות" → תחום. יוצר מה שחסר. */
function getTradeFolder_(project, trade, created) {
  created = created || [];
  const projFolder = DriveApp.getFolderById(project.driveId);
  let quotes = findChildFolder_(projFolder, CONFIG.QUOTES_FOLDER_ALIASES);
  if (!quotes) {
    quotes = projFolder.createFolder(CONFIG.QUOTES_FOLDER_NAME);
    created.push(project.name + ' / ' + CONFIG.QUOTES_FOLDER_NAME);
  }
  let tradeFolder = findChildFolder_(quotes, [trade]);
  if (!tradeFolder) {
    tradeFolder = quotes.createFolder(trade);
    created.push(project.name + ' / ' + quotes.getName() + ' / ' + trade);
  }
  return tradeFolder;
}

/** "ממתינות לשיוך" → ניחוש שם פרויקט → תחום */
function getUnassignedFolder_(guess, trade) {
  const root = DriveApp.getRootFolder();
  const base = getOrCreateChild_(root, CONFIG.UNASSIGNED_FOLDER_NAME);
  const sub = getOrCreateChild_(base, safeName_(guess || 'לא ידוע', 60));
  return getOrCreateChild_(sub, trade || 'אחר');
}

function findProject_(driveIdOrName) {
  return PROJECTS.filter(function (p) { return p.driveId === driveIdOrName || p.name === driveIdOrName; })[0] || null;
}

/* ------------------------------------------------------------------ */
/* Utils                                                              */
/* ------------------------------------------------------------------ */

function safeName_(s, max) {
  s = String(s || '').replace(/[\\/:*?"<>|\n\r\t]+/g, ' ').replace(/\s+/g, ' ').trim();
  return s.slice(0, max || 80) || 'ללא שם';
}

function fmtDate_(d) {
  return Utilities.formatDate(d, 'Asia/Jerusalem', 'yyyy-MM-dd');
}

function hash_(s) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

/**
 * HR Resume Platform - Google Apps Script backend
 * Bind this script to your Google Sheet (Extensions > Apps Script).
 *
 *  - Saves the uploaded resume into a Drive folder  ("HR Resumes", auto-created)
 *  - Appends / updates candidate rows in the sheet  (SL NO is automatic)
 *  - Lets the Python app list & update rows (so sheet <-> dashboard stay in sync)
 */

const CONFIG = {
  TOKEN: 'hr-2026-xK9pQt',   // must match "apps_script_token" in config.json
  SHEET_NAME: 'Candidates',
  FOLDER_ID: '',                 // optional: paste an existing Drive folder ID, else "HR Resumes" is created
  // optional: paste each category's existing folder ID (the part of its URL after /folders/)
  CATEGORY_FOLDER_IDS: { 'BDM': '', 'Video Editor': '', 'Accountant': '', 'ASM': '', 'SE': '', 'Graphic Designer': '' }
};

const FIELDS = [
  ['sl', 'SL NO'], ['name', 'NAME'], ['contact', 'CONTACT NO'], ['apply_for', 'APPLY FOR'],
  ['resume', 'RESUME'], ['experience', 'Work Experience'], ['current_ctc', 'Current Salary (CTC)'],
  ['expected_ctc', 'Expected Salary (CTC)'], ['location', 'Applied Location'],
  ['sel_int', 'SELECTED FOR INTERVIEW'], ['int_date', 'INTERVIEW DATE'], ['int_time', 'INTERVIEW TIME'],
  ['attend', 'ATTEND INTERVIEW'], ['remark1', 'REMARK - 1'], ['sel_2nd', 'SELECTED FOR 2ND ROUND'],
  ['int_date2', 'INTERVIEW DATE (2ND)'], ['int_time2', 'INTERVIEW TIME (2ND)'],
  ['attend2', 'ATTEND INTERVIEW (2ND)'], ['final', 'SELECTED / REJECTED'], ['joining', 'JOINING DATE'], ['category', 'JOB CATEGORY']
];
const KEYS = FIELDS.map(f => f[0]);
const col_ = key => KEYS.indexOf(key) + 1;

/* ---------------- ONE-TIME SETUP: run this function once ---------------- */
function setup() {
  const sh = sheet_();
  const n = FIELDS.length;
  sh.getRange(1, 1, 1, n).setValues([FIELDS.map(f => f[1])])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground('#3f3d9e')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  // colour the groups
  sh.getRange(1, col_('sel_int'), 1, 5).setBackground('#0f7c8f');
  sh.getRange(1, col_('sel_2nd'), 1, 4).setBackground('#8a5a00');
  sh.getRange(1, col_('final'), 1, 2).setBackground('#14795a');
  sh.setRowHeight(1, 44);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
  sh.setColumnWidths(1, n, 130);
  sh.setColumnWidth(1, 60);
  sh.setColumnWidth(col_('resume'), 200);

  const rows = Math.max(sh.getMaxRows() - 1, 1);
  sh.getRange(2, col_('contact'), rows, 1).setNumberFormat('@');           // keep +91 / leading zeros
  [col_('int_date'), col_('int_date2'), col_('joining')].forEach(c =>
    sh.getRange(2, c, rows, 1).setNumberFormat('yyyy-mm-dd'));
  [col_('int_time'), col_('int_time2')].forEach(c =>
    sh.getRange(2, c, rows, 1).setNumberFormat('hh:mm'));

  // dropdowns
  const dd = (key, list) => sh.getRange(2, col_(key), rows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(true).build());
  dd('sel_int', ['Yes', 'No', 'Hold']);
  dd('sel_2nd', ['Yes', 'No', 'Hold']);
  dd('attend', ['Yes', 'No', 'Rescheduled']);
  dd('attend2', ['Yes', 'No', 'Rescheduled']);
  dd('final', ['Selected', 'Rejected', 'On Hold']);

  // colour the final column
  const fr = sh.getRange(2, col_('final'), rows, 1);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Selected').setBackground('#c9f2dc').setRanges([fr]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Rejected').setBackground('#ffd3d9').setRanges([fr]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('On Hold').setBackground('#fff0b8').setRanges([fr]).build()
  ]);
  folder_();   // create the Drive folder + ask for Drive permission now
  SpreadsheetApp.getActive().toast('Setup complete. Now deploy as Web app.');
}

/* ---------------- helpers ---------------- */
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
}

function folder_() {
  if (CONFIG.FOLDER_ID) return DriveApp.getFolderById(CONFIG.FOLDER_ID);
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('FOLDER_ID');
  if (saved) { try { return DriveApp.getFolderById(saved); } catch (e) {} }
  const it = DriveApp.getFoldersByName('HR Resumes');
  const f = it.hasNext() ? it.next() : DriveApp.createFolder('HR Resumes');
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function nextSl_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return 1;
  const vals = sh.getRange(2, 1, last - 1, 1).getValues();
  let max = 0;
  vals.forEach(r => { const n = Number(r[0]); if (!isNaN(n) && n > max) max = n; });
  return max + 1;
}

/* Folder for a category: configured ID, else a same-named folder inside "HR Resumes",
   else a same-named folder anywhere in Drive, else a new one inside "HR Resumes". */
function categoryFolder_(category) {
  if (!Object.prototype.hasOwnProperty.call(CONFIG.CATEGORY_FOLDER_IDS, category)) return folder_();
  const id = CONFIG.CATEGORY_FOLDER_IDS[category];
  if (id) return DriveApp.getFolderById(id);
  const root = folder_();
  const norm = s => String(s).toLowerCase().replace(/[^a-z]/g, '');
  const subs = root.getFolders();
  while (subs.hasNext()) { const f = subs.next(); if (norm(f.getName()) === norm(category)) return f; }
  const found = DriveApp.getFoldersByName(category);
  return found.hasNext() ? found.next() : root.createFolder(category);
}

/* adds the JOB CATEGORY column to sheets set up before it existed */
function ensureCategoryColumn_(sh) {
  const c = col_('category');
  if (sh.getMaxColumns() < c) sh.insertColumnsAfter(sh.getMaxColumns(), c - sh.getMaxColumns());
  if (sh.getRange(1, c).getValue() === '') sh.getRange(1, c).setValue('JOB CATEGORY').setFontWeight('bold');
}

/* ---------------- web-app endpoints ---------------- */
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.token !== CONFIG.TOKEN) throw new Error('Unauthorized (token mismatch)');
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      if (req.action === 'add') return json_(add_(req));
      if (req.action === 'update') return json_(update_(req));
      if (req.action === 'list') return json_(list_());
      throw new Error('Unknown action');
    } finally { lock.releaseLock(); }
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doGet(e) {
  if (!e.parameter || e.parameter.token !== CONFIG.TOKEN) return json_({ ok: false, error: 'Unauthorized' });
  return json_(list_());
}

function firstEmptyRow_(sh) {
  const last = Math.max(sh.getLastRow(), 2);
  const names = sh.getRange(2, col_('name'), last - 1, 1).getValues();
  for (let i = 0; i < names.length; i++) {
    if (String(names[i][0]).trim() === '') return i + 2;
  }
  return last + 1;
}

function add_(req) {
  const sh = sheet_();
  ensureCategoryColumn_(sh);
  const d = req.data || {};
  const r = firstEmptyRow_(sh);                       // first empty row (works with templates too)
  let sl = sh.getRange(r, 1).getValue();
  if (sl === '' || sl === null) sl = nextSl_(sh);

  let link = '';
  if (req.file_b64) {
    const ext = (req.file_name || '').split('.').pop();
    const clean = String(d.name || 'candidate').replace(/[^A-Za-z0-9 _-]/g, '').trim().replace(/\s+/g, '_');
    const blob = Utilities.newBlob(Utilities.base64Decode(req.file_b64),
      req.file_mime || 'application/octet-stream', sl + '_' + clean + '.' + ext);
    const file = categoryFolder_(d.category).createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (x) {}
    link = file.getUrl();
  }

  // write only NAME..APPLIED LOCATION; HR columns (interview etc.) stay untouched
  const vals = KEYS.slice(1, 9).map(k => k === 'resume' ? link : (d[k] || ''));
  sh.getRange(r, 2, 1, 8).setValues([vals]);
  sh.getRange(r, col_('category')).setValue(d.category || '');
  if (sh.getRange(r, 1).getValue() === '') sh.getRange(r, 1).setValue(sl);
  return { ok: true, sl: sl, resume: link };
}

function update_(req) {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) throw new Error('No rows');
  const sls = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
  const idx = sls.indexOf(String(req.sl));
  if (idx < 0) throw new Error('SL NO ' + req.sl + ' not found');
  const row = idx + 2;
  Object.keys(req.changes || {}).forEach(k => {
    if (k === 'sl' || k === 'resume' || KEYS.indexOf(k) < 0) return;
    sh.getRange(row, col_(k)).setValue(req.changes[k]);
  });
  return { ok: true };
}

function list_() {
  const sh = sheet_();
  ensureCategoryColumn_(sh);
  const last = sh.getLastRow();
  if (last < 2) return { ok: true, rows: [] };
  const range = sh.getRange(2, 1, last - 1, KEYS.length);
  const vals = range.getDisplayValues();
  const raw = range.getValues();
  const tz = sh.getParent().getSpreadsheetTimeZone();
  // send real dates as yyyy-MM-dd, whatever format the sheet displays them in
  ['int_date', 'int_date2', 'joining'].forEach(k => {
    const i = KEYS.indexOf(k);
    raw.forEach((r, n) => { if (r[i] instanceof Date) vals[n][i] = Utilities.formatDate(r[i], tz, 'yyyy-MM-dd'); });
  });
  const nameIdx = KEYS.indexOf('name');
  const rows = vals.filter(r => String(r[nameIdx]).trim() !== '').map(r => {
    const o = {}; KEYS.forEach((k, i) => o[k] = r[i]); return o;
  });
  return { ok: true, rows: rows };
}

/* If HR types a new row directly in the sheet, give it an SL NO automatically */
function onEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== CONFIG.SHEET_NAME || e.range.getRow() < 2) return;
    const r = e.range.getRow();
    if (sh.getRange(r, 1).getValue() === '' && sh.getRange(r, 2).getValue() !== '') {
      sh.getRange(r, 1).setValue(nextSl_(sh));
    }
  } catch (x) {}
}

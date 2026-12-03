// ======================================================
//  Clinics.gs
//  1) workbook_() that never fails with "Workbook not found" (cached per request)
//  2) the Clinics tab and the clinic list used by every page
//  3) alert_() so menu functions also work from the script editor
// ======================================================
const CLINIC_SHEET = 'Clinics';
const CLINIC_HEADERS = ['Clinic Name', 'Sub-city', 'Woreda', 'Owner / Contact', 'Phone', 'Status', 'Added On'];

let WB_ = null;
function workbook_() {
  if (WB_) return WB_;
  let ss = null;
  try { ss = SpreadsheetApp.getActive(); } catch (e) { ss = null; }          // script created inside the sheet
  if (!ss && LOG_SPREADSHEET_ID) ss = SpreadsheetApp.openById(LOG_SPREADSHEET_ID);
  if (!ss) {
    const props = PropertiesService.getScriptProperties();
    const id = props.getProperty('WORKBOOK_ID');
    if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
    if (!ss) {                                                                // last resort: create one, remember it
      ss = SpreadsheetApp.create('DUKA Activation Workbook');
      props.setProperty('WORKBOOK_ID', ss.getId());
    }
  }
  WB_ = ss;
  return ss;
}

function alert_(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

// Run this ONCE from the editor: creates every tab and prints the workbook link in the log
function setupEverything() {
  const r = setupSubCityTabs_();
  clinicsSheet_();
  arrangeSheets_();
  Logger.log('Workbook ready: ' + workbook_().getUrl() + '  (moved ' + r.moved + ' old rows)');
}

function clinicsSheet_() {
  const ss = workbook_();
  let sh = ss.getSheetByName(CLINIC_SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(CLINIC_SHEET);
  styleHeaderCell_(sh.getRange(1, 1, 1, CLINIC_HEADERS.length).setValues([CLINIC_HEADERS]).setFontSize(12).setWrap(true));
  sh.setRowHeight(1, 52);
  sh.setFrozenRows(1);
  [210, 150, 80, 210, 150, 100, 140].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange(2, 1, 500, 7).setFontFamily(FONT).setFontSize(12).setVerticalAlignment('middle');
  sh.getRange(2, 5, 500, 1).setNumberFormat('@');
  sh.getRange(2, 7, 500, 1).setNumberFormat('dd mmm yyyy');
  return sh;
}

// every clinic of the Clinics tab, with live numbers taken from the registers
function getClinics_() {
  const ss = workbook_(), tz = ss.getSpreadsheetTimeZone(), stats = {};
  getSubCities_().forEach(function (sub) {
    const sh = ss.getSheetByName(sub);
    if (!sh || sh.getLastRow() < 2) return;
    const h = headersOf_(sh), ci = h.indexOf('Clinic Name'), ti = h.indexOf('Total Reached'), di = h.indexOf('Date');
    sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues().forEach(function (r) {
      const n = String(r[ci] || '').trim();
      if (!n) return;
      const k = (sub + '|' + n).toLowerCase();
      const s = stats[k] = stats[k] || { count: 0, total: 0, last: 0 };
      s.count++; s.total += Number(r[ti]) || 0;
      if (r[di] instanceof Date) s.last = Math.max(s.last, r[di].getTime());
    });
  });
  const sh = clinicsSheet_(), out = [];
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().forEach(function (r) {
      const name = String(r[0] || '').trim();
      if (!name) return;
      const sub = String(r[1] || '').trim();
      const s = stats[(sub + '|' + name).toLowerCase()] || { count: 0, total: 0, last: 0 };
      out.push({ name: name, sub: sub, woreda: r[2] || '', owner: String(r[3] || ''), phone: String(r[4] || ''),
                 status: String(r[5] || 'Active'), count: s.count, total: s.total,
                 last: s.last ? Utilities.formatDate(new Date(s.last), tz, 'MMM d, yyyy') : '' });
    });
  }
  return out;
}

// used by the report form so new clinics added in the workbook show up without reloading
function getClinicsNow() { return getClinics_(); }

function findClinicRow_(sh, name, sub) {
  if (sh.getLastRow() < 2) return -1;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === name.toLowerCase() && String(rows[i][1]).trim().toLowerCase() === sub.toLowerCase()) return i + 2;
  }
  return -1;
}

// called after every report: a new clinic name is added to the list by itself
function ensureClinic_(sub, name, woreda) {
  const sh = clinicsSheet_();
  const row = findClinicRow_(sh, name, sub);
  if (row < 0) sh.appendRow([name, sub, woreda, '', '', 'Active', new Date()]);
  else if (!sh.getRange(row, 3).getValue()) sh.getRange(row, 3).setValue(woreda);
}

// add a clinic, or update it when the name and sub-city already exist
function saveClinic(c) {
  c = c || {};
  const name = String(c.name || '').replace(/\s+/g, ' ').trim().slice(0, 100);
  if (!name) throw new Error('Type the clinic name.');
  const sub = canonicalSub_(c.sub);
  if (!sub) throw new Error('Choose the sub-city.');
  const w = (c.woreda === '' || c.woreda == null) ? '' : Math.round(Number(c.woreda));
  if (w !== '' && !(w >= 1 && w <= 14)) throw new Error('Woreda must be a number from 1 to 14.');
  const owner = String(c.owner || '').trim().slice(0, 80), phone = String(c.phone || '').trim().slice(0, 30);
  const status = c.status === 'Inactive' ? 'Inactive' : 'Active';
  const sh = clinicsSheet_(), row = findClinicRow_(sh, name, sub);
  if (row < 0) sh.appendRow([name, sub, w, owner, phone, status, new Date()]);
  else sh.getRange(row, 3, 1, 4).setValues([[w, owner, phone, status]]);
  return getClinics_();
}

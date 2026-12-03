// ======================================================
//  ACTIVATION WORKBOOK  -  Workbook.gs  (full, all fixes applied)
//  Every sub-city has its OWN tabs:
//     <Sub-city>            the register of every activation
//     <Sub-city> Dashboard  live numbers and charts
//     <Sub-city> Monthly    the month-end executive summary rows
//  plus one shared tab, People (reporting personnel of each sub-city).
//
//  NOTE: workbook_() lives ONLY in Clinics.gs. Do not define it here.
// ======================================================
const LOG_HEADERS = [
  'Clinic Name', 'Sub-city', 'Woreda', 'Activity Type', 'Date', 'Reporting Personnel',
  'Mobilizers', 'Service Providers', 'New Girls', 'Revisit Girls', 'Total Reached',
  'Consent Forms Signed', 'Incentive Qty', 'Incentive Unit Cost', 'Incentive Amount',
  'Other Cost Description', 'Other Cost Amount', 'Total Expense',
  'Challenges (one per line)', 'Recommendations (one per line)', 'Report Link'
];
const EXTRA_HEADERS = ['Pictures', 'Tableau Screenshot', 'Drive Folder', 'Generated At'];
const ALL_HEADERS = LOG_HEADERS.concat(EXTRA_HEADERS);
const PEOPLE_NAME = 'People';
const MONTHLY_EMAIL = true;
const FIRST_SUB = 'Kolfe Keraniyo';      // this sub-city's tabs come first
const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const NAVY = '#010A86', ORANGE = '#F7800A', SOFT = '#ECEEFB', INK = '#14162B', MUTED = '#5F6478', LINE = '#DDE1F0';
const COL_WIDTH = {
  'Clinic Name': 170, 'Sub-city': 130, 'Woreda': 70, 'Activity Type': 160, 'Date': 110, 'Reporting Personnel': 180,
  'Other Cost Description': 150, 'Challenges (one per line)': 380, 'Recommendations (one per line)': 380,
  'Report Link': 220, 'Drive Folder': 220, 'Generated At': 150
};

// ======================================================
//  BASICS
// ======================================================
function colLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function dashName_(sub) { return sub + ' Dashboard'; }
function monthlyName_(sub) { return sub + ' Monthly'; }

function dataSheet_(sub) {
  const ss = workbook_();
  let sh = ss.getSheetByName(sub);
  if (sh) return sh;
  sh = ss.insertSheet(sub);
  const n = ALL_HEADERS.length;
  sh.getRange(1, 1, 1, n).setValues([ALL_HEADERS])
    .setFontWeight('bold').setFontColor('#FFFFFF').setBackground(NAVY).setFontFamily(FONT).setFontSize(12)
    .setWrap(true).setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(null, null, true, null, null, null, ORANGE, SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setRowHeight(1, 52);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  ALL_HEADERS.forEach(function (h, i) { sh.setColumnWidth(i + 1, COL_WIDTH[h] || 95); });
  return sh;
}

function headersOf_(sh) {
  return sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
}

// ======================================================
//  SHEET ORDER  (Sheet1 hidden, tabs in a fixed order)
// ======================================================
// Kolfe Dashboard, Kolfe Monthly, Akaki Dashboard, Akaki Monthly, Clinics, Kolfe, Akaki, People
function sheetOrder_() {
  const subs = getSubCities_().slice().sort(function (a, b) {
    if (a === FIRST_SUB) return -1;
    if (b === FIRST_SUB) return 1;
    return a.localeCompare(b);
  });
  const order = [];
  subs.forEach(function (s) { order.push(dashName_(s), monthlyName_(s)); });
  order.push(CLINIC_SHEET);
  subs.forEach(function (s) { order.push(s); });
  order.push(PEOPLE_NAME);
  return order;
}

function arrangeSheets_() {
  const ss = workbook_();
  clinicsSheet_(); peopleSheet_();
  const order = sheetOrder_();
  let pos = 1;
  order.forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (!sh) return;
    if (sh.isSheetHidden()) sh.showSheet();
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(pos++);
  });
  // hide the blank default first page (Sheet1) and any other empty tab that is not part of the workbook
  ss.getSheets().forEach(function (sh) {
    if (order.indexOf(sh.getName()) < 0 && !sh.isSheetHidden() && sh.getLastRow() === 0) {
      try { sh.hideSheet(); } catch (e) { /* the last visible tab cannot be hidden */ }
    }
  });
  const first = ss.getSheetByName(order[0]);
  if (first) ss.setActiveSheet(first);
}

// ======================================================
//  PEOPLE
// ======================================================
function styleHeaderCell_(rg) {
  rg.setFontWeight('bold').setFontColor('#FFFFFF').setBackground(NAVY).setFontFamily(FONT).setFontSize(14)
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(null, null, true, null, null, null, ORANGE, SpreadsheetApp.BorderStyle.SOLID_THICK);
}

function peopleSheet_() {
  const ss = workbook_();
  let sh = ss.getSheetByName(PEOPLE_NAME);
  if (sh) return sh;
  sh = ss.insertSheet(PEOPLE_NAME);
  const subs = getSubCities_();
  sh.getRange(1, 1, 1, subs.length).setValues([subs]);
  styleHeaderCell_(sh.getRange(1, 1, 1, subs.length));
  sh.setRowHeight(1, 52);
  sh.setFrozenRows(1);
  sh.setHiddenGridlines(true);
  sh.getRange(2, 1, 40, subs.length).setFontFamily(FONT).setFontSize(13).setBackground(SOFT).setVerticalAlignment('middle');
  sh.setRowHeights(2, 40, 36);
  for (let i = 1; i <= subs.length; i++) sh.setColumnWidth(i, 300);
  sh.getRange(1, 1).setNote('Type the people who write reports for this sub-city, one name under the other. They appear in the report form.');
  const k = subs.indexOf('Kolfe Keraniyo');
  if (k >= 0) sh.getRange(2, k + 1).setValue('Abel Tesfahun (Duka)');
  return sh;
}

function ensurePeopleColumn_(sub) {
  const sh = peopleSheet_();
  const heads = headersOf_(sh);
  if (heads.some(function (h) { return h.toLowerCase() === sub.toLowerCase(); })) return;
  const c = heads.filter(String).length + 1;
  sh.getRange(1, c).setValue(sub);
  styleHeaderCell_(sh.getRange(1, c));
  sh.getRange(2, c, 40, 1).setFontFamily(FONT).setFontSize(13).setBackground(SOFT).setVerticalAlignment('middle');
  sh.setColumnWidth(c, 300);
}

function getPeople_() {
  const sh = peopleSheet_();
  const out = {};
  getSubCities_().forEach(function (s) { out[s] = []; });
  const lastCol = sh.getLastColumn(), lastRow = sh.getLastRow();
  if (lastCol < 1) return out;
  const heads = headersOf_(sh);
  const body = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];
  heads.forEach(function (h, c) {
    const key = String(h).trim();
    if (!key) return;
    const match = Object.keys(out).filter(function (k) { return k.toLowerCase() === key.toLowerCase(); })[0] || key;
    const seen = {}, names = [];
    body.forEach(function (r) {
      const n = String(r[c] || '').replace(/\s+/g, ' ').trim();
      if (n && !seen[n.toLowerCase()]) { seen[n.toLowerCase()] = true; names.push(n); }
    });
    out[match] = names;
  });
  return out;
}

function getPeopleNow() { return getPeople_(); }

// ======================================================
//  REGISTER  -  one row per activation
// ======================================================
function logActivation_(sub, rec) {
  const sh = dataSheet_(sub);
  const tz = workbook_().getSpreadsheetTimeZone();
  const headers = headersOf_(sh);
  ALL_HEADERS.forEach(function (h) {
    if (headers.indexOf(h) < 0) {
      sh.getRange(1, headers.length + 1).setValue(h).setFontWeight('bold').setFontFamily(FONT);
      headers.push(h);
    }
  });
  const nameCol = headers.indexOf('Clinic Name');
  const dateCol = headers.indexOf('Date');
  const last = sh.getLastRow();
  const data = last > 1 ? sh.getRange(2, 1, last - 1, headers.length).getValues() : [];
  const dayKey = function (v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : ''; };
  let row = -1, firstBlank = -1;
  for (let i = 0; i < data.length; i++) {
    const nm = String(data[i][nameCol] || '').trim();
    if (!nm) { if (firstBlank < 0) firstBlank = i + 2; continue; }
    if (nm === rec['Clinic Name'] && dayKey(data[i][dateCol]) === dayKey(rec['Date'])) { row = i + 2; break; }
  }
  if (row < 0) row = firstBlank > 0 ? firstBlank : last + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), row - sh.getMaxRows());

  const range = sh.getRange(row, 1, 1, headers.length);
  const current = range.getValues()[0];
  const values = headers.map(function (h, i) {
    return Object.prototype.hasOwnProperty.call(rec, h) ? rec[h] : current[i];
  });
  range.setValues([values]);
  range.setFontFamily(FONT).setVerticalAlignment('top').setWrap(true);
  sh.getRange(row, dateCol + 1).setNumberFormat('dd mmm yyyy');
  const gi = headers.indexOf('Generated At');
  if (gi >= 0) sh.getRange(row, gi + 1).setNumberFormat('dd mmm yyyy hh:mm');
  try { sh.autoResizeRows(row, 1); if (sh.getRowHeight(row) < 44) sh.setRowHeight(row, 44); } catch (e) { /* cosmetic */ }
  return { row: row, url: workbook_().getUrl() + '#gid=' + sh.getSheetId() + '&range=A' + row };
}

// tells the form if this clinic and date already has a report (so people know it will be replaced)
function checkDuplicate(clinic, dateStr, sub) {
  try {
    const sh = workbook_().getSheetByName(sub);
    if (!sh || sh.getLastRow() < 2) return { exists: false };
    const tz = workbook_().getSpreadsheetTimeZone();
    const h = headersOf_(sh), ci = h.indexOf('Clinic Name'), di = h.indexOf('Date'), ti = h.indexOf('Total Reached');
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues();
    for (let i = 0; i < rows.length; i++) {
      const d = rows[i][di];
      if (String(rows[i][ci]).trim() === String(clinic).trim() && d instanceof Date && Utilities.formatDate(d, tz, 'yyyy-MM-dd') === dateStr) {
        return { exists: true, total: Number(rows[i][ti]) || 0 };
      }
    }
  } catch (e) { /* never blocks */ }
  return { exists: false };
}

function getRecent_() {
  const out = [];
  try {
    const ss = workbook_();
    const tz = ss.getSpreadsheetTimeZone();
    getSubCities_().forEach(function (sub) {
      const sh = ss.getSheetByName(sub);
      if (!sh || sh.getLastRow() < 2) return;
      const h = headersOf_(sh);
      const ci = h.indexOf('Clinic Name'), di = h.indexOf('Date'), ti = h.indexOf('Total Reached'),
            li = h.indexOf('Report Link'), gi = h.indexOf('Generated At');
      const from = Math.max(2, sh.getLastRow() - 11);   // only the last rows, so this stays fast
      const data = sh.getRange(from, 1, sh.getLastRow() - from + 1, h.length).getValues();
      data.filter(function (r) { return r[ci] && r[li]; }).slice(-6).forEach(function (r) {
        out.push({ clinic: r[ci], sub: sub, total: r[ti], url: r[li],
                   date: r[di] instanceof Date ? Utilities.formatDate(r[di], tz, 'MMM d') : '',
                   at: r[gi] instanceof Date ? r[gi].getTime() : 0 });
      });
    });
  } catch (e) { return []; }
  out.sort(function (a, b) { return b.at - a.at; });
  return out.slice(0, 6);
}

// ======================================================
//  DASHBOARD
// ======================================================
function dashboardUrl_(sub) {
  try {
    const ss = workbook_();
    const name = sub || getSubCities_()[0];
    const d = ss.getSheetByName(dashName_(name));
    return ss.getUrl() + (d ? '#gid=' + d.getSheetId() : '');
  } catch (e) { return ''; }
}

function refreshDashboard_(sub) {
  const ss = workbook_();
  const d = ss.getSheetByName(dashName_(sub));
  if (!d) buildDashboard_(ss, sub); else syncClinics_(ss, d, sub, false);
  return dashboardUrl_(sub);
}

function buildDashboardMenu() {
  const ss = workbook_();
  getSubCities_().forEach(function (s) { buildDashboard_(ss, s); });
  try { arrangeSheets_(); } catch (e) { Logger.log('arrange: ' + e); }
  alert_('The dashboards are ready, one for each sub-city. Look for the tabs that end with Dashboard.');
}

function refsOf_(sub) {
  const sh = dataSheet_(sub);
  const h = headersOf_(sh);
  const col = function (name) {
    const i = h.indexOf(name);
    if (i < 0) throw new Error('The tab "' + sub + '" is missing the column "' + name + '".');
    const L = colLetter_(i + 1);
    return "'" + sub + "'!$" + L + '$2:$' + L + '$5000';
  };
  return { date: col('Date'), tot: col('Total Reached'), nw: col('New Girls'), rv: col('Revisit Girls'),
           exp: col('Total Expense'), clinic: col('Clinic Name'), con: col('Consent Forms Signed') };
}

function buildDashboard_(ss, sub) {
  const R = refsOf_(sub);
  let d = ss.getSheetByName(dashName_(sub));
  if (d) {
    d.getCharts().forEach(function (ch) { d.removeChart(ch); });
    d.getImages().forEach(function (im) { im.remove(); });
    d.clear();
  } else {
    d = ss.insertSheet(dashName_(sub));
  }
  d.setHiddenGridlines(true);
  d.getRange(1, 1, d.getMaxRows(), d.getMaxColumns()).clearDataValidations();
  if (d.getMaxColumns() < 10) d.insertColumnsAfter(d.getMaxColumns(), 10 - d.getMaxColumns());
  if (d.getMaxRows() < 90) d.insertRowsAfter(d.getMaxRows(), 90 - d.getMaxRows());

  d.getRange(1, 1, 90, 10).setFontFamily(FONT).setFontColor(INK).setFontSize(12).setVerticalAlignment('middle');
  d.setColumnWidth(1, 28);
  d.setColumnWidths(2, 1, 190);
  d.setColumnWidths(3, 6, 128);
  d.setColumnWidth(9, 128);
  d.setColumnWidth(10, 28);

  const between = function (s, e) { return R.date + ',">="&' + s + ',' + R.date + ',"<"&' + e; };
  const sumf = function (col, s, e) { return 'SUMIFS(' + col + ',' + between(s, e) + ')'; };
  const cnt = function (s, e) { return 'COUNTIFS(' + R.clinic + ',"<>",' + between(s, e) + ')'; };
  const thisS = 'DATE(YEAR(TODAY()),MONTH(TODAY()),1)';
  const thisE = 'EDATE(' + thisS + ',1)';
  const lastS = 'EDATE(' + thisS + ',-1)';
  const yS = 'DATE($C$4,1,1)', yE = 'DATE($C$4+1,1,1)';

  d.setRowHeights(1, 1, 24);
  d.setRowHeights(2, 1, 62);
  d.getRange('C2:I2').merge().setValue(sub + ' Dashboard').setFontSize(28).setFontWeight('bold').setFontColor(NAVY).setHorizontalAlignment('left');
  d.setRowHeights(3, 1, 40);
  d.getRange('C3:I3').merge().setValue('Girls reached through family planning activations in ' + sub).setFontSize(14).setFontColor(MUTED).setHorizontalAlignment('left');
  placeLogo_(d);
  d.setRowHeights(4, 1, 44);
  d.getRange('B4').setValue('Choose the year').setFontWeight('bold').setFontSize(13);
  const years = []; const y0 = new Date().getFullYear();
  for (let y = 2025; y <= y0 + 5; y++) years.push(String(y));
  d.getRange('C4').setValue(y0).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(15).setBackground(SOFT)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(years, true).setAllowInvalid(false).build());
  d.getRange('D4:I4').merge().setValue('Everything below follows this year. Numbers update by themselves.').setFontColor(MUTED).setFontSize(12);
  d.setRowHeights(5, 1, 20);

  d.setRowHeights(6, 1, 34); d.setRowHeights(7, 1, 64); d.setRowHeights(8, 1, 34);
  const tiles = [
    { c1: 'B', c2: 'C', label: '="This month ("&TEXT(TODAY(),"mmmm")&")"', val: '=' + sumf(R.tot, thisS, thisE),
      sub: '="New "&' + sumf(R.nw, thisS, thisE) + '&", Revisit "&' + sumf(R.rv, thisS, thisE) },
    { c1: 'D', c2: 'E', label: '="Last month ("&TEXT(' + lastS + ',"mmmm")&")"', val: '=' + sumf(R.tot, lastS, thisS),
      sub: '="New "&' + sumf(R.nw, lastS, thisS) + '&", Revisit "&' + sumf(R.rv, lastS, thisS) },
    { c1: 'F', c2: 'G', label: '="Girls reached in "&$C$4', val: '=' + sumf(R.tot, yS, yE),
      sub: '="New "&' + sumf(R.nw, yS, yE) + '&", Revisit "&' + sumf(R.rv, yS, yE) },
    { c1: 'H', c2: 'I', label: '="Activations in "&$C$4', val: '=' + cnt(yS, yE),
      sub: '="About "&IF(' + cnt(yS, yE) + '=0,0,ROUND(' + sumf(R.tot, yS, yE) + '/' + cnt(yS, yE) + ',1))&" girls each"' }
  ];
  tiles.forEach(function (t) {
    d.getRange(t.c1 + '6:' + t.c2 + '6').merge().setFormula(t.label).setFontSize(13).setFontColor(MUTED).setHorizontalAlignment('center');
    d.getRange(t.c1 + '7:' + t.c2 + '7').merge().setFormula(t.val).setFontSize(34).setFontWeight('bold').setFontColor(NAVY)
      .setHorizontalAlignment('center').setNumberFormat('#,##0');
    d.getRange(t.c1 + '8:' + t.c2 + '8').merge().setFormula(t.sub).setFontSize(12).setFontColor(MUTED).setHorizontalAlignment('center');
    d.getRange(t.c1 + '6:' + t.c2 + '8').setBackground(SOFT)
      .setBorder(true, true, true, true, false, false, '#FFFFFF', SpreadsheetApp.BorderStyle.SOLID_THICK);
  });
  d.setRowHeights(9, 1, 26);

  d.setRowHeights(10, 1, 40);
  d.getRange('B10').setValue('Month by month').setFontSize(18).setFontWeight('bold').setFontColor(NAVY);
  const head = ['Month', 'Activations', 'Girls reached', 'New', 'Revisit', 'Total expense (ETB)', 'Average per activation', 'Status'];
  d.setRowHeights(11, 1, 48);
  d.getRange(11, 2, 1, 8).setValues([head]).setBackground(NAVY).setFontColor('#FFFFFF').setFontWeight('bold')
    .setHorizontalAlignment('center').setWrap(true);
  d.getRange('B11').setHorizontalAlignment('left');
  d.setRowHeights(12, 12, 38);
  for (let m = 1; m <= 12; m++) {
    const r = 11 + m;
    const s = 'DATE($C$4,' + m + ',1)', e = 'DATE($C$4,' + (m + 1) + ',1)';
    d.getRange(r, 2).setFormula('=TEXT(' + s + ',"mmmm")');
    d.getRange(r, 3).setFormula('=' + cnt(s, e));
    d.getRange(r, 4).setFormula('=' + sumf(R.tot, s, e));
    d.getRange(r, 5).setFormula('=' + sumf(R.nw, s, e));
    d.getRange(r, 6).setFormula('=' + sumf(R.rv, s, e));
    d.getRange(r, 7).setFormula('=' + sumf(R.exp, s, e));
    d.getRange(r, 8).setFormula('=IF(C' + r + '=0,0,ROUND(D' + r + '/C' + r + ',1))');
    d.getRange(r, 9).setFormula('=IF(' + s + '>TODAY(),"",IF(EOMONTH(' + s + ',0)<TODAY(),"Closed","In progress"))');
  }
  d.setRowHeights(24, 1, 44);
  d.getRange('B24').setValue('Total for the year').setFontWeight('bold');
  ['C', 'D', 'E', 'F', 'G'].forEach(function (L) { d.getRange(L + '24').setFormula('=SUM(' + L + '12:' + L + '23)').setFontWeight('bold'); });
  d.getRange('H24').setFormula('=IF(C24=0,0,ROUND(D24/C24,1))').setFontWeight('bold');
  d.getRange('B24:I24').setBackground(SOFT);
  d.getRange('C12:F24').setNumberFormat('#,##0').setHorizontalAlignment('center');
  d.getRange('G12:G24').setNumberFormat('#,##0.00').setHorizontalAlignment('center');
  d.getRange('H12:I24').setHorizontalAlignment('center');
  d.getRange('H12:H24').setNumberFormat('0.0');
  d.getRange('D12:D24').setFontWeight('bold').setFontColor(NAVY);
  d.getRange('B12:I24').setBorder(null, null, true, null, null, true, LINE, SpreadsheetApp.BorderStyle.SOLID);
  d.getRange('B12:B23').setHorizontalAlignment('left');

  // cost and quality line
  d.setRowHeights(25, 1, 36);
  d.getRange('B25').setValue('Cost for each girl reached (ETB)').setFontWeight('bold');
  d.getRange('D25').setFormula('=IF(D24=0,0,G24/D24)').setNumberFormat('#,##0.00').setFontWeight('bold').setFontColor(NAVY).setHorizontalAlignment('center');
  d.getRange('E25').setValue('Consent forms').setFontWeight('bold').setHorizontalAlignment('right');
  d.getRange('F25').setFormula('=SUMIFS(' + R.con + ',' + between(yS, yE) + ')').setNumberFormat('#,##0').setFontWeight('bold').setFontColor(NAVY).setHorizontalAlignment('center');

  d.setRowHeights(26, 1, 40);
  d.getRange('B26').setValue('By clinic').setFontSize(18).setFontWeight('bold').setFontColor(NAVY);
  d.setRowHeights(27, 1, 48);
  d.getRange(27, 2, 1, 5).setValues([['Clinic', 'Activations', 'Girls reached', 'New', 'Revisit']])
    .setBackground(NAVY).setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
  d.getRange('B27').setHorizontalAlignment('left');
  d.setRowHeights(28, 12, 38);
  for (let i = 0; i < 12; i++) {
    const r = 28 + i;
    const base = R.clinic + ',$B' + r + ',' + between(yS, yE);
    d.getRange(r, 3).setFormula('=IF($B' + r + '="","",COUNTIFS(' + base + '))');
    d.getRange(r, 4).setFormula('=IF($B' + r + '="","",SUMIFS(' + R.tot + ',' + base + '))');
    d.getRange(r, 5).setFormula('=IF($B' + r + '="","",SUMIFS(' + R.nw + ',' + base + '))');
    d.getRange(r, 6).setFormula('=IF($B' + r + '="","",SUMIFS(' + R.rv + ',' + base + '))');
  }
  d.getRange('C28:F39').setNumberFormat('#,##0').setHorizontalAlignment('center');
  d.getRange('D28:D39').setFontWeight('bold').setFontColor(NAVY);
  d.getRange('B28:F39').setBorder(null, null, true, null, null, true, LINE, SpreadsheetApp.BorderStyle.SOLID);

  d.setRowHeights(40, 4, 26);
  d.setFrozenRows(0);
  syncClinics_(ss, d, sub, true);
  return d;
}

function syncClinics_(ss, d, sub, force) {
  const sh = dataSheet_(sub);
  const h = headersOf_(sh);
  const ci = h.indexOf('Clinic Name'), ti = h.indexOf('Total Reached');
  const tot = {};
  if (sh.getLastRow() > 1 && ci >= 0) {
    sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues().forEach(function (r) {
      const n = String(r[ci] || '').trim();
      if (n) tot[n] = (tot[n] || 0) + (Number(r[ti]) || 0);
    });
  }
  const list = Object.keys(tot).sort(function (a, b) { return tot[b] - tot[a]; }).slice(0, 12);
  const current = d.getRange(28, 2, 12, 1).getValues().map(function (r) { return String(r[0] || ''); });
  const wanted = [];
  for (let i = 0; i < 12; i++) wanted.push(i < list.length ? list[i] : '');
  if (!force && current.join('|') === wanted.join('|')) return;
  d.getRange(28, 2, 12, 1).setValues(wanted.map(function (n) { return [n]; })).setFontWeight('bold').setHorizontalAlignment('left');
  drawCharts_(d, list.length, sub);
}

function drawCharts_(d, nClinics, sub) {
  d.getCharts().forEach(function (ch) { d.removeChart(ch); });
  const txt = { fontName: FONT, fontSize: 13, color: INK };
  const common = function (b, title, w, h) {
    return b.setOption('title', title).setOption('width', w).setOption('height', h)
      .setOption('fontName', FONT)
      .setOption('titleTextStyle', { fontName: FONT, fontSize: 18, bold: true, color: NAVY })
      .setOption('legend', { position: 'bottom', textStyle: txt })
      .setOption('hAxis', { textStyle: txt, titleTextStyle: txt })
      .setOption('vAxis', { textStyle: txt, titleTextStyle: txt, gridlines: { color: '#E6E9F6' } })
      .setOption('chartArea', { left: 70, top: 70, width: '80%', height: '60%' });
  };
  const a = common(d.newChart().setChartType(Charts.ChartType.COLUMN)
    .addRange(d.getRange('B11:B23')).addRange(d.getRange('E11:F23')).setNumHeaders(1)
    .setPosition(43, 2, 0, 0), sub + ': girls reached each month, new and revisit', 900, 380)
    .setOption('isStacked', true).setOption('colors', [NAVY, ORANGE]);
  d.insertChart(a.build());
  if (nClinics > 0) {
    const n = Math.max(1, nClinics);
    const b = common(d.newChart().setChartType(Charts.ChartType.BAR)
      .addRange(d.getRange(27, 2, n + 1, 1)).addRange(d.getRange(27, 4, n + 1, 1)).setNumHeaders(1)
      .setPosition(63, 2, 0, 0), sub + ': girls reached by clinic', 900, 120 + n * 70)
      .setOption('legend', { position: 'none' }).setOption('colors', [NAVY]);
    d.insertChart(b.build());
  }
}

// ======================================================
//  MONTH-END EXECUTIVE SUMMARY
// ======================================================
function monthlySheet_(sub) {
  const ss = workbook_();
  let sh = ss.getSheetByName(monthlyName_(sub));
  if (sh) return sh;
  const headers = ['Month', 'Activations', 'Girls reached', 'New', 'Revisit', 'Total expense (ETB)', 'Top clinics', 'Reporting personnel', 'Recorded on'];
  sh = ss.insertSheet(monthlyName_(sub));
  styleHeaderCell_(sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontSize(12).setWrap(true));
  sh.setRowHeight(1, 52);
  sh.setColumnWidths(1, 1, 170); sh.setColumnWidths(2, 5, 120); sh.setColumnWidth(7, 380); sh.setColumnWidth(8, 260); sh.setColumnWidth(9, 170);
  sh.setFrozenRows(1);
  sh.setHiddenGridlines(true);
  return sh;
}

function monthSummary_(sub, year, month0) {
  const out = { count: 0, total: 0, nw: 0, rv: 0, exp: 0, byClinic: {}, people: {} };
  const sh = workbook_().getSheetByName(sub);
  if (!sh || sh.getLastRow() < 2) return out;
  const h = headersOf_(sh);
  const ix = function (n) { return h.indexOf(n); };
  sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues().forEach(function (r) {
    const dt = r[ix('Date')];
    if (!r[ix('Clinic Name')] || !(dt instanceof Date)) return;
    if (dt.getFullYear() !== year || dt.getMonth() !== month0) return;
    const nw = Number(r[ix('New Girls')]) || 0, rv = Number(r[ix('Revisit Girls')]) || 0;
    const t = Number(r[ix('Total Reached')]) || (nw + rv);
    out.count++; out.total += t; out.nw += nw; out.rv += rv; out.exp += Number(r[ix('Total Expense')]) || 0;
    const c = String(r[ix('Clinic Name')]).trim();
    out.byClinic[c] = (out.byClinic[c] || 0) + t;
    const p = String(r[ix('Reporting Personnel')] || '').trim();
    if (p) out.people[p] = true;
  });
  return out;
}

function topClinicsText_(byClinic, n) {
  const names = Object.keys(byClinic).sort(function (a, b) { return byClinic[b] - byClinic[a]; }).slice(0, n || 5);
  return names.length ? names.map(function (k) { return k + ' ' + byClinic[k]; }).join(', ') : 'No activations';
}

function monthEndSnapshot() {
  const now = new Date();
  const first = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const result = {};
  getSubCities_().forEach(function (sub) {
    try { result[sub] = saveMonthSummary_(sub, first.getFullYear(), first.getMonth(), false); }
    catch (e) { result[sub] = { error: String(e && e.message ? e.message : e) }; }
  });
  return result;
}

function saveMonthSummary_(sub, year, month0, skipEmail) {
  const ss = workbook_();
  const s = monthSummary_(sub, year, month0);
  const pm = month0 === 0 ? { y: year - 1, m: 11 } : { y: year, m: month0 - 1 };
  const prev = monthSummary_(sub, pm.y, pm.m);
  const label = MONTH_NAMES[month0] + ' ' + year;
  const prevLabel = MONTH_NAMES[pm.m] + ' ' + pm.y;
  const sh = monthlySheet_(sub);
  const people = Object.keys(s.people).join(', ');
  const top = topClinicsText_(s.byClinic, 5);
  const row = [label, s.count, s.total, s.nw, s.rv, s.exp, top, people, new Date()];

  let target = -1;
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r, i) { if (String(r[0]) === label) target = i + 2; });
  }
  if (target < 0) target = sh.getLastRow() + 1;
  const rg = sh.getRange(target, 1, 1, row.length);
  rg.setValues([row]).setFontFamily(FONT).setFontSize(12).setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(target, 48);
  sh.getRange(target, 2, 1, 5).setHorizontalAlignment('center').setNumberFormat('#,##0');
  sh.getRange(target, 6).setNumberFormat('#,##0.00');
  sh.getRange(target, 3).setFontWeight('bold').setFontColor(NAVY);
  sh.getRange(target, 9).setNumberFormat('dd mmm yyyy hh:mm').setHorizontalAlignment('center');
  rg.setBorder(null, null, true, null, null, null, LINE, SpreadsheetApp.BorderStyle.SOLID);

  if (MONTHLY_EMAIL && !skipEmail) {
    try {
      const mm = year + '-' + ('0' + (month0 + 1)).slice(-2);
      const link = appUrl_() ? appUrl_() + '?page=workbook&sub=' + encodeURIComponent(sub) + '&month=' + mm + '&tab=summary' : '';
      let change = 'There is no earlier month to compare with.';
      if (prev.total > 0) {
        const diff = s.total - prev.total, pct = Math.round(Math.abs(diff) / prev.total * 100);
        change = diff === 0 ? 'This is the same as ' + prevLabel + '.'
          : 'This is ' + pct + ' percent ' + (diff > 0 ? 'more' : 'less') + ' than ' + prevLabel + ' (' + prev.total + ' girls).';
      }
      MailApp.sendEmail({
        to: Session.getEffectiveUser().getEmail(),
        subject: sub + ': executive summary for ' + label + ', ' + s.total + ' girls reached',
        body: 'Executive summary for ' + sub + ', ' + label + '\n\n' +
          'Girls reached: ' + s.total + '\n' + change + '\n' +
          'Activations: ' + s.count + '\n' +
          'New girls: ' + s.nw + '\n' +
          'Revisit girls: ' + s.rv + '\n' +
          'Total expense: ' + s.exp.toFixed(2) + ' ETB\n' +
          'Cost for each girl: ' + (s.total ? (s.exp / s.total).toFixed(2) : '0.00') + ' ETB\n' +
          'Best clinics: ' + top + '\n' +
          'Reported by: ' + (people || 'not recorded') + '\n\n' +
          (link ? 'Open the full visual summary: ' + link + '\n\n' : '') +
          'The row is saved in the tab ' + monthlyName_(sub) + ' of your workbook.'
      });
    } catch (e) { /* email is optional */ }
  }
  return s;
}

function installMonthlyTriggerMenu() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'monthEndSnapshot') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('monthEndSnapshot').timeBased().onMonthDay(1).atHour(6).create();
  alert_('Month-end summary is on. On the 1st of every month at about 6 AM, each sub-city gets its own executive summary row for the month that just ended' +
    (MONTHLY_EMAIL ? ', and its own email.' : '.'));
}

function monthEndSnapshotNow() {
  const res = monthEndSnapshot();
  const lines = Object.keys(res).map(function (k) {
    return res[k].error ? k + ': could not be saved (' + res[k].error + ')' : k + ': ' + res[k].total + ' girls in ' + res[k].count + ' activation(s)';
  });
  alert_('Saved last month, one summary for each sub-city.\n\n' + lines.join('\n'));
}

// finds rows with likely mistakes so you can fix them in the register
function checkDataMenu() {
  const ss = workbook_(), issues = [];
  getSubCities_().forEach(function (sub) {
    const sh = ss.getSheetByName(sub);
    if (!sh || sh.getLastRow() < 2) return;
    const h = headersOf_(sh), ix = function (n) { return h.indexOf(n); };
    sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues().forEach(function (r, i) {
      if (!String(r[ix('Clinic Name')] || '').trim()) return;
      const row = i + 2, tag = sub + ' row ' + row + ' (' + r[ix('Clinic Name')] + ')';
      const t = Number(r[ix('Total Reached')]) || 0, c = Number(r[ix('Consent Forms Signed')]) || 0, d = r[ix('Date')];
      if (!(d instanceof Date)) issues.push(tag + ': the date is missing or not a real date');
      else if (d.getTime() > Date.now() + 86400000) issues.push(tag + ': the date is in the future');
      if (t <= 0) issues.push(tag + ': no girls reached');
      if (c > t) issues.push(tag + ': more consent forms (' + c + ') than girls reached (' + t + ')');
      if (!String(r[ix('Reporting Personnel')] || '').trim()) issues.push(tag + ': no reporting personnel');
      if (!String(r[ix('Report Link')] || '').trim()) issues.push(tag + ': no report link');
    });
  });
  alert_(issues.length ? issues.length + ' thing(s) to check:\n\n' + issues.slice(0, 25).join('\n') + (issues.length > 25 ? '\n...and more' : '') : 'All rows look good.');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Activation Reports')
    .addItem('Set up sub-city tabs (do this once)', 'setupSubCityTabsMenu')
    .addItem('Build or refresh dashboards', 'buildDashboardMenu')
    .addItem('Check data for mistakes', 'checkDataMenu')
    .addSeparator()
    .addItem('Turn on month-end summary', 'installMonthlyTriggerMenu')
    .addItem('Save last month summaries now', 'monthEndSnapshotNow')
    .addToUi();
}

// ======================================================
//  DATA FOR THE WORKBOOK WEB PAGE
// ======================================================
function getWorkbookData(sub) {
  const ss = workbook_();
  const tz = ss.getSpreadsheetTimeZone();
  const subs = getSubCities_();
  const want = String(sub || '').toLowerCase();
  const name = subs.filter(function (s) { return s.toLowerCase() === want; })[0] || subs[0];
  const sh = dataSheet_(name);
  const now = new Date();

  const heads = headersOf_(sh);
  const ix = function (n) { return heads.indexOf(n); };
  const data = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, heads.length).getValues() : [];
  const val = function (r, n) { const i = ix(n); return i < 0 ? '' : r[i]; };
  const numv = function (r, n) { return Number(val(r, n)) || 0; };

  const rows = [];
  const years = {}; years[now.getFullYear()] = true;
  data.forEach(function (r) {
    const dt = val(r, 'Date');
    if (!val(r, 'Clinic Name') || !(dt instanceof Date)) return;
    years[dt.getFullYear()] = true;
    const nw = numv(r, 'New Girls'), rv = numv(r, 'Revisit Girls');
    rows.push({
      ts: dt.getTime(), date: Utilities.formatDate(dt, tz, 'yyyy-MM-dd'), dateText: Utilities.formatDate(dt, tz, 'MMM d'),
      clinic: String(val(r, 'Clinic Name')), woreda: val(r, 'Woreda'),
      type: String(val(r, 'Activity Type')).replace('Activation (', '').replace(')', ''),
      mobilizers: numv(r, 'Mobilizers'), providers: numv(r, 'Service Providers'),
      total: numv(r, 'Total Reached') || (nw + rv), nw: nw, rv: rv, exp: numv(r, 'Total Expense'),
      consent: numv(r, 'Consent Forms Signed'),
      who: String(val(r, 'Reporting Personnel') || ''),
      ch: String(val(r, 'Challenges (one per line)') || ''), rc: String(val(r, 'Recommendations (one per line)') || ''),
      link: String(val(r, 'Report Link') || ''), folder: String(val(r, 'Drive Folder') || '')
    });
  });
  rows.sort(function (a, b) { return b.ts - a.ts; });

  const summaries = [];
  const ms = ss.getSheetByName(monthlyName_(name));
  if (ms && ms.getLastRow() > 1) {
    ms.getRange(2, 1, ms.getLastRow() - 1, 8).getValues().forEach(function (r) {
      if (r[0]) summaries.push({ month: String(r[0]), count: Number(r[1]) || 0, total: Number(r[2]) || 0, nw: Number(r[3]) || 0,
        rv: Number(r[4]) || 0, exp: Number(r[5]) || 0, top: String(r[6] || ''), who: String(r[7] || '') });
    });
  }
  summaries.reverse();

  return {
    sub: name, subCities: subs,
    clinics: getClinics_(),
    years: Object.keys(years).map(Number).sort(function (a, b) { return b - a; }),
    rows: rows.slice(0, 3000), summaries: summaries.slice(0, 24),
    sheetUrl: ss.getUrl() + '#gid=' + sh.getSheetId(), dashboardUrl: dashboardUrl_(name), appUrl: appUrl_(),
    today: Utilities.formatDate(now, tz, 'MMMM d, yyyy'), todayIso: Utilities.formatDate(now, tz, 'yyyy-MM-dd')
  };
}

// ======================================================
//  SUB-CITY TABS
// ======================================================
function ensureSubCityTabs_(sub) {
  const ss = workbook_();
  dataSheet_(sub);
  ensurePeopleColumn_(sub);
  monthlySheet_(sub);
  if (!ss.getSheetByName(dashName_(sub))) buildDashboard_(ss, sub);
}

function canonicalSub_(name) {
  const n = String(name || '').replace(/\s+/g, ' ').trim();
  if (!n) return '';
  const hit = getSubCities_().filter(function (s) { return s.toLowerCase() === n.toLowerCase(); })[0];
  if (hit) return hit;
  try { return addSubCity(n).name; } catch (e) { return ''; }
}

function retireTab_(ss, oldName, newName) {
  const sh = ss.getSheetByName(oldName);
  if (!sh) return false;
  let nn = newName;
  if (ss.getSheetByName(nn)) nn = newName + ' ' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HHmm');
  sh.setName(nn);
  sh.hideSheet();
  return true;
}

function setupSubCityTabs_() {
  const ss = workbook_();
  let moved = 0, skipped = 0;
  const legacy = ss.getSheetByName(LOG_SHEET_NAME);
  if (legacy && legacy.getLastRow() > 1) {
    const h = headersOf_(legacy);
    legacy.getRange(2, 1, legacy.getLastRow() - 1, h.length).getValues().forEach(function (r) {
      const rec = {};
      h.forEach(function (hh, i) { if (ALL_HEADERS.indexOf(hh) >= 0) rec[hh] = r[i]; });
      if (!rec['Clinic Name'] || !(rec['Date'] instanceof Date)) return;
      const sub = canonicalSub_(rec['Sub-city']);
      if (!sub) { skipped++; return; }
      rec['Sub-city'] = sub;
      const nw = Number(rec['New Girls']) || 0, rv = Number(rec['Revisit Girls']) || 0;
      if (rec['Total Reached'] === '' || rec['Total Reached'] === undefined) rec['Total Reached'] = nw + rv;
      if (rec['Total Expense'] === '' || rec['Total Expense'] === undefined) {
        rec['Total Expense'] = (Number(rec['Incentive Qty']) || 0) * (Number(rec['Incentive Unit Cost']) || 0) + (Number(rec['Other Cost Amount']) || 0);
      }
      logActivation_(sub, rec);
      moved++;
    });
  }
  getSubCities_().forEach(function (s) { ensureSubCityTabs_(s); });
  if (legacy) retireTab_(ss, LOG_SHEET_NAME, 'Old Activations (all sub-cities)');
  retireTab_(ss, 'Dashboard', 'Old Dashboard');
  retireTab_(ss, 'Monthly Reports', 'Old Monthly Reports');
  try { clinicsSheet_(); arrangeSheets_(); } catch (e) { Logger.log('arrange: ' + e); }
  return { moved: moved, skipped: skipped, hadLegacy: !!legacy };
}

function setupSubCityTabsMenu() {
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) { ui = null; }   // no menu UI when run from the editor
  const ss = workbook_();
  const subs = getSubCities_();
  const legacy = ss.getSheetByName(LOG_SHEET_NAME);
  if (ui) {
    const ok = ui.alert('Set up separate tabs for each sub-city',
      'This creates a separate set of tabs for each sub-city (' + subs.join(', ') + '): the register, the dashboard and the monthly summary. ' +
      'It also creates the People tab, where you type the reporting personnel of each sub-city, and the Clinics tab.' +
      (legacy ? '\n\nYour existing activations are moved into the tab of their own sub-city. The old combined tabs are kept, hidden, as a backup.' : '') +
      '\n\nContinue?', ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) return;
  }
  const r = setupSubCityTabs_();
  clinicsSheet_();
  alert_('Done. Each sub-city now has its own tabs.' +
    (r.hadLegacy ? '\n\nActivations moved: ' + r.moved + (r.skipped ? '\nSkipped because the sub-city was empty: ' + r.skipped : '') +
      '\nThe old tabs are hidden. Use View, then Hidden sheets, to see them.' : '') +
    '\n\nNext, open the People tab and type the reporting personnel under each sub-city.');
}

// ======================================================
//  BRAND LOGO on each dashboard (the image is stored in Logo.gs)
// ======================================================
function placeLogo_(d) {
  try {
    if (LOGO_B64.indexOf('PASTE_') === 0) return;
    const blob = Utilities.newBlob(Utilities.base64Decode(LOGO_B64), 'image/png', 'duka-logo.png');
    const img = d.insertImage(blob, 2, 2, 6, 6);
    img.setWidth(172).setHeight(Math.round(172 * 116 / 320));
  } catch (e) { /* decoration only */ }
}

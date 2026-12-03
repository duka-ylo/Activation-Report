// ======================================================
//  DUKA Activation Report web app  -  Code.gs  (full, all fixes applied)
//  Deploy: Deploy > New deployment > Web app
//          Execute as: Me   |   Who has access: Only myself
// ======================================================
// The Tiko report template is built in (file TikoTemplate.gs). The script creates it in your Drive by itself
// the first time, with the Tiko logo in the header. Leave this empty.
// Only if you ever want to use your own Google Doc or Word file instead, paste its ID here.
const TEMPLATE_DOC_ID = '';
const ROOT_FOLDER_NAME = 'Activation Reports';
const LOG_SHEET_NAME = 'Activations';
const LOG_SPREADSHEET_ID = '';           // paste the workbook ID here if the script is NOT created from inside the workbook
const FONT = 'Times New Roman';
const SAVE_PDF_COPY = true;              // also keep a PDF of every report in the same Drive folder
const NOTIFY_EMAIL = '';                 // type an email to receive each finished report as a PDF (leave empty for none)

// ---- AI writing helper ----
// Add ONE of these keys in Project Settings > Script properties:
//   GEMINI_API_KEY     (free, from aistudio.google.com)
//   ANTHROPIC_API_KEY  (paid, from console.anthropic.com)
// If both are saved, the Anthropic key is used first.
const AI_MODELS = ['claude-sonnet-5-5', 'claude-haiku-5-5'];   // tried in order, the next one is used if the first fails
const AI_KEY_PROP = 'ANTHROPIC_API_KEY';
const GEMINI_KEY_PROP = 'GEMINI_API_KEY';
const GEMINI_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.8-flash'];   // check the current names in Google AI Studio
const DEFAULT_SUB_CITIES = ['Akaki Kality', 'Kolfe Keraniyo'];
const SUBCITY_PROP = 'SUB_CITIES_EXTRA';

// ======================================================
//  WORDING BANKS (ROTATED SO REPORTS DO NOT READ THE SAME)
// ======================================================
const SUMMARY_VARIANTS = [
  function (d) { return 'An activation was held at ' + d.clinic + ' with ' + d.mobTxt + ' and ' + d.spTxt + '. A total of ' + d.total + ' girls were reached and validated for family planning and consultation services. Of these, ' + d.revisit + ' were revisit clients and ' + d.newGirls + ' were new.'; },
  function (d) { return 'The ' + d.typeWord + ' activation at ' + d.clinic + ' was supported by ' + d.mobTxt + ' and ' + d.spTxt + '. It reached ' + d.total + ' girls who were validated for family planning and consultation service uptake, made up of ' + d.newGirls + ' new girls and ' + d.revisit + ' revisit clients.'; },
  function (d) { return d.clinic + ' hosted an activation with ' + d.mobTxt + ' and ' + d.spTxt + '. In total, ' + d.total + ' girls were reached and validated for family planning and consultation services, including ' + d.newGirls + ' new girls and ' + d.revisit + ' who had visited before.'; },
  function (d) { return 'With ' + d.mobTxt + ' and ' + d.spTxt + ', the team carried out an activation at ' + d.clinic + '. A total of ' + d.total + ' girls were reached and validated for family planning and consultation service uptake. ' + d.newGirls + ' of them were new and ' + d.revisit + ' were revisit clients.'; },
  function (d) { return 'This report covers the activation held at ' + d.clinic + '. ' + cap_(d.mobTxt) + ' and ' + d.spTxt + ' took part, and ' + d.total + ' girls were reached and validated for family planning and consultation services. The group had ' + d.newGirls + ' new girls and ' + d.revisit + ' revisit clients.'; },
  function (d) { return 'At ' + d.clinic + ', ' + d.mobTxt + ' and ' + d.spTxt + ' took part in the activation. They reached ' + d.total + ' girls and validated all of them for family planning and consultation services, ' + d.newGirls + ' new and ' + d.revisit + ' revisit.'; }
];

const NO_CHALLENGE = [
  'No challenges were faced during this activation.',
  'The team did not face any challenges during this activation.',
  'No challenge was reported for this activation.'
];
const NO_REC = [
  'No recommendations were made for this activation.',
  'There are no recommendations for this activation.',
  'No recommendation was raised for this activation.'
];

const STOCK = {
  revisit: {
    label: 'Mostly revisit girls',
    challenge: [
      'The mobilizers said that most girls in this area have already used the service before, so finding new girls was hard.',
      'Mobilizers noticed that many of the girls they met had visited the clinic before, and new girls were difficult to find.',
      'It was hard to reach new girls because most girls in the area are already clinic users, according to the mobilizers.',
      'The mobilizers reported that revisit users make up most of the girls around this clinic, and only a few new girls could be found.'
    ],
    rec: []
  },
  receipt: {
    label: 'Receipt problem',
    challenge: [
      'The clinic owner{also} raised a problem with receipts. Tiko finance asks for a receipt before payment. But businesses with yearly revenue below 2 million birr are not required by the government to issue receipts, so the clinic cannot easily provide one. The clinic owner asked for further discussion with Tiko finance on this.',
      'On payment, the clinic owner explained that Tiko finance needs a receipt, while the government does not require receipts from businesses earning below 2 million birr a year. This makes it hard for the clinic to provide one, and the owner asked for more discussion with Tiko finance.',
      'A receipt issue was raised by the clinic owner. Tiko finance wants a receipt before it pays, but a business with yearly revenue under 2 million birr does not have to issue receipts, so the clinic finds it difficult. The owner asked to talk further with Tiko finance.'
    ],
    rec: [
      'More discussion is needed with the clinic owners and with Tiko finance on the receipt issue, so the clinic can be paid without a problem.',
      'Tiko finance and the clinic owners should sit together on the receipt issue and agree on a way the clinic can be paid without delay.',
      'The receipt requirement should be discussed further with the clinic owners and Tiko finance, so that payment to the clinic is not held up.'
    ]
  },
  gps: {
    label: 'GPS location problem',
    challenge: [
      'The clinic owner{also} raised a location problem. The GPS shows the activation in a different location, and they are worried that their money might be deducted because of this.',
      'Another concern from the clinic owner was the GPS. It places the activation at a different location, and the owner fears a deduction from the payment because of it.',
      'The clinic owner pointed out that the GPS recorded the activation somewhere else, and worried that this could lead to a deduction from the clinic payment.'
    ],
    rec: [
      'The GPS location issue should be checked and fixed with Tiko, so the activation is recorded at the correct location and the clinic does not lose any payment because of it.',
      'Tiko should review the GPS record for this activation and correct the location, so the clinic is not penalized for something it did not cause.',
      'The wrong GPS location needs to be raised with Tiko and corrected, so that no deduction is made from the clinic payment.'
    ]
  }
};

function cap_(s) { return s.charAt(0).toUpperCase() + s.slice(1); }
function plural_(n, w) { return n + ' ' + w + (n === 1 ? '' : 's'); }
function errText_(e) { return String(e && e.message ? e.message : e); }

// pick a variant index that differs from the one used last time for this key
function pickVariant_(key, count) {
  const props = PropertiesService.getScriptProperties();
  const last = Number(props.getProperty('v_' + key));
  let idx = Math.floor(Math.random() * count);
  if (count > 1 && idx === last) idx = (idx + 1) % count;
  props.setProperty('v_' + key, String(idx));
  return idx;
}

// ======================================================
//  WEB APP ENTRY
// ======================================================
function doGet(e) {
  const params = (e && e.parameter) || {};
  const isWorkbook = params.page === 'workbook';
  let out;
  if (isWorkbook) {
    try {
      const t = HtmlService.createTemplateFromFile('Workbook');   // the HTML file must be named Workbook
      t.params = JSON.stringify(params).replace(/</g, '\\u003c');
      out = t.evaluate();
    } catch (err) {
      out = HtmlService.createHtmlOutputFromFile('Index');
    }
  } else {
    out = HtmlService.createHtmlOutputFromFile('Index');
  }
  return out
    .setTitle(isWorkbook ? 'Activation Workbook' : 'Activation Report')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function appUrl_() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

function getInit() {
  const stock = Object.keys(STOCK).map(function (k) { return { key: k, label: STOCK[k].label }; });
  const safe = function (fn, fallback) { try { return fn(); } catch (e) { return fallback; } };   // one broken part never blocks the form
  return {
    stock: stock,
    subCities: getSubCities_(),
    people: safe(getPeople_, {}),
    clinics: safe(getClinics_, []),
    recent: safe(getRecent_, []),
    dashboardUrl: safe(dashboardUrl_, ''),
    appUrl: appUrl_(),
    aiReady: !!(PropertiesService.getScriptProperties().getProperty(AI_KEY_PROP) || PropertiesService.getScriptProperties().getProperty(GEMINI_KEY_PROP))
  };
}

// ======================================================
//  SUB-CITIES
// ======================================================
function getSubCities_() {
  let extra = [];
  try { extra = JSON.parse(PropertiesService.getScriptProperties().getProperty(SUBCITY_PROP) || '[]'); } catch (e) { extra = []; }
  const seen = {}, out = [];
  DEFAULT_SUB_CITIES.concat(extra).forEach(function (n) {
    const k = String(n).toLowerCase();
    if (n && !seen[k]) { seen[k] = true; out.push(n); }
  });
  return out;
}

function addSubCity(name) {
  let n = String(name || '').replace(/\s+/g, ' ').trim();
  if (n.length < 2 || n.length > 40) throw new Error('Type the sub-city name, between 2 and 40 letters.');
  if (!/^[A-Za-z\u1200-\u137F][A-Za-z\u1200-\u137F \-]*$/.test(n)) throw new Error('Use letters only for the sub-city name.');
  n = n.replace(/\b([a-z])/g, function (m) { return m.toUpperCase(); });
  const list = getSubCities_();
  const found = list.filter(function (x) { return x.toLowerCase() === n.toLowerCase(); })[0];
  if (found) return { list: list, name: found };
  const props = PropertiesService.getScriptProperties();
  let extra = [];
  try { extra = JSON.parse(props.getProperty(SUBCITY_PROP) || '[]'); } catch (e) { extra = []; }
  extra.push(n);
  props.setProperty(SUBCITY_PROP, JSON.stringify(extra));
  try { ensureSubCityTabs_(n); arrangeSheets_(); } catch (e) { /* created again on the first report */ }
  return { list: getSubCities_(), name: n };
}

// ======================================================
//  FOLDERS
// ======================================================
function safeName_(s) { return String(s).replace(/[\\\/:*?"<>|]+/g, '-').replace(/\s+/g, ' ').trim().slice(0, 80) || 'Unnamed'; }

function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function activationFolder_(subCity, clinic, tag) {
  const it = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  const root = it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_FOLDER_NAME);
  return getOrCreateFolder_(getOrCreateFolder_(getOrCreateFolder_(root, safeName_(subCity)), safeName_(clinic)), tag);
}

// ======================================================
//  REPORT TEMPLATE  (the Tiko template, with the Tiko logo in its header)
// ======================================================
function templateId_() {
  const props = PropertiesService.getScriptProperties();
  // optional: a template of your own
  if (TEMPLATE_DOC_ID && String(TEMPLATE_DOC_ID).indexOf('PASTE_') !== 0) return asGoogleDoc_(TEMPLATE_DOC_ID, props);
  // the built-in Tiko template, created once and remembered
  const saved = props.getProperty('TIKO_TEMPLATE_ID');
  if (saved) {
    try { if (!DriveApp.getFileById(saved).isTrashed()) return saved; } catch (e) { /* missing, create again */ }
  }
  if (typeof TIKO_TEMPLATE_B64 === 'undefined' || !TIKO_TEMPLATE_B64) {
    throw new Error('The file TikoTemplate.gs is missing. Add it to the Apps Script project, then try again.');
  }
  const blob = Utilities.newBlob(Utilities.base64Decode(TIKO_TEMPLATE_B64),
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'Tiko Activation Report Template.docx');
  const file = DriveApp.createFile(blob);
  const id = asGoogleDoc_(file.getId(), props);
  props.setProperty('TIKO_TEMPLATE_ID', id);
  return id;
}

// Optional: run once from the editor to create the template now and print its link in the log.
function createTikoTemplate() {
  const id = templateId_();
  Logger.log('Tiko template ready: ' + DriveApp.getFileById(id).getUrl());
  return id;
}

// Optional: run this if you ever want the template rebuilt from scratch (for example after you edited it by mistake).
function resetTikoTemplate() {
  PropertiesService.getScriptProperties().deleteProperty('TIKO_TEMPLATE_ID');
  Logger.log('Done. A fresh Tiko template is created with the next report.');
}

// A template uploaded as a Word file (.docx) cannot be edited by DocumentApp.
// This converts it once to a Google Doc and remembers the new ID.
function asGoogleDoc_(id, props) {
  let file;
  try { file = DriveApp.getFileById(id); }
  catch (e) { throw new Error('The template file was not found in Google Drive. Run resetTikoTemplate in the editor and try again.'); }
  if (file.getMimeType() === MimeType.GOOGLE_DOCS) return id;
  const key = 'TEMPLATE_CONVERTED_' + id;
  const saved = props.getProperty(key);
  if (saved) { try { if (!DriveApp.getFileById(saved).isTrashed()) return saved; } catch (e) { /* convert again */ } }
  const res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/copy?supportsAllDrives=true', {
    method: 'post', contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    payload: JSON.stringify({ name: 'Tiko Activation Report Template (Google Doc)', mimeType: 'application/vnd.google-apps.document' }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) {
    throw new Error('The template is a Word file and could not be converted automatically. In Google Drive open it, choose File, Save as Google Docs, and put the ID of the new Google Doc in TEMPLATE_DOC_ID. (' + res.getContentText().slice(0, 160) + ')');
  }
  const newId = JSON.parse(res.getContentText()).id;
  props.setProperty(key, newId);
  return newId;
}

// ======================================================
//  DOCUMENT HELPERS
// ======================================================
function money_(n) { return Number(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

// replaceText treats $ and \ in the new text as special, so a clinic name with them broke the report
function setText_(body, key, value) {
  const safe = String(value).replace(/\\/g, '\\\\').replace(/\$/g, '\\$');
  body.replaceText('\\{\\{' + key + '\\}\\}', safe);
}

// works even when the placeholder sits inside a list item or a table cell
function fillList_(body, key, items) {
  const found = body.findText('\\{\\{' + key + '\\}\\}');
  if (!found) return;
  let el = found.getElement();
  while (el && el.getType() !== DocumentApp.ElementType.PARAGRAPH && el.getType() !== DocumentApp.ElementType.LIST_ITEM) el = el.getParent();
  if (!el) return;
  const isItem = el.getType() === DocumentApp.ElementType.LIST_ITEM;
  const par = isItem ? el.asListItem() : el.asParagraph();
  const parent = par.getParent();
  const idx = parent.getChildIndex(par);
  const attrs = par.getAttributes();
  par.setText(items[0]);
  for (let i = 1; i < items.length; i++) {
    const np = isItem ? parent.insertListItem(idx + i, items[i]) : parent.insertParagraph(idx + i, items[i]);
    np.setAttributes(attrs);
  }
}

function fitSize_(img, maxW, maxH) {
  const w = img.getWidth(), h = img.getHeight();
  const k = Math.min(maxW / w, maxH / h);
  img.setWidth(Math.round(w * k));
  img.setHeight(Math.round(h * k));
}

function targetParagraph_(body, key, headingText) {
  const found = body.findText('\\{\\{' + key + '\\}\\}');
  if (found) return found.getElement().getParent().asParagraph();
  if (!headingText) return null;
  const h = body.findText(headingText);
  if (!h) return null;
  const hp = h.getElement().getParent();
  return body.insertParagraph(body.getChildIndex(hp) + 1, '');
}

function placeSingle_(body, key, blob, emptyText) {
  const par = targetParagraph_(body, key, null);
  if (!par) return;
  par.clear();
  if (!blob) { par.appendText(emptyText); return; }
  par.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  fitSize_(par.appendInlineImage(blob), 450, 420);
}

function placePhotos_(body, blobs) {
  const par = targetParagraph_(body, 'PHOTOS', 'Visual Documentation');
  if (!par) return;
  if (!blobs.length) { par.clear(); par.appendText('N/A').setBold(true); return; }
  if (blobs.length === 1) {
    par.clear();
    par.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    fitSize_(par.appendInlineImage(blobs[0]), 440, 380);
    return;
  }
  const idx = body.getChildIndex(par);
  const rows = [];
  for (let i = 0; i < blobs.length; i += 2) rows.push(['', '']);
  const table = body.insertTable(idx, rows);
  table.setBorderWidth(0);
  blobs.forEach(function (b, i) {
    const cell = table.getCell(Math.floor(i / 2), i % 2);
    const p = cell.getChild(0).asParagraph();
    p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    fitSize_(p.appendInlineImage(b), 215, 290);
  });
  par.clear();
}

function toBlob_(f, fallbackName) {
  return Utilities.newBlob(Utilities.base64Decode(f.data), f.mime || 'image/jpeg', f.name || fallbackName);
}

function logoBlob_() {
  if (typeof LOGO_B64 === 'undefined' || String(LOGO_B64).indexOf('PASTE_') === 0) return null;
  return Utilities.newBlob(Utilities.base64Decode(LOGO_B64), 'image/png', 'duka-logo.png');
}

// The Tiko logo lives in the template header. No other logo is added to reports.
function placeReportLogo_(doc, body) {
  const found = body.findText('\\{\\{LOGO\\}\\}');
  if (found) found.getElement().getParent().asParagraph().clear();
}

// ======================================================
//  MAIN: CALLED FROM THE WEB PAGE
// ======================================================
function generateReport(d) {
  // one report at a time, so two people pressing Generate together cannot overwrite each other or the workbook row
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) throw new Error('Another report is being created right now. Wait a few seconds and press Generate again.');
  try { return generateReport_(d); } finally { lock.releaseLock(); }
}

function generateReport_(d) {
  const num = function (v) { return Math.max(0, Number(v) || 0); };
  const clinic = String(d.clinic || '').replace(/\s+/g, ' ').trim().slice(0, 100);
  if (!clinic) throw new Error('Clinic name is required.');
  if (!d.date) throw new Error('Date is required.');
  const woreda = Math.round(Number(d.woreda));
  if (!(woreda >= 1 && woreda <= 14)) throw new Error('Woreda must be a number from 1 to 14.');

  const parts = String(d.date).split('-');
  const date = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0);
  if (isNaN(date.getTime())) throw new Error('The date is not valid.');
  const tz = Session.getScriptTimeZone();
  const tag = Utilities.formatDate(date, tz, 'MMM_dd');
  const longDate = Utilities.formatDate(date, tz, 'MMMM d, yyyy');

  const nw = num(d.newGirls), rv = num(d.revisit), total = nw + rv;
  if (total <= 0) throw new Error('Add new or revisit girls first.');
  const mob = num(d.mobilizers), sp = num(d.providers);
  const inc = num(d.incQty) * num(d.incUnit);

  // refreshment is for the mobilizers: either one total, or an amount for each mobilizer
  const otherEach = d.otherMode === 'each';
  const other = otherEach ? num(d.otherAmt) * mob : num(d.otherAmt);
  const otherBase = String(d.otherDesc || '').replace(/\s+/g, ' ').trim().slice(0, 60) || 'Refreshment';
  const otherDesc = /mobilizer/i.test(otherBase) ? otherBase
    : otherBase + ' for ' + plural_(mob, 'mobilizer') + (otherEach ? ' (' + money_(num(d.otherAmt)) + ' ETB each)' : '');

  const personnel = String(d.personnel || '').replace(/\s+/g, ' ').trim().slice(0, 60);
  if (!personnel) throw new Error('Choose who is reporting. Add the names in the People tab of the workbook.');
  const subCity = String(d.subCity || '').replace(/\s+/g, ' ').trim().slice(0, 40) || DEFAULT_SUB_CITIES[0];
  const typeWord = /out/i.test(d.type) ? 'outreach' : 'in-reach';
  const typeLabel = /out/i.test(d.type) ? 'Activation (Outreach)' : 'Activation (In-reach)';

  const sd = { clinic: clinic, total: total, newGirls: nw, revisit: rv, typeWord: typeWord,
               mobTxt: plural_(mob, 'mobilizer'), spTxt: plural_(sp, 'service provider') };
  const summary = SUMMARY_VARIANTS[pickVariant_('summary', SUMMARY_VARIANTS.length)](sd);

  const challenges = [], recs = [];
  (d.stockKeys || []).forEach(function (k) {
    const s = STOCK[k];
    if (!s) return;
    const text = s.challenge[pickVariant_('c_' + k, s.challenge.length)]
      .replace('{also}', challenges.length ? ' also' : '');
    challenges.push(text);
    if (s.rec.length) recs.push(s.rec[pickVariant_('r_' + k, s.rec.length)]);
  });

  // the words typed by the coordinator are rewritten here on the server, so this step can never be skipped by the page
  const aiNotes = [];
  let customC = (d.customChallenges || []).map(function (t) { return String(t).trim(); }).filter(String);
  let customR = (d.customRecs || []).map(function (t) { return String(t).trim(); }).filter(String);
  if (d.polish !== false) {
    const p = polishCustom_(customC, customR, clinic + ', ' + typeWord + ' activation.', aiNotes);
    customC = p.c; customR = p.r;
  }
  customC.forEach(function (t) { challenges.push(t); });
  customR.forEach(function (t) { recs.push(t); });

  const folder = activationFolder_(subCity, clinic, tag);
  const name = 'Activation Report - ' + safeName_(clinic) + ' - ' + tag;
  [name, name + '.pdf'].forEach(function (n) {
    const old = folder.getFilesByName(n);
    while (old.hasNext()) old.next().setTrashed(true);
  });

  const copy = DriveApp.getFileById(templateId_()).makeCopy(name, folder);
  const doc = DocumentApp.openById(copy.getId());
  const body = doc.getBody();

  setText_(body, 'ACTIVITY_TYPE', typeLabel);
  setText_(body, 'LOCATION', subCity + ' Woreda ' + woreda + ', ' + clinic);
  setText_(body, 'DATE', longDate);
  setText_(body, 'PERSONNEL', personnel);
  setText_(body, 'SUMMARY', summary);
  setText_(body, 'TOTAL_EXPENSE', money_(inc + other));
  setText_(body, 'TOTAL', total);
  setText_(body, 'MOBILIZERS', mob);
  setText_(body, 'PROVIDERS', sp);
  setText_(body, 'CONSENT', num(d.consent));
  setText_(body, 'INC_QTY', num(d.incQty));
  setText_(body, 'INC_UNIT', num(d.incUnit));
  setText_(body, 'INC_AMOUNT', money_(inc));
  setText_(body, 'OTHER_DESC', otherDesc);
  setText_(body, 'OTHER_AMOUNT', money_(other));
  const chOut = challenges.length ? challenges : [NO_CHALLENGE[pickVariant_('c_none', NO_CHALLENGE.length)]];
  const rcOut = recs.length ? recs : [NO_REC[pickVariant_('r_none', NO_REC.length)]];
  fillList_(body, 'CHALLENGES', chOut);
  fillList_(body, 'RECOMMENDATIONS', rcOut);

  const tableauBlob = d.tableau ? toBlob_(d.tableau, 'tableau.jpg') : null;
  const photoBlobs = (d.photos || []).slice(0, 5).map(function (p, i) { return toBlob_(p, 'photo' + (i + 1) + '.jpg'); });
  placeSingle_(body, 'TABLEAU', tableauBlob, 'Add the Tableau screenshot here.');
  placePhotos_(body, photoBlobs);

  body.editAsText().setFontFamily(FONT);
  try { placeReportLogo_(doc, body); } catch (e) { /* only removes an empty placeholder */ }
  [doc.getHeader(), doc.getFooter()].forEach(function (s) { if (s) s.editAsText().setFontFamily(FONT); });
  const leftover = [];
  let lf = body.findText('\\{\\{[A-Z_]+\\}\\}');
  while (lf && leftover.length < 10) {
    leftover.push(lf.getElement().asText().getText().substring(lf.getStartOffset(), lf.getEndOffsetInclusive() + 1));
    lf = body.findText('\\{\\{[A-Z_]+\\}\\}', lf);
  }
  doc.saveAndClose();

  const notes = aiNotes.slice();
  if (leftover.length) notes.push('These template fields were not filled: ' + leftover.join(', ') + '. Check that the names in the template are spelled exactly like this, in capital letters.');
  try {
    if (tableauBlob) folder.createFile(tableauBlob.setName('tableau_' + tableauBlob.getName()));
    photoBlobs.forEach(function (b, i) { folder.createFile(b.setName('photo' + (i + 1) + '_' + b.getName())); });
  } catch (e) { notes.push('The original pictures were not copied to the Drive folder: ' + errText_(e)); }

  let pdfBlob = null;
  try {
    pdfBlob = copy.getAs('application/pdf').setName(name + '.pdf');
    if (SAVE_PDF_COPY) folder.createFile(pdfBlob);
  } catch (e) { notes.push('The PDF copy was not saved: ' + errText_(e)); }
  if (NOTIFY_EMAIL && pdfBlob) {
    try {
      MailApp.sendEmail({ to: NOTIFY_EMAIL, subject: name, body: subCity + ', ' + clinic + ', ' + longDate + '. ' + total + ' girls reached.\n\n' + copy.getUrl(), attachments: [pdfBlob] });
    } catch (e) { notes.push('The email was not sent: ' + errText_(e)); }
  }

  const id = copy.getId();
  const url = copy.getUrl();
  const out = {
    name: name, url: url, folderUrl: folder.getUrl(),
    pdfUrl: 'https://docs.google.com/document/d/' + id + '/export?format=pdf',
    docxUrl: 'https://docs.google.com/document/d/' + id + '/export?format=docx',
    logged: false, logRow: 0, logError: '', workbookUrl: '', notes: notes
  };
  try {
    const rec = {
      'Clinic Name': clinic, 'Sub-city': subCity, 'Woreda': woreda, 'Activity Type': typeLabel,
      'Date': date, 'Reporting Personnel': personnel, 'Mobilizers': mob, 'Service Providers': sp,
      'New Girls': nw, 'Revisit Girls': rv, 'Total Reached': total, 'Consent Forms Signed': num(d.consent),
      'Incentive Qty': num(d.incQty), 'Incentive Unit Cost': num(d.incUnit), 'Incentive Amount': inc,
      'Other Cost Description': otherDesc, 'Other Cost Amount': other, 'Total Expense': inc + other,
      'Challenges (one per line)': chOut.join('\n'), 'Recommendations (one per line)': rcOut.join('\n'),
      'Report Link': url, 'Pictures': photoBlobs.length, 'Tableau Screenshot': tableauBlob ? 'Yes' : 'No',
      'Drive Folder': folder.getUrl(), 'Generated At': new Date()
    };
    const r = logActivation_(subCity, rec);
    out.logged = true; out.logRow = r.row; out.workbookUrl = r.url;
  } catch (e) { out.logError = errText_(e); }
  // a new clinic name joins the Clinics tab by itself
  try { ensureClinic_(subCity, clinic, woreda); } catch (e) { notes.push('The clinic was not added to the Clinics tab: ' + errText_(e)); }
  if (out.logged) {
    try { out.workbookUrl = refreshDashboard_(subCity); } catch (e) { notes.push('The dashboard was not refreshed: ' + errText_(e)); }
  }
  return out;
}

// ======================================================
//  AI WRITING HELPER
// ======================================================
const AI_SYSTEM =
  'You are an expert report editor for a youth-led organization in Addis Ababa that writes activation reports for a family planning program run with Tiko. ' +
  'The text goes straight into an official report read by program partners and funders. ' +
  'Rewrite each item so it is clear, correct and professional. Fix every spelling, grammar, punctuation, capitalization and tense mistake, and rebuild broken sentences completely. ' +
  'Write in third person, past tense for what happened, in short direct sentences. Be exact and plain, never exaggerate. ' +
  'Keep every fact, number, amount and name exactly as given, and spell names the way the person spelled them. ' +
  'Never add facts, numbers, names, causes, promises or events that are not in the text. ' +
  'Use simple natural English that sounds like a real person wrote it. No formal filler, no AI-sounding phrases, no repetition. ' +
  'Do not use quotation marks, colons, apostrophes, underscores, em dashes, bullet points or decorative symbols, so avoid contractions and possessives. ' +
  'If the text is in Amharic, write it in English. ' +
  'A challenge stays a challenge. A recommendation stays a recommendation and says what should be done. ' +
  'Never say that the text was improved, edited, corrected or rewritten, and never add notes, comments, greetings or explanations. Give only the final text.';

function clean_(t) {
  return String(t || '')
    .replace(/[\u201C\u201D"]/g, '')
    .replace(/\s*[\u2014\u2013]\s*/g, ', ')
    .replace(/_/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

// tries each model in AI_MODELS; retries when the AI service is busy (429, 500, 529) instead of failing at once
function callClaude_(system, userText, maxTokens) {
  const props0 = PropertiesService.getScriptProperties();
  // no Anthropic key but a Gemini key: use the free Gemini helper instead
  if (!props0.getProperty(AI_KEY_PROP) && props0.getProperty(GEMINI_KEY_PROP)) return callGemini_(system, userText, maxTokens);
  const key = props0.getProperty(AI_KEY_PROP);
  if (!key) throw new Error('The AI helper is not set up. In the Apps Script editor, open Project Settings (gear icon), scroll to Script properties, click Add script property, enter the name GEMINI_API_KEY (free) or ANTHROPIC_API_KEY and your key as the value, click Save script properties, then refresh this page.');
  let lastErr = '';
  for (let m = 0; m < AI_MODELS.length; m++) {
    const opts = {
      method: 'post', contentType: 'application/json',
      headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
      payload: JSON.stringify({ model: AI_MODELS[m], max_tokens: maxTokens || 800, system: system, messages: [{ role: 'user', content: userText }] }),
      muteHttpExceptions: true
    };
    let res, code;
    for (let attempt = 0; attempt < 3; attempt++) {
      res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', opts);
      code = res.getResponseCode();
      if (code === 200 || [429, 500, 502, 503, 529].indexOf(code) < 0) break;
      Utilities.sleep(1200 * (attempt + 1));
    }
    let body = {};
    try { body = JSON.parse(res.getContentText()); } catch (e) { /* keep empty */ }
    if (code === 200) {
      return (body.content || []).filter(function (c) { return c.type === 'text'; }).map(function (c) { return c.text || ''; }).join('').trim();
    }
    const msg = body && body.error && body.error.message ? body.error.message : ('HTTP ' + code);
    lastErr = 'AI request failed (' + code + ', ' + AI_MODELS[m] + '): ' + msg + '.';
    if (code === 401 || code === 403) { lastErr += ' The API key was rejected. Check ANTHROPIC_API_KEY in Script properties.'; break; }
    if (code === 429) lastErr += ' The AI service is busy. Wait a minute and try again.';
  }
  throw new Error(lastErr);
}

// free Gemini helper (key from aistudio.google.com); tries each model in GEMINI_MODELS
function callGemini_(system, userText, maxTokens) {
  const key = PropertiesService.getScriptProperties().getProperty(GEMINI_KEY_PROP);
  let lastErr = '';
  for (let m = 0; m < GEMINI_MODELS.length; m++) {
    const opts = {
      method: 'post', contentType: 'application/json',
      headers: { 'x-goog-api-key': key },
      payload: JSON.stringify({
        systemInstruction: { parts: [{ text: system }] },
        contents: [{ role: 'user', parts: [{ text: userText }] }],
        generationConfig: { maxOutputTokens: Math.max(2048, (maxTokens || 800) * 2), temperature: 0.3 }
      }),
      muteHttpExceptions: true
    };
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODELS[m] + ':generateContent';
    let res, code;
    for (let attempt = 0; attempt < 3; attempt++) {
      res = UrlFetchApp.fetch(url, opts);
      code = res.getResponseCode();
      if (code === 200 || [429, 500, 502, 503].indexOf(code) < 0) break;
      Utilities.sleep(1500 * (attempt + 1));
    }
    let body = {};
    try { body = JSON.parse(res.getContentText()); } catch (e) { /* keep empty */ }
    if (code === 200) {
      const parts = (((body.candidates || [])[0] || {}).content || {}).parts || [];
      const text = parts.map(function (p) { return p.text || ''; }).join('').trim();
      if (text) return text;
      lastErr = 'Gemini returned an empty answer (' + GEMINI_MODELS[m] + ').';
      continue;
    }
    const msg = body && body.error && body.error.message ? body.error.message : ('HTTP ' + code);
    lastErr = 'Gemini request failed (' + code + ', ' + GEMINI_MODELS[m] + '): ' + msg + '.';
    if (code === 400 && /api key/i.test(msg)) { lastErr += ' Check GEMINI_API_KEY in Script properties.'; break; }
    if (code === 429) lastErr += ' The free limit was reached. Wait a minute, or until tomorrow if the daily limit was reached.';
  }
  throw new Error(lastErr);
}

function parseJsonArray_(text, expected) {
  let t = String(text || '').trim().replace(/^```(?:json)?/i, '').replace(/```$/, '').trim();
  const a = t.indexOf('['), b = t.lastIndexOf(']');
  if (a >= 0 && b > a) t = t.slice(a, b + 1);
  const arr = JSON.parse(t);
  if (!Array.isArray(arr) || (expected && arr.length !== expected)) throw new Error('Unexpected AI answer.');
  return arr.map(function (x) { return clean_(x); });
}

function numbersOf_(t) {
  return (String(t).match(/\d[\d,]*\.?\d*/g) || []).map(function (n) { return n.replace(/,/g, '').replace(/\.$/, ''); }).sort();
}

function rewriteOk_(orig, out) {
  if (!out) return false;
  const o = String(orig).trim(), r = String(out).trim();
  if (r.length < o.length * 0.3 || r.length > o.length * 3 + 80) return false;
  if (/^(here is|here are|here's|improved|corrected|rewritten|revised|sure|certainly|sorry|i cannot|i can not|i am unable|as an ai)/i.test(r)) return false;
  if (/(improved version|corrected version|rewritten|edited version)/i.test(r)) return false;
  return numbersOf_(o).join('|') === numbersOf_(r).join('|');
}

function rewriteBatch_(items, ctx, strict) {
  const list = items.map(function (it, i) { return (i + 1) + ') [' + it.kind + '] ' + it.text; }).join('\n');
  const user = ctx + 'Rewrite each item below for an official report. ' +
    'Fix all spelling, grammar and punctuation mistakes and make the wording clear and professional. Keep the meaning, every fact, every number and every name exactly. ' +
    'A challenge stays a challenge and a recommendation stays a recommendation (a recommendation says what should be done). ' +
    (strict ? 'Your earlier answer changed or lost a number, added something, or included commentary. Keep every number exactly and add nothing. ' : '') +
    'Return only a JSON array of strings, in the same order, with exactly ' + items.length + ' strings.\n\n' + list;
  const out = callClaude_(AI_SYSTEM, user, 1800);
  try { return parseJsonArray_(out, items.length); }
  catch (e) {
    if (items.length === 1) return [clean_(out)];
    return items.map(function () { return null; });
  }
}

function improveTexts(p) {
  const items = (p.items || []).slice(0, 14).map(function (it) {
    return { kind: it.kind === 'recommendation' ? 'recommendation' : 'challenge', text: String(it.text || '').slice(0, 1500) };
  }).filter(function (it) { return it.text.trim(); });
  if (!items.length) throw new Error('Type something first.');
  const ctx = p.context ? 'Context about the activation: ' + String(p.context).slice(0, 300) + '\n\n' : '';

  const result = items.map(function (it) { return it.text; });
  let pending = items.map(function (_, i) { return i; });
  for (let attempt = 0; attempt < 2 && pending.length; attempt++) {
    const batch = pending.map(function (i) { return items[i]; });
    const got = rewriteBatch_(batch, ctx, attempt > 0);
    const still = [];
    pending.forEach(function (idx, n) {
      if (rewriteOk_(items[idx].text, got[n])) result[idx] = got[n]; else still.push(idx);
    });
    pending = still;
  }
  return { items: result, kept: pending.length };
}

function suggestRecommendations(p) {
  const ch = (p.challenges || []).map(function (c) { return String(c).slice(0, 700); }).filter(String).slice(0, 8);
  (p.stockKeys || []).forEach(function (k) {
    if (STOCK[k] && !STOCK[k].rec.length) ch.push(STOCK[k].challenge[0].replace('{also}', ''));
  });
  if (!ch.length) throw new Error('Type a challenge of your own first. The receipt and GPS options already come with recommendations.');
  const ctx = p.context ? 'Context about the activation: ' + String(p.context).slice(0, 300) + '\n\n' : '';
  const user = ctx + 'This is a different task: write new recommendations. These are the challenges from an activation:\n' +
    ch.map(function (c, i) { return (i + 1) + ') ' + c; }).join('\n') +
    '\n\nWrite 1 to 3 recommendations that follow directly from these challenges. Each one is one or two short sentences that say what should be done and with whom. ' +
    'Only mention parties that appear in the challenges or in the context (such as clinic owners, Tiko finance, Tiko, mobilizers). Do not invent facts or promises. ' +
    'Return only a JSON array of strings.';
  const out = callClaude_(AI_SYSTEM, user, 900);
  const arr = parseJsonArray_(out, 0).filter(String).slice(0, 3);
  if (!arr.length) throw new Error('No suggestion came back. Try again.');
  return { items: arr };
}

// ---- basic spelling fixes, used only when the AI cannot be reached ----
const TYPO_FIXES = {
  recit: 'receipt', receit: 'receipt', reciept: 'receipt', isue: 'issue', isues: 'issues',
  moblizer: 'mobilizer', moblizers: 'mobilizers', workig: 'working', gud: 'good',
  bcause: 'because', becouse: 'because', girs: 'girls', gils: 'girls', clinc: 'clinic',
  problm: 'problem', probelm: 'problem', payement: 'payment', paymant: 'payment',
  finace: 'finance', recomend: 'recommend', teh: 'the'
};

function localFix_(t) {
  let s = clean_(t).replace(/[A-Za-z]+/g, function (w) { return TYPO_FIXES[w.toLowerCase()] || w; }).replace(/\bi\b/g, 'I');
  if (!s) return s;
  s = s.charAt(0).toUpperCase() + s.slice(1);
  return /[.!?]$/.test(s) ? s : s + '.';
}

// rewrites the challenges and recommendations typed by the coordinator; never blocks the report
function polishCustom_(cList, rList, ctx, notes) {
  const items = cList.map(function (t) { return { kind: 'challenge', text: t }; })
    .concat(rList.map(function (t) { return { kind: 'recommendation', text: t }; }));
  if (!items.length) return { c: cList, r: rList };
  let fixed;
  try {
    const r = improveTexts({ items: items, context: ctx });
    fixed = r.items.map(function (t, i) { return t === items[i].text ? localFix_(t) : t; });
    if (r.kept) notes.push(r.kept + ' wording item(s) got only basic spelling fixes, because the AI answer changed a number or added something.');
  } catch (e) {
    notes.push('The AI could not rewrite your wording: ' + errText_(e) + ' Basic spelling fixes were used instead.');
    fixed = items.map(function (it) { return localFix_(it.text); });
  }
  return { c: fixed.slice(0, cList.length), r: fixed.slice(cList.length) };
}

// ======================================================
//  DIAGNOSTICS - run these from the editor and read the Execution log
// ======================================================
function testAI() {
  const out = improveTexts({ items: [{ kind: 'challenge', text: 'the girls was not many bcause rain' }, { kind: 'recommendation', text: 'the moblizers is workig good' }], context: 'Test.' });
  Logger.log('Result: ' + JSON.stringify(out));
  return out;
}

function checkSetup() {
  const props = PropertiesService.getScriptProperties();
  Logger.log('Anthropic key saved: ' + (props.getProperty(AI_KEY_PROP) ? 'YES' : 'no'));
  Logger.log('Gemini key saved: ' + (props.getProperty(GEMINI_KEY_PROP) ? 'YES' : 'no'));
  if (!props.getProperty(AI_KEY_PROP) && !props.getProperty(GEMINI_KEY_PROP)) Logger.log('NO AI KEY - add GEMINI_API_KEY (free) or ANTHROPIC_API_KEY in Script properties');
  try {
    const id = templateId_();
    const f = DriveApp.getFileById(id);
    Logger.log('Template OK: ' + f.getName() + ' ' + f.getUrl());
    const body = DocumentApp.openById(id).getBody();
    ['ACTIVITY_TYPE', 'LOCATION', 'DATE', 'PERSONNEL', 'SUMMARY', 'TOTAL', 'MOBILIZERS', 'CONSENT', 'PROVIDERS', 'TABLEAU', 'INC_QTY', 'INC_UNIT', 'INC_AMOUNT', 'OTHER_DESC', 'OTHER_AMOUNT', 'TOTAL_EXPENSE', 'CHALLENGES', 'RECOMMENDATIONS', 'PHOTOS'].forEach(function (k) {
      Logger.log((body.findText('\\{\\{' + k + '\\}\\}') ? 'found   ' : 'MISSING ') + '{{' + k + '}}');
    });
  } catch (e) { Logger.log('Template problem: ' + errText_(e)); }
  try { Logger.log('Workbook: ' + workbook_().getUrl()); } catch (e) { Logger.log('Workbook problem: ' + errText_(e)); }
}

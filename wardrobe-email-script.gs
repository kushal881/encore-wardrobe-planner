/**
 * Encore Prime Furniture: wardrobe planner email handler (Google Apps Script web app).
 * Runs as sales@encoreprimefurniture.com. The page at wardrobe.encoreprimefurniture.com posts here.
 *   type "submit": a new form, or changed answers for an existing reference (revision 2, 3...).
 *     Emails info@ (floor plan attached, replies go to the client) and a copy to the client (replies go to info@),
 *     saves the floor plan in Drive and adds a row to the Sheet.
 *   type "edit": the client asks to change answers already sent. Emails info@ and tells the client the form is open again.
 * The emails are built here from plain text values (every value escaped), never from HTML sent by the page.
 * Deploy: Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 */
const TO = 'info@encoreprimefurniture.com';
const FROM_NAME = 'Encore Prime Furniture';
const FOLDER_NAME = 'Wardrobe planner - floor plans';
const SHEET_NAME = 'Wardrobe planner - submissions';
const MAX_FILE_BYTES = 10 * 1024 * 1024;
const REF_RE = /^WP-\d{4}-\d{4}$/;

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) { return out({ ok: true, ref: 'WP-0000-0000', rev: 1 }); } // honeypot
    const name = clean(d.name, 100), phone = clean(d.phone, 30), email = clean(d.email, 120);
    if (!name || !phone || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) { return out({ ok: false, error: 'missing' }); }
    if (tooMany(email)) { return out({ ok: false, error: 'limit' }); }
    return d.type === 'edit' ? editRequest(d, name, phone, email) : submit(d, name, phone, email);
  } catch (err) {
    console.error(err);
    return out({ ok: false, error: 'server' });
  }
}

function submit(d, name, phone, email) {
  const city = clean(d.city, 200), report = cleanReport(d.report), text = String(d.text || '').slice(0, 50000);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let ref = clean(d.ref, 20), rev = 1;
  const known = REF_RE.test(ref) ? lastRow(ref) : null;
  if (known) {
    rev = Number(known.rev) + 1;
  } else {
    const props = PropertiesService.getScriptProperties();
    const n = Number(props.getProperty('count') || 0) + 1;
    props.setProperty('count', String(n));
    ref = 'WP-' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy') + '-' + ('000' + n).slice(-4);
  }
  sheet().appendRow([new Date(), rev > 1 ? 'Changed answers' : 'New form', ref, rev, name, phone, email, city, '', text]);
  const row = sheet().getLastRow();
  lock.releaseLock();

  let blob = null, fileUrl = '';
  if (d.file && d.file.data) {
    const bytes = Utilities.base64Decode(d.file.data);
    if (bytes.length <= MAX_FILE_BYTES) {
      blob = Utilities.newBlob(bytes, clean(d.file.type, 100) || 'application/octet-stream', ref + ' r' + rev + ' - ' + clean(d.file.name, 120));
      fileUrl = folder().createFile(blob).getUrl();
      sheet().getRange(row, 9).setValue(fileUrl);
    }
  }

  const tag = ref + (rev > 1 ? ', revision ' + rev : '');
  const head = [['Reference', tag], ['Name', name], ['Mobile', phone], ['Email', email], ['Site', city || '-'], ['Floor plan', fileUrl ? 'Attached and saved in Drive' : 'Not attached']];
  const intro = rev > 1 ? 'The client has sent changed answers. Earlier answers for this reference are in the Sheet.' : 'A new wardrobe planner form has come in.';
  GmailApp.sendEmail(TO, (rev > 1 ? 'Wardrobe form changed: ' : 'Wardrobe form: ') + name + (city ? ' - ' + city : '') + ' (' + tag + ')', intro + '\n\n' + text,
    { name: FROM_NAME, replyTo: email, htmlBody: html(intro, [{ h: 'Form', rows: head }].concat(report)), attachments: blob ? [blob] : [] });

  const hello = 'Dear ' + name + ',';
  const lead = rev > 1 ? 'Thank you. We have received your changed answers (reference ' + tag + '). Here is a copy.' : 'Thank you for filling in the Encore Prime Furniture wardrobe planner. Here is a copy of your answers (reference ' + ref + ').';
  const next = 'We will call you on ' + phone + ' to discuss your wardrobes. To change your answers later, use "Ask to change my answers" on the form page, or reply to this email.';
  GmailApp.sendEmail(email, 'Your wardrobe planner answers - Encore Prime Furniture (' + tag + ')', hello + '\n\n' + lead + '\n' + next + '\n\n' + text + signature(),
    { name: FROM_NAME, replyTo: TO, htmlBody: html(hello + ' ' + lead + ' ' + next, report, true) });
  return out({ ok: true, ref: ref, rev: rev });
}

function editRequest(d, name, phone, email) {
  const ref = clean(d.ref, 20), why = String(d.why || '').slice(0, 2000).trim();
  const known = REF_RE.test(ref) ? lastRow(ref) : null;
  if (!known) { return out({ ok: false, error: 'unknown' }); }
  sheet().appendRow([new Date(), 'Change request', ref, known.rev, name, phone, email, '', '', why]);
  GmailApp.sendEmail(TO, 'Wardrobe form change request: ' + name + ' (' + ref + ')',
    name + ' (' + phone + ', ' + email + ') has asked to change the answers sent under ' + ref + '.\n\nWhat they want to change:\n' + (why || '(not written)') + '\n\nThe form is open again for them; their changed answers will come as revision ' + (Number(known.rev) + 1) + '.',
    { name: FROM_NAME, replyTo: email });
  GmailApp.sendEmail(email, 'You can now change your wardrobe planner answers (' + ref + ')',
    'Dear ' + name + ',\n\nWe have your request to change your answers (reference ' + ref + '). The form is open again: make your changes and press "Send changed answers" at the end. We will be in touch.' + signature(),
    { name: FROM_NAME, replyTo: TO });
  return out({ ok: true, ref: ref });
}

function doGet() { return out({ ok: true, service: 'Encore wardrobe planner' }); }

/* ---------- helpers ---------- */
function clean(v, max) { return String(v || '').replace(/[\r\n]+/g, ' ').trim().slice(0, max); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function signature() { return '\n\nEncore Prime Furniture\nPhone and WhatsApp: +91 93101 10595\nMonday to Saturday, 9 am to 6 pm'; }

/** At most 6 sends an hour for one email address, so the form cannot be used to flood someone's inbox. */
function tooMany(email) {
  const cache = CacheService.getScriptCache(), key = 'n:' + email.toLowerCase();
  const n = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(n), 3600);
  return n > 6;
}

/** Keeps only plain text in the summary sections the page sends: {h, cols?, rows: [[text]]}. */
function cleanReport(r) {
  if (!Array.isArray(r)) { return []; }
  return r.slice(0, 60).map(function (s) {
    return {
      h: clean(s && s.h, 120),
      cols: Array.isArray(s && s.cols) ? s.cols.slice(0, 10).map(function (c) { return clean(c, 60); }) : null,
      rows: Array.isArray(s && s.rows) ? s.rows.slice(0, 200).map(function (row) { return (Array.isArray(row) ? row : []).slice(0, 10).map(function (c) { return String(c == null ? '' : c).slice(0, 2000); }); }) : []
    };
  });
}

function html(intro, sections, toClient) {
  const th = 'text-align:left;padding:6px 10px;border-bottom:1px solid #dcdcdc;background:#faf9f6;font-size:12px;';
  const td = 'text-align:left;padding:6px 10px;border-bottom:1px solid #dcdcdc;vertical-align:top;';
  let h = '<div style="font-family:Arial,sans-serif;color:#242424;max-width:760px">'
    + '<div style="height:4px;background:linear-gradient(90deg,#f4c542 0 16.6%,#32bed0 16.6% 33.3%,#315ead 33.3% 50%,#d9434e 50% 66.6%,#54866a 66.6% 83.3%,#ec8745 83.3%)"></div>'
    + '<p style="font-size:18px;font-weight:bold;margin:16px 0 8px">Encore Prime Furniture: wardrobe planner</p>'
    + '<p style="font-size:14px;line-height:1.5">' + esc(intro) + '</p>';
  sections.forEach(function (s) {
    if (!s.rows.length) { return; }
    h += '<p style="font-size:15px;font-weight:bold;margin:20px 0 6px">' + esc(s.h) + '</p><table style="border-collapse:collapse;width:100%;font-size:13px">';
    if (s.cols) { h += '<tr>' + s.cols.map(function (c) { return '<th style="' + th + '">' + esc(c) + '</th>'; }).join('') + '</tr>'; }
    s.rows.forEach(function (row) {
      h += '<tr>' + row.map(function (c, j) { return !s.cols && j === 0 ? '<th style="' + td + 'width:34%;color:#5c5c5c">' + esc(c) + '</th>' : '<td style="' + td + '">' + esc(c) + '</td>'; }).join('') + '</tr>';
    });
    h += '</table>';
  });
  if (toClient) { h += '<p style="font-size:13px;color:#5c5c5c;margin-top:24px">Encore Prime Furniture · Phone and WhatsApp: +91 93101 10595 · Monday to Saturday, 9 am to 6 pm</p>'; }
  return h + '</div>';
}

/** Latest row for a reference: {rev}. */
function lastRow(ref) {
  const vals = sheet().getDataRange().getValues();
  for (let i = vals.length - 1; i > 0; i--) {
    if (vals[i][2] === ref) { return { rev: Number(vals[i][3]) || 1 }; }
  }
  return null;
}

function folder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('folderId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* deleted: make a new one */ } }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('folderId', f.getId());
  return f;
}

function sheet() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('sheetId');
  if (id) { try { return SpreadsheetApp.openById(id).getSheets()[0]; } catch (e) { /* deleted: make a new one */ } }
  const ss = SpreadsheetApp.create(SHEET_NAME);
  const sh = ss.getSheets()[0];
  sh.appendRow(['Received', 'What', 'Reference', 'Revision', 'Name', 'Mobile', 'Email', 'Site', 'Floor plan', 'Answers or request']);
  sh.setFrozenRows(1);
  props.setProperty('sheetId', ss.getId());
  return sh;
}

/** Run once from the editor (select "setup", press Run) to grant access and create the Sheet and Drive folder. */
function setup() { folder(); sheet(); }

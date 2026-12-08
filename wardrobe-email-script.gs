/**
 * Encore Prime Furniture: wardrobe planner back end (Google Apps Script web app, runs as sales@encoreprimefurniture.com).
 * The page at wardrobe.encoreprimefurniture.com posts here. Requests (type):
 *   save     the family's main contact saves the form (first save creates it and emails them a private "continue" link)
 *   load     the main contact opens the saved form (from any device, with their private link)
 *   invite   the main contact sends a family member a link to fill in their own clothes and accessories
 *   mload    a family member opens their link
 *   msubmit  a family member sends their details: the form updates, the main contact and the member get an email,
 *            and if the form was already sent to Encore, info@ gets the updated design brief
 *   submit   the main contact sends the form: info@ gets the design brief (floor plan attached), the client a copy
 *   edit     the main contact asks to change answers already sent
 * Saved forms are JSON files in the Drive folder "Wardrobe planner - saved forms"; every send is a row in the Sheet.
 * Emails are built here from plain text values (all escaped), never from HTML sent by the page.
 * Deploy: Deploy > Manage deployments > edit > New version (the web address stays the same).
 */
const TO = 'kushal@encoreprimefurniture.com'; // for now; change back to info@encoreprimefurniture.com later
const FROM_NAME = 'Encore Prime Furniture';
const FOLDER_NAME = 'Wardrobe planner - floor plans';
const SAVED_NAME = 'Wardrobe planner - saved forms';
const SHEET_NAME = 'Wardrobe planner - submissions';
const MAX_FILE_BYTES = 10 * 1024 * 1024;
const REF_RE = /^WP-\d{4}-\d{4}$/;
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) { return out({ ok: true, ref: 'WP-0000-0000', rev: 1 }); } // honeypot
    switch (d.type) {
      case 'save': return out(saveForm(d));
      case 'load': return out(loadForm(d));
      case 'invite': return out(invite(d));
      case 'mload': return out(memberLoad(d));
      case 'msubmit': return out(memberSubmit(d));
      case 'edit': return out(editRequest(d));
      default: return out(submit(d));
    }
  } catch (err) {
    console.error(err);
    return out({ ok: false, error: String(err && err.message || 'server').slice(0, 80) });
  }
}
function doGet() { return out({ ok: true, service: 'Encore wardrobe planner' }); }

/* ---------- saved forms ---------- */
function saveForm(d) {
  const st = d.state || {}, c = st.contact || {};
  if (!clean(c.name, 100) || !clean(c.phone, 30) || !EMAIL_RE.test(clean(c.email, 120))) { return { ok: false, error: 'missing' }; }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let h = d.hid ? fetchForm(d.hid) : null;
    if (h && h.key !== d.key) { return { ok: false, error: 'denied' }; }
    const isNew = !h;
    if (isNew) { h = { hid: 'H' + Utilities.getUuid().replace(/-/g, '').slice(0, 12), key: Utilities.getUuid(), invites: {}, created: new Date().toISOString() }; }
    h.state = overlayMembers(stripState(st), h);
    h.page = clean(d.page, 300) || h.page;
    storeForm(h);
    if (isNew) {
      const link = h.page + '?h=' + h.hid + '&k=' + h.key;
      if (!tooMany(c.email)) {
        GmailApp.sendEmail(c.email, 'Your wardrobe planner - private link to continue', 'Dear ' + clean(c.name, 100) + ',\n\nYour wardrobe planner answers are saved. Use this private link to continue on any phone or computer:\n' + link + '\n\nPlease do not share this link: it opens your whole form. To ask a family member to add their own details, use "Send a link" on the Personal items page.' + signature(), { name: FROM_NAME, replyTo: TO });
      }
    }
    return { ok: true, hid: h.hid, key: h.key, state: ownerState(h) };
  } finally { lock.releaseLock(); }
}

function loadForm(d) {
  const h = fetchForm(d.hid);
  if (!h || h.key !== d.key) { return { ok: false, error: 'denied' }; }
  return { ok: true, hid: h.hid, key: h.key, state: ownerState(h) };
}

function invite(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const h = fetchForm(d.hid);
    if (!h || h.key !== d.key) { return { ok: false, error: 'denied' }; }
    const mid = String(d.mid || ''), m = (h.state.members || []).find(function (x) { return String(x.id) === mid; });
    if (!m) { return { ok: false, error: 'member' }; }
    const inv = h.invites[mid] || { t: Utilities.getUuid().replace(/-/g, '') };
    const email = clean(d.email, 120);
    inv.sent = new Date().toISOString();
    if (EMAIL_RE.test(email)) { inv.email = email; }
    h.invites[mid] = inv;
    storeForm(h);
    const link = h.page + '?h=' + h.hid + '&m=' + mid + '&t=' + inv.t;
    const owner = clean(h.state.contact.name, 100), who = clean(m.name, 100) || 'there';
    if (EMAIL_RE.test(email) && !tooMany(email)) {
      GmailApp.sendEmail(email, owner + ' asked you to add your wardrobe details', 'Dear ' + who + ',\n\n' + owner + ' is planning new wardrobes with Encore Prime Furniture and has asked you to add your own clothes and accessories. It takes about 10 minutes:\n' + link + '\n\nYour answers go into the same family form, and you will both get an email when you send them.' + signature(), { name: FROM_NAME, replyTo: TO });
    }
    return { ok: true, link: link, sent: inv.sent, emailed: EMAIL_RE.test(email) };
  } finally { lock.releaseLock(); }
}

function memberLoad(d) {
  const h = fetchForm(d.hid), inv = h && h.invites[String(d.mid)];
  if (!inv || inv.t !== d.t) { return { ok: false, error: 'denied' }; }
  const st = JSON.parse(JSON.stringify(h.state)); delete st.invites; delete st.hid; delete st.key;
  return { ok: true, state: st, mid: String(d.mid), done: inv.done || '' };
}

function memberSubmit(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let h, m, inv;
  try {
    h = fetchForm(d.hid); inv = h && h.invites[String(d.mid)];
    if (!inv || inv.t !== d.t) { return { ok: false, error: 'denied' }; }
    const mid = String(d.mid), st = h.state;
    const i = (st.members || []).findIndex(function (x) { return String(x.id) === mid; });
    if (i < 0) { return { ok: false, error: 'member' }; }
    const u = d.member || {};
    ['gender', 'age', 'hft', 'hin', 'married', 'diff'].forEach(function (k) { if (u[k] !== undefined) { st.members[i][k] = clean(u[k], 30); } });
    m = st.members[i];
    ['have', 'custom', 'lockers', 'fit', 'special'].forEach(function (k) { st[k] = st[k] || {}; st[k][mid] = d.data && d.data[k] !== undefined ? d.data[k] : st[k][mid]; });
    inv.done = new Date().toISOString();
    if (EMAIL_RE.test(clean(d.email, 120))) { inv.email = clean(d.email, 120); }
    storeForm(h);
  } finally { lock.releaseLock(); }

  const who = clean(m.name, 100) || 'A family member', c = h.state.contact, mine = cleanReport(d.mine);
  const ownerMail = clean(c.email, 120), memberMail = inv.email || '';
  const intro = who + ' has filled in their wardrobe details. They are now part of your family form' + (h.state.sent ? ' and have been sent to Encore.' : '. Send the form when everyone is ready.');
  if (EMAIL_RE.test(ownerMail) && !tooMany(ownerMail)) {
    GmailApp.sendEmail(ownerMail, who + ' has filled in their wardrobe details', 'Dear ' + clean(c.name, 100) + ',\n\n' + intro + signature(), { name: FROM_NAME, replyTo: TO, htmlBody: html('Dear ' + clean(c.name, 100) + ', ' + intro, mine, true) });
  }
  if (EMAIL_RE.test(memberMail) && memberMail.toLowerCase() !== ownerMail.toLowerCase() && !tooMany(memberMail)) {
    const t = 'Thank you, ' + who + '. Your details have reached ' + clean(c.name, 100) + ' and Encore Prime Furniture. Here is a copy.';
    GmailApp.sendEmail(memberMail, 'Your wardrobe details - Encore Prime Furniture', t + signature(), { name: FROM_NAME, replyTo: TO, htmlBody: html(t, mine, true) });
  }
  let rev = 0;
  if (h.state.sent && REF_RE.test(h.state.sent.ref)) {
    const r = toEncore(h.state.sent.ref, c, cleanReport(d.report), String(d.text || '').slice(0, 50000), null, who + ' (family member) has added their details through their own link.');
    rev = r.rev;
    const h2 = fetchForm(d.hid); h2.state.sent = { ref: r.ref, rev: r.rev }; storeForm(h2);
  }
  return { ok: true, rev: rev };
}

/* ---------- sending to Encore ---------- */
function submit(d) {
  const name = clean(d.name, 100), phone = clean(d.phone, 30), email = clean(d.email, 120);
  if (!name || !phone || !EMAIL_RE.test(email)) { return { ok: false, error: 'missing' }; }
  if (tooMany(email)) { return { ok: false, error: 'limit' }; }
  const report = cleanReport(d.report), text = String(d.text || '').slice(0, 50000);
  const c = { name: name, phone: phone, email: email, site: clean(d.city, 200) };
  const r = toEncore(clean(d.ref, 20), c, report, text, d.file, '');
  const tag = r.ref + (r.rev > 1 ? ', revision ' + r.rev : '');
  const hello = 'Dear ' + name + ',';
  const lead = r.rev > 1 ? 'Thank you. We have received your changed answers (reference ' + tag + '). Here is a copy.' : 'Thank you for filling in the Encore Prime Furniture wardrobe planner. Here is a copy of your answers (reference ' + r.ref + ').';
  const next = 'We will call you on ' + phone + ' to discuss your wardrobes. To change your answers later, use "Ask to change my answers" on the form page, or reply to this email.';
  GmailApp.sendEmail(email, 'Your wardrobe planner answers - Encore Prime Furniture (' + tag + ')', hello + '\n\n' + lead + '\n' + next + '\n\n' + text + signature(),
    { name: FROM_NAME, replyTo: TO, htmlBody: html(hello + ' ' + lead + ' ' + next, report, true) });
  if (d.hid) {
    const h = fetchForm(d.hid);
    if (h && h.key === d.key) { if (d.state) { h.state = overlayMembers(stripState(d.state), h); } h.state.sent = { ref: r.ref, rev: r.rev }; storeForm(h); }
  }
  return { ok: true, ref: r.ref, rev: r.rev };
}

/** Emails info@ the design brief, adds a Sheet row, saves the floor plan. Returns {ref, rev}. */
function toEncore(ref, c, report, text, file, note) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let rev = 1, row;
  try {
    const known = REF_RE.test(ref) ? lastRow(ref) : null;
    if (known) { rev = Number(known.rev) + 1; } else {
      const props = PropertiesService.getScriptProperties();
      const n = Number(props.getProperty('count') || 0) + 1;
      props.setProperty('count', String(n));
      ref = 'WP-' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy') + '-' + ('000' + n).slice(-4);
    }
    sheet().appendRow([new Date(), rev > 1 ? 'Changed answers' : 'New form', ref, rev, clean(c.name, 100), clean(c.phone, 30), clean(c.email, 120), clean(c.site, 200), '', text]);
    row = sheet().getLastRow();
  } finally { lock.releaseLock(); }
  let blob = null, fileUrl = '';
  if (file && file.data) {
    const bytes = Utilities.base64Decode(file.data);
    if (bytes.length <= MAX_FILE_BYTES) {
      blob = Utilities.newBlob(bytes, clean(file.type, 100) || 'application/octet-stream', ref + ' r' + rev + ' - ' + clean(file.name, 120));
      fileUrl = folder(FOLDER_NAME, 'folderId').createFile(blob).getUrl();
      sheet().getRange(row, 9).setValue(fileUrl);
    }
  }
  const tag = ref + (rev > 1 ? ', revision ' + rev : '');
  const intro = (note ? note + ' ' : '') + (rev > 1 ? 'Changed answers for this reference; earlier ones are in the Sheet.' : 'A new wardrobe planner form has come in.');
  const head = [['Reference', tag], ['Floor plan', fileUrl ? 'Attached and saved in Drive' : 'Not attached'], ['Design brief', 'Attached as a .md file: download it and add it to a Claude chat to design the wardrobes']];
  const brief = Utilities.newBlob('Reference: ' + tag + '\n\n' + text, 'text/markdown', 'Wardrobe design brief - ' + clean(c.name, 60).replace(/[^A-Za-z0-9 ._-]/g, '') + ' - ' + ref + (rev > 1 ? ' rev ' + rev : '') + '.md');
  GmailApp.sendEmail(TO, (rev > 1 ? 'Wardrobe form changed: ' : 'Wardrobe form: ') + clean(c.name, 100) + (c.site ? ' - ' + clean(c.site, 100) : '') + ' (' + tag + ')', intro + '\n\n' + text,
    Object.assign({ name: FROM_NAME, htmlBody: html(intro, [{ h: 'Form', rows: head }].concat(report)), attachments: blob ? [brief, blob] : [brief] }, EMAIL_RE.test(c.email || '') ? { replyTo: c.email } : {}));
  return { ref: ref, rev: rev };
}

function editRequest(d) {
  const name = clean(d.name, 100), phone = clean(d.phone, 30), email = clean(d.email, 120);
  if (!name || !EMAIL_RE.test(email) || tooMany(email)) { return { ok: false, error: 'missing' }; }
  const ref = clean(d.ref, 20), why = String(d.why || '').slice(0, 2000).trim();
  const known = REF_RE.test(ref) ? lastRow(ref) : null;
  if (!known) { return { ok: false, error: 'unknown' }; }
  sheet().appendRow([new Date(), 'Change request', ref, known.rev, name, phone, email, '', '', why]);
  GmailApp.sendEmail(TO, 'Wardrobe form change request: ' + name + ' (' + ref + ')',
    name + ' (' + phone + ', ' + email + ') has asked to change the answers sent under ' + ref + '.\n\nWhat they want to change:\n' + (why || '(not written)') + '\n\nThe form is open again for them; their changed answers will come as revision ' + (Number(known.rev) + 1) + '.',
    { name: FROM_NAME, replyTo: email });
  GmailApp.sendEmail(email, 'You can now change your wardrobe planner answers (' + ref + ')',
    'Dear ' + name + ',\n\nWe have your request to change your answers (reference ' + ref + '). The form is open again: make your changes and press "Send changed answers" at the end. We will be in touch.' + signature(),
    { name: FROM_NAME, replyTo: TO });
  return { ok: true, ref: ref };
}

/* ---------- helpers ---------- */
function clean(v, max) { return String(v == null ? '' : v).replace(/[\r\n]+/g, ' ').trim().slice(0, max); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function signature() { return '\n\nEncore Prime Furniture\nPhone and WhatsApp: +91 99532 71798\nMonday to Saturday, 9 am to 6 pm'; }

/** At most 8 emails an hour to one address, so the form cannot be used to flood someone's inbox. */
function tooMany(email) {
  const cache = CacheService.getScriptCache(), key = 'n:' + String(email).toLowerCase();
  const n = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(n), 3600);
  return n > 8;
}

/** The form as the page keeps it, without page-only fields; at most 400 KB. */
function stripState(st) {
  const s = JSON.parse(JSON.stringify(st || {}));
  delete s.invites; delete s.hid; delete s.key; delete s.sent; delete s.editing;
  if (JSON.stringify(s).length > 400000) { throw new Error('too large'); }
  return s;
}
/** A member who filled in their own details keeps them, unless the main contact has seen that version since. */
function overlayMembers(next, h) {
  const prev = h.state || {}, seen = next.seen || {};
  Object.keys(h.invites || {}).forEach(function (mid) {
    const inv = h.invites[mid];
    if (!inv.done || seen[mid] === inv.done) { return; }
    ['have', 'custom', 'lockers', 'fit', 'special'].forEach(function (k) { next[k] = next[k] || {}; if (prev[k] && prev[k][mid] !== undefined) { next[k][mid] = prev[k][mid]; } });
    const pm = (prev.members || []).find(function (x) { return String(x.id) === mid; }), nm = (next.members || []).find(function (x) { return String(x.id) === mid; });
    if (pm && nm) { ['gender', 'age', 'hft', 'hin', 'married', 'diff'].forEach(function (k) { if (pm[k] !== undefined) { nm[k] = pm[k]; } }); }
  });
  next.sent = prev.sent || next.sent || null;
  return next;
}
function ownerState(h) {
  const s = JSON.parse(JSON.stringify(h.state));
  s.invites = {};
  Object.keys(h.invites || {}).forEach(function (mid) { const v = h.invites[mid]; s.invites[mid] = { link: h.page + '?h=' + h.hid + '&m=' + mid + '&t=' + v.t, sent: v.sent || '', done: v.done || '', email: v.email || '' }; });
  return s;
}
function fetchForm(hid) {
  if (!/^H[0-9a-f]{12}$/.test(String(hid || ''))) { return null; }
  const id = PropertiesService.getScriptProperties().getProperty('f:' + hid);
  if (!id) { return null; }
  try { return JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString()); } catch (e) { return null; }
}
function storeForm(h) {
  h.updated = new Date().toISOString();
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('f:' + h.hid), body = JSON.stringify(h);
  if (id) { try { DriveApp.getFileById(id).setContent(body); return; } catch (e) { /* recreate below */ } }
  const f = folder(SAVED_NAME, 'savedId').createFile(h.hid + ' - ' + clean(h.state.contact && h.state.contact.name, 60) + '.json', body, 'application/json');
  props.setProperty('f:' + h.hid, f.getId());
}

/** Keeps only plain text in the summary sections the page sends: {h, cols?, rows: [[text]]}. */
function cleanReport(r) {
  if (!Array.isArray(r)) { return []; }
  return r.slice(0, 80).map(function (s) {
    return {
      h: clean(s && s.h, 160),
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
  (sections || []).forEach(function (s) {
    if (!s.rows.length) { return; }
    h += '<p style="font-size:15px;font-weight:bold;margin:20px 0 6px">' + esc(s.h) + '</p><table style="border-collapse:collapse;width:100%;font-size:13px">';
    if (s.cols) { h += '<tr>' + s.cols.map(function (c) { return '<th style="' + th + '">' + esc(c) + '</th>'; }).join('') + '</tr>'; }
    s.rows.forEach(function (row) {
      h += '<tr>' + row.map(function (c, j) { return !s.cols && j === 0 ? '<th style="' + td + 'width:34%;color:#5c5c5c">' + esc(c) + '</th>' : '<td style="' + td + '">' + esc(c) + '</td>'; }).join('') + '</tr>';
    });
    h += '</table>';
  });
  if (toClient) { h += '<p style="font-size:13px;color:#5c5c5c;margin-top:24px">Encore Prime Furniture · Phone and WhatsApp: +91 99532 71798 · Monday to Saturday, 9 am to 6 pm</p>'; }
  return h + '</div>';
}

/** Latest Sheet row for a reference: {rev}. */
function lastRow(ref) {
  const vals = sheet().getDataRange().getValues();
  for (let i = vals.length - 1; i > 0; i--) { if (vals[i][2] === ref && vals[i][1] !== 'Change request') { return { rev: Number(vals[i][3]) || 1 }; } }
  for (let i = vals.length - 1; i > 0; i--) { if (vals[i][2] === ref) { return { rev: Number(vals[i][3]) || 1 }; } }
  return null;
}

function folder(name, prop) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(prop);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* deleted: make a new one */ } }
  const f = DriveApp.createFolder(name);
  props.setProperty(prop, f.getId());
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

/** Run once from the editor (select "setup", press Run) to grant access and create the Sheet and Drive folders. */
function setup() { folder(FOLDER_NAME, 'folderId'); folder(SAVED_NAME, 'savedId'); sheet(); }

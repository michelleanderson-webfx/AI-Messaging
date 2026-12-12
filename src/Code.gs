/**
 * AI Messaging Guide: server code (Google Apps Script web app).
 *
 * Data lives in two Google Sheets that setup() creates:
 *   - "AI Messaging Guide - Data": Messaging tab (one row per card) and Settings tab (editors, teams, digest recipients)
 *   - "AI Messaging Guide - Suggestions": one row per suggestion, with Status and Reviewer columns
 * A time trigger emails a digest of new suggestions every Friday at 8 a.m.
 */

var MSG_HEADERS = ['id', 'concern', 'other_concerns', 'team', 'status', 'main_messages', 'key_points', 'examples', 'resources', 'also_see', 'updated', 'updated_by'];
var SUG_HEADERS = ['id', 'submitted_at', 'submitted_by', 'type', 'card', 'card_id', 'suggested_change', 'why', 'status', 'reviewer', 'notes', 'digest_sent'];
var SUG_STATUSES = ['New', 'In review', 'Applied', 'Declined'];
var MAX_CELL = 45000;

/* ------------------------------------------------------------------ web app */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('AI Messaging Guide')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ------------------------------------------------------------------ setup (run once) */

function setup() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('DATA_ID')) {
    installDigestTrigger_();
    Logger.log('Already set up. The Friday digest trigger was refreshed.\nData sheet: ' + SpreadsheetApp.openById(props.getProperty('DATA_ID')).getUrl() +
      '\nSuggestions sheet: ' + SpreadsheetApp.openById(props.getProperty('SUGGEST_ID')).getUrl());
    return;
  }
  var owner = Session.getEffectiveUser().getEmail();

  // Data sheet
  var data = SpreadsheetApp.create('AI Messaging Guide - Data');
  var msg = data.getSheets()[0].setName('Messaging');
  msg.getRange(1, 1, 1, MSG_HEADERS.length).setValues([MSG_HEADERS]);
  msg.getRange(1, 1, msg.getMaxRows(), MSG_HEADERS.length).setNumberFormat('@');
  var now = new Date().toISOString();
  var rows = seedCards_().map(function (c) { c.updated = now; return cardToRow_(c, owner); });
  if (rows.length) msg.getRange(2, 1, rows.length, MSG_HEADERS.length).setValues(rows);
  styleHeader_(msg, MSG_HEADERS.length);
  msg.setColumnWidths(1, MSG_HEADERS.length, 160); msg.setColumnWidth(2, 360);

  var set = data.insertSheet('Settings');
  set.getRange(1, 1, 1, 3).setValues([['Editors (email, one per row)', 'Teams (dropdown list)', 'Digest recipients (email, one per row)']]);
  set.getRange(2, 1, 2, 3).setNumberFormat('@');
  set.getRange(2, 2).setValue('Earned Media');
  set.getRange(2, 3).setValue(owner);
  set.getRange(1, 5).setValue('Notes');
  set.getRange(2, 5).setValue('The person who deployed the web app is always an editor. Add other editors in column A. Only editors can add, edit and delete messaging, and only editors see Draft cards.');
  set.getRange(3, 5).setValue('Keep this spreadsheet shared with editors only. Everyone else uses the web app link.');
  styleHeader_(set, 3);
  set.setColumnWidths(1, 3, 260); set.setColumnWidth(5, 520);

  // Suggestions sheet
  var sug = SpreadsheetApp.create('AI Messaging Guide - Suggestions');
  var ss = sug.getSheets()[0].setName('Suggestions');
  ss.getRange(1, 1, 1, SUG_HEADERS.length).setValues([SUG_HEADERS]);
  ss.getRange(1, 1, ss.getMaxRows(), SUG_HEADERS.length).setNumberFormat('@');
  styleHeader_(ss, SUG_HEADERS.length);
  ss.setColumnWidths(1, SUG_HEADERS.length, 140);
  ss.setColumnWidth(5, 280); ss.setColumnWidth(7, 420); ss.setColumnWidth(8, 280); ss.setColumnWidth(11, 280);
  ss.getRange(2, 9, ss.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(SUG_STATUSES, true).setAllowInvalid(false).build());
  ss.getRange(2, 1, ss.getMaxRows() - 1, SUG_HEADERS.length).setWrap(true).setVerticalAlignment('top');

  props.setProperties({ DATA_ID: data.getId(), SUGGEST_ID: sug.getId() });
  installDigestTrigger_();
  Logger.log('Setup complete.\nData sheet: ' + data.getUrl() + '\nSuggestions sheet: ' + sug.getUrl() +
    '\nNext: Deploy > New deployment > Web app (Execute as: Me, Who has access: your organization).');
}

function styleHeader_(sheet, cols) {
  sheet.getRange(1, 1, 1, cols).setFontWeight('bold').setBackground('#142034').setFontColor('#FFFFFF');
  sheet.setFrozenRows(1);
}

function installDigestTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'weeklyDigest') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('weeklyDigest').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(8).create();
}

/* ------------------------------------------------------------------ access */

function who_() { return (Session.getActiveUser().getEmail() || '').toLowerCase(); }
function ownerEmail_() { return (Session.getEffectiveUser().getEmail() || '').toLowerCase(); }

function columnValues_(sheet, col) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, col, last - 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); }).filter(function (v) { return v; });
}

function editors_() {
  var list = columnValues_(settingsSheet_(), 1).map(function (e) { return e.toLowerCase(); });
  list.push(ownerEmail_());
  return list;
}

function isEditor_(email) { return !!email && editors_().indexOf(email) > -1; }

function requireEditor_() {
  var email = who_();
  if (!isEditor_(email)) throw new Error('Only editors can do that.');
  return email;
}

/* ------------------------------------------------------------------ sheets */

function dataSs_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('DATA_ID')); }
function msgSheet_() { return dataSs_().getSheetByName('Messaging'); }
function settingsSheet_() { return dataSs_().getSheetByName('Settings'); }
function sugSs_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SUGGEST_ID')); }
function sugSheet_() { return sugSs_().getSheetByName('Suggestions'); }

function parseJson_(v, fallback) {
  try { var x = JSON.parse(v); return x === null || x === undefined ? fallback : x; } catch (e) { return fallback; }
}
function strList_(v) { return String(v || '').split('\n').map(function (s) { return s.trim(); }).filter(function (s) { return s; }); }
function cap_(s) { s = String(s == null ? '' : s); return s.length > MAX_CELL ? s.slice(0, MAX_CELL) : s; }

function rowToCard_(r) {
  return {
    id: String(r[0]), concern: String(r[1]), aliases: strList_(r[2]), team: String(r[3] || ''), status: r[4] === 'draft' ? 'draft' : 'approved', fmt: 'html',
    summary: parseJson_(r[5], []), points: parseJson_(r[6], []), examples: parseJson_(r[7], []), resources: parseJson_(r[8], []),
    related: parseJson_(r[9], []), updated: String(r[10] || ''), updatedBy: String(r[11] || '')
  };
}

function cardToRow_(c, email) {
  return [c.id, c.concern, (c.aliases || []).join('\n'), c.team || '', c.status === 'draft' ? 'draft' : 'approved',
    cap_(JSON.stringify(c.summary || [])), cap_(JSON.stringify(c.points || [])), cap_(JSON.stringify(c.examples || [])),
    cap_(JSON.stringify(c.resources || [])), cap_(JSON.stringify(c.related || [])), c.updated || new Date().toISOString(), email || ''];
}

function readCards_() {
  var sh = msgSheet_(), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, MSG_HEADERS.length).getValues()
    .filter(function (r) { return String(r[0]).trim() && String(r[1]).trim(); }).map(rowToCard_);
}

function readTeams_() { return columnValues_(settingsSheet_(), 2); }

function bundle_(email, editor) {
  var cards = readCards_().filter(function (c) { return editor || c.status !== 'draft'; });
  return { email: email, isEditor: editor, items: cards, teams: readTeams_() };
}

/* ------------------------------------------------------------------ calls from the page */

function getBootstrap() {
  var email = who_();
  return bundle_(email, isEditor_(email));
}

function str_(v, max) { return String(v == null ? '' : v).slice(0, max); }
function strArr_(v, max, n) { return (Array.isArray(v) ? v : []).map(function (x) { return str_(x, max); }).filter(function (x) { return x.trim(); }).slice(0, n); }

function cleanCard_(c) {
  c = c || {};
  var concern = str_(c.concern, 300).trim();
  var summary = strArr_(c.summary, 4000, 30);
  if (!concern || !summary.length) throw new Error('Add the client concern and at least one Main Message.');
  return {
    id: str_(c.id, 40), concern: concern, aliases: strArr_(c.aliases, 300, 30), team: str_(c.team, 40).trim(), status: c.status === 'draft' ? 'draft' : 'approved',
    summary: summary, points: strArr_(c.points, 4000, 40),
    examples: (Array.isArray(c.examples) ? c.examples : []).map(function (x) { return { text: str_(x && x.text, 6000) }; }).filter(function (x) { return x.text.trim(); }).slice(0, 30),
    resources: (Array.isArray(c.resources) ? c.resources : []).map(function (r) { return { label: str_(r && r.label, 200), url: str_(r && r.url, 1000) }; })
      .filter(function (r) { return /^https?:\/\//i.test(r.url); }).slice(0, 20),
    related: strArr_(c.related, 40, 60)
  };
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return -1;
}

function saveCard(card) {
  var email = requireEditor_();
  var c = cleanCard_(card);
  return withLock_(function () {
    var sh = msgSheet_();
    var row = c.id ? findRow_(sh, c.id) : -1;
    if (row < 0) { c.id = 'c' + Utilities.getUuid().replace(/-/g, '').slice(0, 8); row = Math.max(sh.getLastRow(), 1) + 1; }
    c.updated = new Date().toISOString();
    sh.getRange(row, 1, 1, MSG_HEADERS.length).setNumberFormat('@').setValues([cardToRow_(c, email)]);
    return { id: c.id, bundle: bundle_(email, true) };
  });
}

function updateLinked(ids, payload) {
  var email = requireEditor_();
  payload = payload || {};
  var summary = strArr_(payload.summary, 4000, 30);
  if (!summary.length) throw new Error('Nothing to copy: add at least one Main Message first.');
  var points = strArr_(payload.points, 4000, 40);
  var examples = (Array.isArray(payload.examples) ? payload.examples : []).map(function (x) { return { text: str_(x && x.text, 6000) }; }).filter(function (x) { return x.text.trim(); }).slice(0, 30);
  var resources = (Array.isArray(payload.resources) ? payload.resources : []).map(function (r) { return { label: str_(r && r.label, 200), url: str_(r && r.url, 1000) }; })
    .filter(function (r) { return /^https?:\/\//i.test(r.url); }).slice(0, 20);
  return withLock_(function () {
    var sh = msgSheet_(), now = new Date().toISOString();
    strArr_(ids, 40, 60).forEach(function (id) {
      var row = findRow_(sh, id);
      if (row < 0) return;
      var cur = rowToCard_(sh.getRange(row, 1, 1, MSG_HEADERS.length).getValues()[0]);
      cur.summary = summary; cur.points = points; cur.examples = examples; cur.resources = resources; cur.updated = now;
      sh.getRange(row, 1, 1, MSG_HEADERS.length).setNumberFormat('@').setValues([cardToRow_(cur, email)]);
    });
    return bundle_(email, true);
  });
}

function deleteCard(id) {
  var email = requireEditor_();
  return withLock_(function () {
    var sh = msgSheet_(), row = findRow_(sh, str_(id, 40));
    if (row > 0) sh.deleteRow(row);
    return bundle_(email, true);
  });
}

function addTeam(name) {
  requireEditor_();
  name = str_(name, 40).trim();
  if (!name) throw new Error('Type a team name first.');
  return withLock_(function () {
    var sh = settingsSheet_(), teams = readTeams_();
    var exists = teams.some(function (t) { return t.toLowerCase() === name.toLowerCase(); });
    if (!exists) {
      var last = 1; var vals = sh.getRange(1, 2, Math.max(sh.getLastRow(), 1), 1).getValues();
      for (var i = 0; i < vals.length; i++) if (String(vals[i][0]).trim()) last = i + 1;
      sh.getRange(last + 1, 2).setNumberFormat('@').setValue(name);
    }
    return readTeams_();
  });
}

function submitSuggestion(s) {
  var email = who_();
  if (!email) throw new Error('Sign in with your company Google account to send a suggestion.');
  s = s || {};
  var change = str_(s.change, 4000).trim(), card = str_(s.card, 300).trim();
  if (!change || !card) throw new Error('Add the client concern and your suggestion.');
  var type = s.type === 'Change to a card' ? 'Change to a card' : 'New concern';
  return withLock_(function () {
    var sh = sugSheet_(), last = sh.getLastRow();
    var today = new Date().toISOString().slice(0, 10), mine = 0;
    if (last > 1) sh.getRange(2, 2, last - 1, 2).getValues().forEach(function (r) { if (String(r[0]).slice(0, 10) === today && String(r[1]).toLowerCase() === email) mine++; });
    if (mine >= 25) throw new Error('That is the daily limit of suggestions. Please try again tomorrow.');
    var id = 's' + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    var row = Math.max(last, 1) + 1;
    sh.getRange(row, 1, 1, SUG_HEADERS.length).setNumberFormat('@').setValues([[id, new Date().toISOString(), email, type, card, str_(s.cardId, 40), change, str_(s.why, 2000).trim(), 'New', '', '', '']]);
    return { ok: true };
  });
}

/* ------------------------------------------------------------------ Friday digest */

function esc_(t) { return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>'); }

function weeklyDigest() {
  var sh = sugSheet_(), last = sh.getLastRow();
  if (last < 2) return;
  var rows = sh.getRange(2, 1, last - 1, SUG_HEADERS.length).getValues();
  var pending = [];
  rows.forEach(function (r, i) { if (String(r[0]).trim() && !String(r[11]).trim()) pending.push({ row: i + 2, v: r }); });
  if (!pending.length) return;

  var to = columnValues_(settingsSheet_(), 3).join(',') || ownerEmail_();
  var base = sugSs_().getUrl(), gid = sh.getSheetId();
  var n = pending.length;
  var html = '<div style="font-family:Arial,sans-serif;color:#222;max-width:640px">' +
    '<h2 style="color:#142034;margin:0 0 8px">' + n + (n === 1 ? ' new suggestion' : ' new suggestions') + ' for the AI Messaging Guide</h2>' +
    '<p style="color:#566470;margin:0 0 16px">Here is what came in since the last digest. Open the sheet to set a status, add a reviewer or @mention someone.</p>';
  var text = n + (n === 1 ? ' new suggestion' : ' new suggestions') + ' for the AI Messaging Guide\n\n';
  pending.forEach(function (p) {
    var v = p.v, link = base + '#gid=' + gid + '&range=A' + p.row;
    html += '<div style="border:1px solid #D2DCEE;border-radius:8px;padding:12px 16px;margin:0 0 12px">' +
      '<div style="font-size:12px;font-weight:bold;letter-spacing:.5px;text-transform:uppercase;color:#116FDA">' + esc_(v[3]) + '</div>' +
      '<div style="font-size:16px;font-weight:bold;margin:4px 0">' + esc_(v[4]) + '</div>' +
      '<div style="margin:8px 0">' + esc_(v[6]) + '</div>' +
      (v[7] ? '<div style="color:#566470;margin:8px 0"><b>Why:</b> ' + esc_(v[7]) + '</div>' : '') +
      '<div style="font-size:13px;color:#566470">From ' + esc_(v[2]) + ' on ' + esc_(String(v[1]).slice(0, 10)) + ' &middot; <a href="' + link + '">Open this row</a></div></div>';
    text += '[' + v[3] + '] ' + v[4] + '\n' + v[6] + '\n' + (v[7] ? 'Why: ' + v[7] + '\n' : '') + 'From ' + v[2] + ' on ' + String(v[1]).slice(0, 10) + '\n' + link + '\n\n';
  });
  html += '<p><a href="' + base + '#gid=' + gid + '" style="background:#207DE9;color:#fff;text-decoration:none;padding:10px 24px;border-radius:9999px;font-weight:bold;display:inline-block">Open the suggestions sheet</a></p></div>';

  MailApp.sendEmail({ to: to, subject: 'AI Messaging Guide: ' + n + (n === 1 ? ' new suggestion' : ' new suggestions') + ' this week', body: text, htmlBody: html, name: 'AI Messaging Guide' });
  var stamp = new Date().toISOString();
  pending.forEach(function (p) { sh.getRange(p.row, 12).setNumberFormat('@').setValue(stamp); });
}

/** Run this by hand to send the digest right now (for testing). */
function sendDigestNow() { weeklyDigest(); }


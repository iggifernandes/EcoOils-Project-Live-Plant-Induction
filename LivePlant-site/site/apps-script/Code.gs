// CODE.GS VERSION 1.0 - 2026-12-07 (Live Plant Safe Entry receiver: register, badge verification, review sign-offs)
/**
 * Live Plant Safe Entry - receiver
 * Run this script under iggifernandes@gmail.com.
 *
 * What it does
 *  1) POST action=complete : adds a row to 'Completions', saves the worker photo to Drive (month folder), emails a copy to NOTIFY_EMAIL,
 *                            and (optional) forwards the same record to a Power Automate flow so it also lands in Excel / SharePoint.
 *  2) POST action=attempt  : adds a row to 'Attempts' (failed attempts).
 *  3) POST action=review   : adds a row to 'Reviews' (Planner / HSSE Specialist sign-offs) and emails NOTIFY_EMAIL.
 *  4) GET  ?action=verify&v=<badgeId>&c=<code> : returns {ok,name,company,date} so the badge QR can be checked.
 *  5) emailWeeklyCsv() : emails the Completions sheet as a CSV (Excel opens it) to NOTIFY_EMAIL. Add a weekly time trigger for it.
 *
 * Set up once: run setup() from the editor (creates the Sheet + Drive folder), then Deploy > New deployment > Web app
 *  (Execute as: Me, Who has access: Anyone). Paste the web-app URL into APPS_SCRIPT_URL in index.html.
 */
// The work email is NOT stored in this file (the repo is public). In the Apps Script editor: Project Settings > Script properties > add NOTIFY_EMAIL = your work email.
var NOTIFY_EMAIL = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL') || '';
var POWER_AUTOMATE_URL = '';        // optional: HTTP-trigger URL of a Power Automate flow (needs a Power Automate licence on the work account)
var SEND_EMAIL_PER_COMPLETION = true;
var SHEET_NAME = 'Live Plant Induction Register';
var ROOT_FOLDER = 'Live Plant Induction';

var HEAD_COMPLETE = ['Timestamp','Badge ID','Verify code','Name','Company','ID last 4','Phone','Phone code needs HSSE confirmation','Language','Score','Total','Percent','Attempt','App version','Photo link'];
var HEAD_ATTEMPT = ['Timestamp','Name','Company','ID last 4','Phone','Language','Score','Total','Percent','Attempt','App version'];
var HEAD_REVIEW = ['Timestamp','Role','Name','Decision','Comments','App version'];

function props_() { return PropertiesService.getScriptProperties(); }

function ss_() {
  var id = props_().getProperty('SS_ID');
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.create(SHEET_NAME);
  props_().setProperty('SS_ID', ss.getId());
  var a = ss.getSheets()[0]; a.setName('Completions'); a.appendRow(HEAD_COMPLETE);
  ss.insertSheet('Attempts').appendRow(HEAD_ATTEMPT);
  ss.insertSheet('Reviews').appendRow(HEAD_REVIEW);
  ['Completions','Attempts','Reviews'].forEach(function (n) { ss.getSheetByName(n).setFrozenRows(1); });
  return ss;
}

function setup() {
  var ss = ss_();
  rootFolder_();
  Logger.log('Register sheet: ' + ss.getUrl());
}

function rootFolder_() {
  var id = props_().getProperty('ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder(ROOT_FOLDER);
  props_().setProperty('ROOT_ID', f.getId());
  return f;
}

function monthFolder_() {
  var root = rootFolder_();
  var name = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');
  var it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    var ss = ss_();
    if (d.action === 'complete') return json_(complete_(ss, d));
    if (d.action === 'attempt') {
      ss.getSheetByName('Attempts').appendRow([new Date(), d.name, d.company, d.id4, "'" + d.phone, d.lang, d.score, d.total, d.pct, d.attempt, d.version]);
      return json_({ ok: true });
    }
    if (d.action === 'review') {
      ss.getSheetByName('Reviews').appendRow([new Date(), d.role, d.name, d.decision, d.comments, d.version]);
      if (NOTIFY_EMAIL) MailApp.sendEmail(NOTIFY_EMAIL, 'Live Plant Safe Entry review: ' + d.role + ' - ' + d.decision,
        d.name + ' (' + d.role + ') signed off version ' + d.version + '\nDecision: ' + d.decision + '\nComments: ' + (d.comments || '-'));
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function complete_(ss, d) {
  var link = '';
  if (d.photo && d.photo.indexOf('base64,') > -1) {
    var bytes = Utilities.base64Decode(d.photo.split('base64,')[1]);
    var safe = String(d.name || 'worker').replace(/[^A-Za-z0-9 ]/g, '').trim().replace(/ +/g, '_');
    var file = monthFolder_().createFile(Utilities.newBlob(bytes, 'image/jpeg', d.badgeId + '_' + safe + '.jpg'));
    link = file.getUrl();
  }
  ss.getSheetByName('Completions').appendRow([new Date(), d.badgeId, d.verify, d.name, d.company, d.id4, "'" + d.phone, d.codeOther ? 'YES' : '', d.lang, d.score, d.total, d.pct, d.attempt, d.version, link]);
  var rec = { badgeId: d.badgeId, name: d.name, company: d.company, id4: d.id4, phone: d.phone, score: d.score, total: d.total, pct: d.pct, ts: d.ts, photoLink: link };
  if (POWER_AUTOMATE_URL) {
    try { UrlFetchApp.fetch(POWER_AUTOMATE_URL, { method: 'post', contentType: 'application/json', payload: JSON.stringify(rec), muteHttpExceptions: true }); } catch (e) {}
  }
  if (SEND_EMAIL_PER_COMPLETION && NOTIFY_EMAIL) {
    MailApp.sendEmail(NOTIFY_EMAIL, 'Live Plant induction completed: ' + d.name + ' (' + d.company + ')',
      'Badge ' + d.badgeId + '\nName: ' + d.name + '\nCompany: ' + d.company + '\nID last 4: ' + d.id4 + '\nPhone: ' + d.phone +
      (d.codeOther ? ' (country code needs HSSE confirmation)' : '') + '\nScore: ' + d.score + '/' + d.total + ' (' + d.pct + '%)\nPhoto: ' + link);
  }
  return { ok: true };
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'verify') {
    var sh = ss_().getSheetByName('Completions'), rows = sh.getDataRange().getValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][1]) === p.v && String(rows[i][2]) === p.c) {
        return json_({ ok: true, name: rows[i][3], company: rows[i][4], date: Utilities.formatDate(new Date(rows[i][0]), 'Asia/Jakarta', 'dd MMM yyyy') });
      }
    }
    return json_({ ok: false });
  }
  return json_({ ok: true, app: 'Live Plant Safe Entry receiver', version: '1.0' });
}

/** Weekly copy for the Microsoft / work-account side: a CSV that opens straight in Excel. */
function emailWeeklyCsv() {
  if (!NOTIFY_EMAIL) return;
  var rows = ss_().getSheetByName('Completions').getDataRange().getValues();
  var csv = rows.map(function (r) { return r.map(function (c) { return '"' + String(c).replace(/"/g, '""') + '"'; }).join(','); }).join('\n');
  MailApp.sendEmail({ to: NOTIFY_EMAIL, subject: 'Live Plant induction register (CSV)', body: 'Attached: all Live Plant induction completions to date.',
    attachments: [Utilities.newBlob(csv, 'text/csv', 'Live-Plant-Induction-Register.csv')] });
}

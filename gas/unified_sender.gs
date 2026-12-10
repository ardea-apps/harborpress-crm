// ============================================================
// Unified Email & Newsletter Sender
// Google Apps Script — Mailtrap REST API transport
// v1.2 — Added Schedule Send (settings frozen at scheduling time)
// ============================================================
//
// ── CONTACTS TAB STRUCTURE ───────────────────────────────────
//   See the shared C{} column map defined in crm.gs.
//
// ── CONFIG TAB ───────────────────────────────────────────────
//   A/B columns — key/value settings. See CONFIG_SETUP.md for
//   the full list of keys this system reads.
//
//   D/E columns — group name / checkbox (email mode only).
//   This same column also defines the org's group taxonomy,
//   read directly by crm.gs — one list, no duplication.
//
// ── MERGE TAGS ───────────────────────────────────────────────
//   {{PREFIX}}           → contact prefix
//   {{FIRST_NAME}}       → contact first name
//   {{LAST_NAME}}        → contact last name
//   {{COMPANY}}          → contact company
//   {{UNSUBSCRIBE_URL}}  → unsubscribe link (newsletter only)
//
// ── MENU ─────────────────────────────────────────────────────
//   Sender > Dry Run / Test Send / Send
//   Sender > Schedule Send / Show Schedule / Cancel Scheduled Send
//
// NOTE: doesn't redeclare the Contacts column map — this file
// refers to C.xxx (from crm.gs) only inside function bodies,
// never as a top-level constant, since GAS file load order
// across a project isn't guaranteed and top-level cross-file
// const references would be fragile.
// ============================================================

const MAILTRAP_URL = 'https://send.api.mailtrap.io/api/send';

// Config can override this with 'Mailtrap API URL' — e.g. a sandbox
// endpoint like https://sandbox.api.mailtrap.io/api/send/<inbox_id>,
// which includes an inbox-specific ID and isn't just a hostname swap.
function getMailtrapUrl(config) {
  const override = (config['Mailtrap API URL'] || '').toString().trim();
  return override || MAILTRAP_URL;
}

// ============================================================
// CUSTOM MENU
// ============================================================
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  ui.createMenu('SENDER')
    .addItem('Dry Run',   'dryRun')
    .addItem('Test Send', 'testSend')
    .addSeparator()
    .addItem('Send',      'send')
    .addSeparator()
    .addItem('Schedule Send',         'scheduleSend')
    .addItem('Show Schedule',         'showSchedule')
    .addItem('Cancel Scheduled Send', 'cancelSchedule')
    .addToUi();

  ui.createMenu('CRM')
    .addItem('Setup: Link This Sheet', 'linkSheetId')
    .addSeparator()
    .addItem('Open CRM',       'openCRM')
    .addItem('Generate Hash',  'generateHash')
    .addSeparator()
    .addItem('Sync Donors Now',           'syncDonors')
    .addItem('Create Daily Sync Trigger', 'createDailyTrigger')
    .addSeparator()
    .addItem('Find Duplicates',             'findDuplicates')
    .addItem('Confirm Delete Duplicates',   'confirmDeleteDuplicates')
    .addToUi();
}

function openCRM() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const config = getConfig(ss);
  const url    = config['CRM Web App URL'];
  if (!url) {
    SpreadsheetApp.getUi().alert('CRM Web App URL not set in Config tab. Deploy the web app first, then paste its URL into Config.');
    return;
  }
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:24px;text-align:center;">' +
    '<p style="margin-bottom:16px;color:#333;">Click below to open the CRM in a new tab:</p>' +
    '<a href="' + url + '" target="_blank" ' +
    'style="display:inline-block;padding:11px 22px;background:#0a2d6e;color:#fff;' +
    'text-decoration:none;border-radius:6px;font-weight:600;">Open CRM</a>' +
    '</div>'
  ).setWidth(320).setHeight(140);
  SpreadsheetApp.getUi().showModalDialog(html, 'Open CRM');
}

// ============================================================
// CONFIG READER — shared by crm.gs, unified_sender.gs, givebutter_sync.gs
// ============================================================
function getConfig(ss) {
  const sheet = ss.getSheetByName('Config');
  if (!sheet) throw new Error('"Config" tab not found.');
  const data   = sheet.getDataRange().getValues();
  const config = {};
  for (let i = 0; i < data.length; i++) {
    const key = (data[i][0] || '').toString().trim();
    const val = (data[i][1] || '').toString().trim();
    if (key) config[key] = val;
  }
  return config;
}

// ============================================================
// GROUP READER — reads checked groups from Config cols D/E
// ============================================================
function getSelectedGroups(ss) {
  const sheet = ss.getSheetByName('Config');
  if (!sheet) throw new Error('"Config" tab not found.');
  const data   = sheet.getDataRange().getValues();
  const groups = [];
  for (let i = 1; i < data.length; i++) {
    const groupName = (data[i][3] || '').toString().trim();
    const checked   = data[i][4];
    if (groupName && checked === true) groups.push(groupName);
  }
  return groups;
}

// ============================================================
// DRIVE HTML READER
// ============================================================
function getHtmlFromDrive(folderId, fileName) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    const files  = folder.getFilesByName(fileName);
    if (files.hasNext()) {
      return files.next().getBlob().getDataAsString('UTF-8');
    }
  } catch (err) {
    Logger.log('Drive error: ' + err.message);
  }
  return null;
}

// ============================================================
// MAILTRAP TRANSPORT
// ============================================================
function sendViaMailtrap(apiUrl, apiKey, fromEmail, toEmail, toName, fromName, subject, htmlBody, unsubscribeUrl) {
  const payload = {
    from:    { email: fromEmail, name: fromName },
    to:      [{ email: toEmail, name: toName }],
    subject: subject,
    html:    htmlBody
  };

  if (unsubscribeUrl) {
    payload.headers = {
      'List-Unsubscribe':      '<' + unsubscribeUrl + '>',
      'List-Unsubscribe-Post': 'List-Unsubscribe=One-Click'
    };
  }

  const options = {
    method:             'post',
    contentType:        'application/json',
    headers:            { Authorization: 'Bearer ' + apiKey },
    payload:            JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(apiUrl, options);
  const code     = response.getResponseCode();
  const body     = response.getContentText();

  if (code === 429) throw new Error('RATE_LIMIT');
  if (code !== 200) throw new Error('Mailtrap error ' + code + ': ' + body);
  return true;
}

// ============================================================
// RECIPIENT FILTER
// ============================================================
function getRecipients(ss, config, mode, issue, selectedGroups) {
  const sheet = ss.getSheetByName('Contacts');
  if (!sheet) throw new Error('"Contacts" tab not found.');
  const data  = sheet.getDataRange().getValues();

  const recipients = [];

  for (let i = 1; i < data.length; i++) {
    const row       = data[i];
    const email     = (row[C.email]     || '').toString().trim();
    const prefix    = (row[C.prefix]    || '').toString().trim();
    const firstName = (row[C.firstName] || 'Friend').toString().trim();
    const lastName  = (row[C.lastName]  || '').toString().trim();
    const company   = (row[C.company]   || '').toString().trim();
    const status    = (row[C.status]    || '').toString().trim().toLowerCase();
    const lastIssue = (row[C.lastIssue] || '').toString().trim();
    const groupCell = (row[C.group]     || '').toString();

    if (!email) continue;

    if (mode === 'newsletter') {
      if (status !== 'subscribed') continue;
      if (issue && lastIssue === issue) continue;
      recipients.push({ rowIndex: i, email, prefix, firstName, lastName, company });

    } else {
      if (selectedGroups.length === 0) continue;
      const contactGroups = groupCell.split(',').map(g => g.trim());
      const match = selectedGroups.some(sg => contactGroups.includes(sg));
      if (!match) continue;
      recipients.push({ rowIndex: i, email, prefix, firstName, lastName, company });
    }
  }

  return recipients;
}

// ============================================================
// MERGE TAG REPLACEMENT
// ============================================================
function applyMergeTags(html, r, unsubUrl) {
  return html
    .replace(/{{PREFIX}}/g,          r.prefix)
    .replace(/{{FIRST_NAME}}/g,      r.firstName)
    .replace(/{{LAST_NAME}}/g,       r.lastName)
    .replace(/{{COMPANY}}/g,         r.company)
    .replace(/{{UNSUBSCRIBE_URL}}/g, unsubUrl || '');
}

// ============================================================
// DRY RUN
// ============================================================
function dryRun() {
  const ss       = SpreadsheetApp.getActiveSpreadsheet();
  const config   = getConfig(ss);
  const mode     = (config['Mode'] || 'newsletter').toLowerCase().trim();
  const issue    = config['Newsletter Issue'];
  const selectedGroups = mode === 'email' ? getSelectedGroups(ss) : [];

  const html = getHtmlFromDrive(config['Drive Folder ID'], config['HTML File']);

  Logger.log('=== DRY RUN ===');
  Logger.log('Mode:         ' + mode);
  Logger.log('API URL:      ' + getMailtrapUrl(config));
  Logger.log('Subject:      ' + config['Subject']);
  Logger.log('HTML File:    ' + config['HTML File']);
  Logger.log('API Key set:  ' + (config['Mailtrap API Key'] ? 'YES' : 'NO'));
  Logger.log('HTML found:   ' + (html ? 'YES (' + html.length + ' chars)' : 'NO'));
  if (mode === 'newsletter') Logger.log('Issue:        ' + (issue || '(not set)'));
  if (mode === 'email')      Logger.log('Groups:       ' + (selectedGroups.length ? selectedGroups.join(', ') : '(none checked)'));

  const recipients = getRecipients(ss, config, mode, issue, selectedGroups);
  Logger.log('Recipients:   ' + recipients.length);
  recipients.forEach((r, idx) => {
    Logger.log('  [' + (idx + 1) + '] ' + r.email + ' — ' + r.prefix + ' ' + r.firstName + ' ' + r.lastName);
  });
  Logger.log('=== END DRY RUN ===');
  SpreadsheetApp.getUi().alert('Dry Run complete — ' + recipients.length + ' recipient(s) found.\nCheck Logs (View → Logs) for details.');
}

// ============================================================
// TEST SEND
// ============================================================
function testSend() {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const config    = getConfig(ss);
  const mode      = (config['Mode'] || 'newsletter').toLowerCase().trim();
  const apiKey    = config['Mailtrap API Key'];
  const apiUrl    = getMailtrapUrl(config);
  const fromName  = config['Sender Name'] || config['Org Name'] || 'Newsletter';
  const fromEmail = config['From Email'];
  const unsubBase = config['Unsubscribe Base URL'];

  if (!apiKey)    throw new Error('Mailtrap API Key missing from Config tab.');
  if (!fromEmail) throw new Error('From Email missing from Config tab.');

  const html = getHtmlFromDrive(config['Drive Folder ID'], config['HTML File']);
  if (!html)  throw new Error('HTML file not found in Drive. Check filename: ' + config['HTML File']);

  const testAddresses = [
    config['Test Email 1'],
    config['Test Email 2'],
    config['Test Email 3']
  ].filter(e => e && e.length > 0);

  if (testAddresses.length === 0) throw new Error('No test email addresses in Config tab.');

  for (const email of testAddresses) {
    const r = { prefix: '', firstName: email.split('@')[0], lastName: '', company: '' };
    const unsubUrl = (mode === 'newsletter' && unsubBase)
      ? unsubBase + '?email=' + encodeURIComponent(email)
      : null;

    sendViaMailtrap(apiUrl, apiKey, fromEmail, email, r.firstName, fromName, '[TEST] ' + config['Subject'], applyMergeTags(html, r, unsubUrl), unsubUrl);
    Logger.log('Test sent to: ' + email);
    Utilities.sleep(300);
  }

  SpreadsheetApp.getUi().alert('Test send complete — ' + testAddresses.length + ' email(s) sent.');
}

// ============================================================
// SEND
// ============================================================
function send() {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const config    = getConfig(ss);
  const mode      = (config['Mode'] || 'newsletter').toLowerCase().trim();
  const apiKey    = config['Mailtrap API Key'];
  const apiUrl    = getMailtrapUrl(config);
  const fromName  = config['Sender Name'] || config['Org Name'] || 'Newsletter';
  const fromEmail = config['From Email'];
  const unsubBase = config['Unsubscribe Base URL'];
  const issue     = config['Newsletter Issue'];
  const selectedGroups = mode === 'email' ? getSelectedGroups(ss) : [];

  if (!apiKey)    throw new Error('Mailtrap API Key missing from Config tab.');
  if (!fromEmail) throw new Error('From Email missing from Config tab.');
  if (mode === 'newsletter' && !issue) throw new Error('Newsletter Issue missing from Config tab.');
  if (mode === 'email' && selectedGroups.length === 0) {
    SpreadsheetApp.getUi().alert('No groups selected.\nCheck at least one group in Config columns D/E before sending.');
    return;
  }

  const html = getHtmlFromDrive(config['Drive Folder ID'], config['HTML File']);
  if (!html) throw new Error('HTML file not found in Drive. Check filename: ' + config['HTML File']);

  const recipients = getRecipients(ss, config, mode, issue, selectedGroups);
  if (recipients.length === 0) {
    SpreadsheetApp.getUi().alert('No recipients found.\nCheck Mode, Status, and group checkboxes in Config.');
    return;
  }

  const contactSheet = ss.getSheetByName('Contacts');
  let sent = 0, failed = 0;

  for (const r of recipients) {
    const unsubUrl = (mode === 'newsletter' && unsubBase)
      ? unsubBase + '?email=' + encodeURIComponent(r.email)
      : null;

    try {
      sendViaMailtrap(
        apiUrl,
        apiKey,
        fromEmail,
        r.email,
        (r.firstName + ' ' + r.lastName).trim(),
        fromName,
        config['Subject'],
        applyMergeTags(html, r, unsubUrl),
        unsubUrl
      );

      const sheetRow = r.rowIndex + 1;
      const now      = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
      if (mode === 'newsletter') {
        contactSheet.getRange(sheetRow, C.lastIssue + 1).setValue(issue);
      }
      contactSheet.getRange(sheetRow, C.lastSent + 1).setValue(now);

      sent++;
      Logger.log('Sent [' + sent + ']: ' + r.email);

    } catch (err) {
      if (err.message === 'RATE_LIMIT') {
        const msg = '⚠️ Mailtrap rate limit reached.\n\n'
          + 'Sent this run: ' + sent + '\n'
          + 'Remaining: ' + (recipients.length - sent - failed) + '\n\n'
          + 'Wait one hour, then run Send again.';
        SpreadsheetApp.getUi().alert('Rate Limit Reached', msg, SpreadsheetApp.getUi().ButtonSet.OK);
        return;
      }
      Logger.log('FAILED: ' + r.email + ' — ' + err.message);
      failed++;
    }

    Utilities.sleep(300);
  }

  const summary = '✅ Send complete.\n\nSent: ' + sent + '\nFailed: ' + failed;
  Logger.log(summary);
  SpreadsheetApp.getUi().alert(summary);
}

// ============================================================
// SCHEDULED SEND (v1.2)
// ------------------------------------------------------------
// SENDER > Schedule Send         freezes the current Config settings
//                                and creates a one-time trigger.
// SENDER > Show Schedule         shows what is pending.
// SENDER > Cancel Scheduled Send removes it.
//
// At the chosen time runScheduledSend() sends with no pop-ups, in
// runs of up to 5 minutes (Apps Script stops a run at 6 minutes).
// If a run ends early (time or Mailtrap rate limit) a follow-up
// trigger continues; contacts already sent are skipped.
// A summary is emailed to Test Email 1 and a row is added to the
// 'Send Log' tab.
//
// Frozen at scheduling time: Mode, Subject, Drive Folder ID,
// HTML File name, Newsletter Issue, checked groups, Sender Name.
// Read at send time: the HTML file content, the Mailtrap API Key,
// and each contact's Status/Group (so unsubscribes are honoured).
//
// Timing: Google runs time triggers within roughly 15 minutes of
// the requested time, not on the exact minute.
// ============================================================

const SCHED_PROP              = 'SCHEDULED_SEND';
const SCHED_MAX_RUN_MS        = 5 * 60 * 1000;
const SCHED_CONTINUE_MS       = 60 * 1000;
const SCHED_RATE_WAIT_MS      = 65 * 60 * 1000;
const SCHED_MAX_CONTINUATIONS = 12;
const SCHED_LOG_TAB           = 'Send Log';
const SCHED_TS_FORMAT         = 'yyyy-MM-dd HH:mm:ss';

function schedGetSS_() {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) { /* fall through */ }
  return openSS();
}

function schedLoad_() {
  const raw = PropertiesService.getScriptProperties().getProperty(SCHED_PROP);
  return raw ? JSON.parse(raw) : null;
}

function schedSave_(state) {
  PropertiesService.getScriptProperties().setProperty(SCHED_PROP, JSON.stringify(state));
}

function schedClear_() {
  PropertiesService.getScriptProperties().deleteProperty(SCHED_PROP);
}

function schedDeleteTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runScheduledSend') ScriptApp.deleteTrigger(t);
  });
}

function schedCreateTrigger_(delayMs) {
  return ScriptApp.newTrigger('runScheduledSend').timeBased().after(delayMs).create();
}

function schedDescribe_(state) {
  return 'Status: ' + state.status
    + '\nSend at: ' + state.when + ' (' + Session.getScriptTimeZone() + ')'
    + '\nMode: ' + state.mode
    + '\nSubject: ' + state.subject
    + '\nHTML file: ' + state.htmlFile
    + (state.mode === 'newsletter'
        ? '\nIssue: ' + state.issue
        : '\nGroups: ' + state.groups.join(', '))
    + '\nSent so far: ' + state.sent + '   Failed: ' + state.failed
    + (state.continuations ? '\nFollow-up runs used: ' + state.continuations : '');
}

// ------------------------------------------------------------
// MENU: Schedule Send
// Opens a dialog (so the dates can be shown in bold). Step 1 asks for the
// time, step 2 shows the review, then the trigger is created.
// ------------------------------------------------------------
function schedEsc_(x) {
  return String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// Earliest allowed time shown in the dialog: now + 5 minutes, rounded up to the minute.
function schedEarliestMs_() {
  return Math.ceil((Date.now() + 5 * 60 * 1000) / 60000) * 60000;
}

// Checks everything the normal Send checks. Returns {error} or the data needed.
function schedCollect_() {
  const ss = schedGetSS_();

  if (schedLoad_()) {
    return { error: 'A send is already scheduled.\n\nUse SENDER > Show Schedule to see it, or SENDER > Cancel Scheduled Send first.' };
  }

  const config         = getConfig(ss);
  const mode           = (config['Mode'] || 'newsletter').toLowerCase().trim();
  const issue          = config['Newsletter Issue'];
  const subject        = config['Subject'];
  const selectedGroups = mode === 'email' ? getSelectedGroups(ss) : [];

  if (!config['Mailtrap API Key']) return { error: 'Mailtrap API Key missing from Config tab.' };
  if (!config['From Email'])       return { error: 'From Email missing from Config tab.' };
  if (!subject)                    return { error: 'Subject missing from Config tab.' };
  if (mode === 'newsletter' && !issue) return { error: 'Newsletter Issue missing from Config tab.' };
  if (mode === 'email' && selectedGroups.length === 0) {
    return { error: 'No groups selected.\nCheck at least one group in Config columns D/E first.' };
  }

  const html = getHtmlFromDrive(config['Drive Folder ID'], config['HTML File']);
  if (!html) return { error: 'HTML file not found in Drive. Check filename: ' + config['HTML File'] };

  const recipients = getRecipients(ss, config, mode, issue, selectedGroups);
  if (recipients.length === 0) {
    return { error: 'No recipients found.\nCheck Mode, Status, and group checkboxes in Config.' };
  }

  return {
    mode:       mode,
    issue:      issue || '',
    subject:    subject,
    groups:     selectedGroups,
    folderId:   config['Drive Folder ID'],
    htmlFile:   config['HTML File'],
    senderName: config['Sender Name'] || config['Org Name'] || 'Newsletter',
    count:      recipients.length
  };
}

// Reads "yyyy-MM-dd HH:mm" in the script time zone. Throws a friendly Error.
function schedParseWhen_(typed, minLeadMs) {
  const tz      = Session.getScriptTimeZone();
  const example = Utilities.formatDate(new Date(Date.now() + 24 * 3600 * 1000), tz, 'yyyy-MM-dd') + ' 08:00';
  const text    = String(typed || '').trim();

  if (!/^\d{4}-\d{2}-\d{2} \d{1,2}:\d{2}$/.test(text)) {
    throw new Error('Could not read that time. Use yyyy-MM-dd HH:mm, for example ' + example);
  }
  let when;
  try {
    when = Utilities.parseDate(text, tz, 'yyyy-MM-dd HH:mm');
  } catch (e) {
    throw new Error('Could not read that time. Use yyyy-MM-dd HH:mm, for example ' + example);
  }
  if (when.getTime() < Date.now() + minLeadMs) {
    const earliest = Utilities.formatDate(new Date(schedEarliestMs_()), tz, 'yyyy-MM-dd HH:mm');
    throw new Error('That time is too soon. Choose ' + earliest + ' or later.');
  }
  return { when: when, whenText: Utilities.formatDate(when, tz, 'yyyy-MM-dd HH:mm') };
}

function scheduleSend() {
  const ui = SpreadsheetApp.getUi();
  const c  = schedCollect_();
  if (c.error) { ui.alert(c.error); return; }

  const tz           = Session.getScriptTimeZone();
  const nowText      = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const earliestText = Utilities.formatDate(new Date(schedEarliestMs_()), tz, 'yyyy-MM-dd HH:mm');
  const example      = Utilities.formatDate(new Date(Date.now() + 24 * 3600 * 1000), tz, 'yyyy-MM-dd') + ' 08:00';
  const e            = schedEsc_;

  const html = ''
    + '<div style="font-family:Arial,sans-serif;font-size:14px;color:#222;">'
    + '<div id="step1">'
    +   '<p style="margin:0 0 10px;"><b>' + e(c.mode) + '</b> &middot; ' + e(c.subject) + '<br>'
    +   'File: ' + e(c.htmlFile) + '<br>'
    +   (c.mode === 'newsletter' ? 'Issue: ' + e(c.issue) : 'Groups: ' + e(c.groups.join(', '))) + '<br>'
    +   'Recipients right now: <b>' + c.count + '</b></p>'
    +   '<p style="margin:0 0 4px;">Current time: <b>' + e(nowText) + '</b> (' + e(tz) + ')</p>'
    +   '<p style="margin:0 0 10px;">Earliest allowed: <b>' + e(earliestText) + '</b> (5 minutes from now)</p>'
    +   '<p style="margin:0 0 4px;">Send at (<b>yyyy-MM-dd HH:mm</b>):</p>'
    +   '<input id="when" type="text" value="' + e(example) + '" style="width:230px;padding:6px;font-size:15px;font-weight:bold;" onkeydown="if(event.key===\'Enter\')review()">'
    +   '<p style="margin:6px 0 0;color:#666;font-size:12px;">Example: <b>' + e(example) + '</b></p>'
    +   '<div id="err" style="display:none;margin-top:10px;padding:8px;background:#fde8e8;color:#9b1c1c;border-radius:4px;"></div>'
    +   '<div style="margin-top:14px;"><button id="go" onclick="review()" style="padding:7px 16px;font-size:14px;">Review</button> '
    +   '<button onclick="google.script.host.close()" style="padding:7px 16px;font-size:14px;">Cancel</button></div>'
    + '</div>'
    + '<div id="step2" style="display:none;">'
    +   '<p style="margin:0 0 6px;">The send will start at:</p>'
    +   '<p style="margin:0 0 12px;font-size:20px;"><b id="whenText"></b> <span style="font-size:13px;">(' + e(tz) + ')</span></p>'
    +   '<p style="margin:0 0 6px;"><b>' + e(c.mode) + '</b> &middot; ' + e(c.subject) + '<br>'
    +   (c.mode === 'newsletter' ? 'Issue: ' + e(c.issue) : 'Groups: ' + e(c.groups.join(', '))) + '<br>'
    +   'Recipients right now: <b>' + c.count + '</b></p>'
    +   '<p style="margin:0 0 10px;color:#444;font-size:12px;">These settings are frozen now: later edits to the Config tab will not change this send. '
    +   'The HTML file is read from Drive at send time, so do not edit, rename or delete it. Google may start it up to about 15 minutes after the time shown.</p>'
    +   '<div id="err2" style="display:none;margin-bottom:10px;padding:8px;background:#fde8e8;color:#9b1c1c;border-radius:4px;"></div>'
    +   '<button id="ok" onclick="confirmIt()" style="padding:7px 16px;font-size:14px;">Confirm and schedule</button> '
    +   '<button onclick="back()" style="padding:7px 16px;font-size:14px;">Back</button>'
    + '</div>'
    + '<div id="done" style="display:none;">'
    +   '<p style="font-size:16px;"><b>Scheduled</b> for <b id="doneWhen"></b>.</p>'
    +   '<p style="color:#444;">A summary will be emailed to Test Email 1 when it finishes.</p>'
    +   '<button onclick="google.script.host.close()" style="padding:7px 16px;font-size:14px;">Close</button>'
    + '</div>'
    + '</div>'
    + '<script>'
    + 'function $(id){return document.getElementById(id);}'
    + 'function fail(id,m){var x=$(id);x.textContent=(m&&m.message)?m.message:m;x.style.display="block";$("go").disabled=false;$("ok").disabled=false;}'
    + 'function review(){$("err").style.display="none";$("go").disabled=true;'
    + 'google.script.run.withSuccessHandler(function(r){$("go").disabled=false;if(!r.ok){fail("err",r.error);return;}'
    + '$("whenText").textContent=r.whenText;$("step1").style.display="none";$("step2").style.display="block";})'
    + '.withFailureHandler(function(m){fail("err",m);}).schedPreviewFromDialog($("when").value);}'
    + 'function back(){$("err2").style.display="none";$("step2").style.display="none";$("step1").style.display="block";}'
    + 'function confirmIt(){$("err2").style.display="none";$("ok").disabled=true;'
    + 'google.script.run.withSuccessHandler(function(r){if(!r.ok){fail("err2",r.error);return;}'
    + '$("doneWhen").textContent=r.whenText;$("step2").style.display="none";$("done").style.display="block";})'
    + '.withFailureHandler(function(m){fail("err2",m);}).schedCommitFromDialog($("when").value);}'
    + '</script>';

  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(480).setHeight(440), 'Schedule Send');
}

// Called by the dialog: validate the typed time, nothing is saved yet.
function schedPreviewFromDialog(typed) {
  try {
    const p = schedParseWhen_(typed, 5 * 60 * 1000);
    return { ok: true, whenText: p.whenText };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

// Called by the dialog: freeze the settings and create the trigger.
function schedCommitFromDialog(typed) {
  try {
    const c = schedCollect_();
    if (c.error) return { ok: false, error: c.error };

    const p  = schedParseWhen_(typed, 2 * 60 * 1000);   // small allowance for review time
    const tz = Session.getScriptTimeZone();

    // Create the trigger first: if creation fails, nothing is saved.
    const trigger = ScriptApp.newTrigger('runScheduledSend').timeBased().at(p.when).create();

    schedSave_({
      status:        'scheduled',
      when:          p.whenText,
      mode:          c.mode,
      subject:       c.subject,
      folderId:      c.folderId,
      htmlFile:      c.htmlFile,
      issue:         c.issue,
      groups:        c.groups,
      senderName:    c.senderName,
      createdAt:     Utilities.formatDate(new Date(), tz, SCHED_TS_FORMAT),
      startedAt:     null,
      sent:          0,
      failed:        0,
      failedRows:    [],
      errors:        [],
      continuations: 0,
      triggerId:     trigger.getUniqueId()
    });

    return { ok: true, whenText: p.whenText };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

// ------------------------------------------------------------
// MENU: Show Schedule
// ------------------------------------------------------------
function showSchedule() {
  const ui    = SpreadsheetApp.getUi();
  const state = schedLoad_();
  if (!state) { ui.alert('No send is scheduled.'); return; }
  ui.alert('Scheduled send', schedDescribe_(state), ui.ButtonSet.OK);
}

// ------------------------------------------------------------
// MENU: Cancel Scheduled Send
// ------------------------------------------------------------
function cancelSchedule() {
  const ui    = SpreadsheetApp.getUi();
  const state = schedLoad_();
  if (!state) { ui.alert('No send is scheduled.'); return; }

  let msg = schedDescribe_(state) + '\n\nCancel this scheduled send?';
  if (state.sent > 0) msg += '\n\n' + state.sent + ' email(s) have already gone out and cannot be recalled. Cancelling stops the rest.';
  if (ui.alert('Cancel scheduled send', msg, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  schedDeleteTriggers_();
  schedClear_();
  ui.alert('Scheduled send cancelled.');
}

// ------------------------------------------------------------
// TRIGGER ENTRY POINT (never call from the menu)
// ------------------------------------------------------------
function runScheduledSend() {
  const state = schedLoad_();
  schedDeleteTriggers_();          // clear the trigger that just fired
  if (!state) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {      // a manual send or another run is active
    schedCreateTrigger_(5 * 60 * 1000);
    return;
  }

  try {
    schedExecute_(state);
  } catch (err) {
    Logger.log('Scheduled send failed: ' + err.message);
    schedFinish_(state, 'FAILED', err.message);
  } finally {
    lock.releaseLock();
  }
}

function schedExecute_(state) {
  const ss     = schedGetSS_();
  const config = getConfig(ss);
  const apiKey    = config['Mailtrap API Key'];
  const apiUrl    = getMailtrapUrl(config);
  const fromEmail = config['From Email'];
  const unsubBase = config['Unsubscribe Base URL'];
  const tz        = Session.getScriptTimeZone();

  if (!apiKey)    throw new Error('Mailtrap API Key missing from Config tab.');
  if (!fromEmail) throw new Error('From Email missing from Config tab.');
  const html = getHtmlFromDrive(state.folderId, state.htmlFile);
  if (!html) throw new Error('HTML file not found in Drive: ' + state.htmlFile);

  if (!state.startedAt) {
    state.startedAt = Utilities.formatDate(new Date(), tz, SCHED_TS_FORMAT);
  }
  state.status = 'running';
  schedSave_(state);

  const contactSheet = ss.getSheetByName('Contacts');
  const lastRow      = contactSheet.getLastRow();
  const lastSentCol  = contactSheet.getRange(1, C.lastSent + 1, lastRow, 1).getValues();

  const all = getRecipients(ss, config, state.mode, state.issue, state.groups);

  // Skip anyone already sent during this schedule, or that failed earlier in it.
  const recipients = all.filter(function (r) {
    if (state.failedRows.indexOf(r.rowIndex) !== -1) return false;
    const v  = lastSentCol[r.rowIndex] ? lastSentCol[r.rowIndex][0] : '';
    const ls = (v instanceof Date) ? Utilities.formatDate(v, tz, SCHED_TS_FORMAT) : (v || '').toString().trim();
    if (/^\d{4}-\d\d-\d\d/.test(ls) && ls >= state.startedAt) return false;
    return true;
  });

  const t0 = Date.now();
  let timeUp = false, rateLimited = false;

  for (let i = 0; i < recipients.length; i++) {
    const r = recipients[i];

    if (Date.now() - t0 > SCHED_MAX_RUN_MS) { timeUp = true; break; }

    const unsubUrl = (state.mode === 'newsletter' && unsubBase)
      ? unsubBase + '?email=' + encodeURIComponent(r.email)
      : null;

    try {
      sendViaMailtrap(
        apiUrl,
        apiKey,
        fromEmail,
        r.email,
        (r.firstName + ' ' + r.lastName).trim(),
        state.senderName,
        state.subject,
        applyMergeTags(html, r, unsubUrl),
        unsubUrl
      );

      const sheetRow = r.rowIndex + 1;
      const now      = Utilities.formatDate(new Date(), tz, SCHED_TS_FORMAT);
      if (state.mode === 'newsletter') {
        contactSheet.getRange(sheetRow, C.lastIssue + 1).setValue(state.issue);
      }
      contactSheet.getRange(sheetRow, C.lastSent + 1).setValue(now);
      state.sent++;

    } catch (err) {
      if (err.message === 'RATE_LIMIT') { rateLimited = true; break; }
      state.failed++;
      if (state.failedRows.length < 500) state.failedRows.push(r.rowIndex);
      if (state.errors.length < 10) state.errors.push(r.email + ': ' + String(err.message).substring(0, 120));
      Logger.log('FAILED: ' + r.email + ' - ' + err.message);
    }

    Utilities.sleep(300);
  }

  if (rateLimited || timeUp) {
    if (state.continuations >= SCHED_MAX_CONTINUATIONS) {
      schedFinish_(state, 'INCOMPLETE', 'Stopped after ' + SCHED_MAX_CONTINUATIONS + ' follow-up runs. Run Send manually for the rest.');
      return;
    }
    state.continuations++;
    state.status = rateLimited ? 'waiting (Mailtrap rate limit)' : 'continuing';
    schedSave_(state);
    schedCreateTrigger_(rateLimited ? SCHED_RATE_WAIT_MS : SCHED_CONTINUE_MS);
    return;
  }

  schedFinish_(state, state.failed > 0 ? 'COMPLETE WITH ERRORS' : 'COMPLETE', '');
}

function schedFinish_(state, status, note) {
  schedDeleteTriggers_();
  schedClear_();

  const ss  = schedGetSS_();
  const tz  = Session.getScriptTimeZone();
  const now = Utilities.formatDate(new Date(), tz, SCHED_TS_FORMAT);
  const what = state.mode === 'newsletter' ? state.issue : (state.groups || []).join(', ');

  try {
    let sh = ss.getSheetByName(SCHED_LOG_TAB);
    if (!sh) {
      sh = ss.insertSheet(SCHED_LOG_TAB);
      sh.appendRow(['Finished', 'Scheduled For', 'Mode', 'Subject', 'Issue / Groups', 'Sent', 'Failed', 'Status', 'Notes']);
      sh.setFrozenRows(1);
    }
    sh.appendRow([now, state.when, state.mode, state.subject, what, state.sent, state.failed, status,
                  [note].concat(state.errors || []).filter(Boolean).join(' | ')]);
  } catch (e) {
    Logger.log('Send Log error: ' + e.message);
  }

  try {
    const config = getConfig(ss);
    const to     = config['Test Email 1'];
    if (to && config['Mailtrap API Key'] && config['From Email']) {
      const esc = function (s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
      const body = '<p><b>Scheduled send: ' + esc(status) + '</b></p>'
        + '<p>Subject: ' + esc(state.subject) + '<br>'
        + 'Mode: ' + esc(state.mode) + '<br>'
        + (state.mode === 'newsletter' ? 'Issue: ' : 'Groups: ') + esc(what) + '<br>'
        + 'Scheduled for: ' + esc(state.when) + ' (' + esc(tz) + ')<br>'
        + 'Finished: ' + esc(now) + '<br>'
        + 'Sent: ' + state.sent + ' &nbsp; Failed: ' + state.failed + '</p>'
        + (note ? '<p>' + esc(note) + '</p>' : '')
        + ((state.errors || []).length ? '<p>First errors:<br>' + state.errors.map(esc).join('<br>') + '</p>' : '')
        + '<p>Details are in the "' + SCHED_LOG_TAB + '" tab.</p>';
      sendViaMailtrap(getMailtrapUrl(config), config['Mailtrap API Key'], config['From Email'], to, '',
        config['Org Name'] || 'Sender',
        '[Scheduled send] ' + status + ' - ' + state.subject, body, null);
    }
  } catch (e) {
    Logger.log('Summary email error: ' + e.message);
  }
}

/**
 * Spreadsheet menu, tab setup, and the single timer.
 * Deploy as a web app (execute as you, anyone can access) before authorizing senders.
 * The trigger must be installed by the same account that authorizes the senders.
 */

function onOpen() {
  buildOutreachMenu_();
}

/** Runs from an installable open trigger when the simple onOpen menu did not update. */
function onSpreadsheetOpen_(e) {
  buildOutreachMenu_();
}

/** Menu handler in Setup.gs so the item exists even before SmtpSend.gs is pasted. */
function addSmtpSenderMenu_() {
  if (typeof addSmtpSenderWizard !== 'function') {
    SpreadsheetApp.getUi().alert(
      'SmtpSend.gs is missing in this Apps Script project.\n\n' +
        '1. Extensions → Apps Script\n' +
        '2. + Add file → Script, name it SmtpSend\n' +
        '3. Paste SmtpSend.gs from google-email-outreach on your Mac\n' +
        '4. Save, then Outreach → Refresh Outreach menu'
    );
    return;
  }
  addSmtpSenderWizard();
}

function refreshOutreachMenu() {
  buildOutreachMenu_();
  SpreadsheetApp.getUi().alert('Outreach menu rebuilt (categories only — does not send mail or change dates).');
}

function ensureOutreachMenuOnOpenTrigger_() {
  try {
    var ss = spreadsheet_();
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'onSpreadsheetOpen_') return;
    }
    ScriptApp.newTrigger('onSpreadsheetOpen_').forSpreadsheet(ss).onOpen().create();
  } catch (err) {
    // Trigger optional; simple onOpen still builds the menu.
  }
}

/** Outreach menu — categories only, no duplicate actions. Rebuilt when the sheet opens. */
function buildOutreachMenu_() {
  var paused = false;
  try {
    paused = isPaused(getSettings());
  } catch (err) {
    paused = false;
  }
  var ui = SpreadsheetApp.getUi();

  var setupMenu = ui
    .createMenu('Setup')
    .addItem('Setup sheets', 'setupSheets')
    .addItem('Save OAuth client', 'saveOAuthClient')
    .addItem('Install timer trigger', 'installQueueTrigger')
    .addSeparator()
    .addItem('Refresh menu', 'refreshOutreachMenu');

  var sendersMenu = ui
    .createMenu('Senders')
    .addItem('Authorize Gmail sender', 'authorizeSender')
    .addItem('Add SMTP sender (Brevo…)', 'addSmtpSenderMenu_')
    .addItem('Set CC on every send', 'setupCcEmail')
    .addSeparator()
    .addItem('Fix Senders tab', 'repairSendersTab');

  var followUpsMenu = ui
    .createMenu('Follow-ups')
    .addItem('Diagnose', 'diagnoseFollowUps')
    .addItem('Repair stuck rows', 'repairFollowUpLeads')
    .addItem('Prepare due follow-ups now', 'prepareDueFollowUpsNow')
    .addItem('Set follow-up date…', 'setFollowUpDateWizard');

  var runMenu = ui
    .createMenu('Run')
    .addItem('Run one slot now', 'runOneSlotNow')
    .addItem(paused ? 'Resume sending' : 'Pause sending', 'togglePause');

  ui.createMenu('Outreach')
    .addSubMenu(setupMenu)
    .addSubMenu(sendersMenu)
    .addSubMenu(followUpsMenu)
    .addSubMenu(runMenu)
    .addToUi();
}

function setupSheets() {
  try {
    setupSheetsCore_();
  } catch (err) {
    var msg = err && err.message ? err.message : String(err);
    try {
      SpreadsheetApp.getUi().alert(
        'Setup sheets failed:\n' +
          msg +
          '\n\nIn Apps Script: paste latest Sheets.gs + Setup.gs, Save, reload the sheet.\n\nRun function setupSheets from the editor (same as this menu item).'
      );
    } catch (ignore) {}
  }
}

function setupSheetsCore_() {
  var ss = spreadsheet_();
  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && !ss.getSheetByName(LEADS_SHEET) && defaultSheet.getLastRow() === 0) {
    defaultSheet.setName(LEADS_SHEET);
  }
  var leads = ensureSheet_(LEADS_SHEET, LEAD_HEADERS);
  ensureHeader_(leads, 'Country', 'Website URL');
  ensureHeader_(leads, 'Service Required', 'Website URL');
  var senders = ensureSheet_(SENDERS_SHEET, SENDER_HEADERS);
  ensureSenderHeaders_(senders);
  var templates = ensureSheet_(TEMPLATES_SHEET, TEMPLATE_HEADERS);
  var settings = ensureSheet_(SETTINGS_SHEET, SETTINGS_HEADERS);
  ensureSheet_(LOG_SHEET, LOG_HEADERS);
  var system = ensureSheet_(SYSTEM_SHEET, SYSTEM_HEADERS);
  var inbox = ensureSheet_(INBOX_SHEET, INBOX_HEADERS);

  writeMissingSettings_(settings);
  saveSetting_('SendWindowStart', '09:00');
  saveSetting_('SendWindowEnd', '20:00');
  saveSetting_('SendOnWeekends', false);
  writeSampleTemplates_(templates);
  writeGuide_(settings);
  applySheetFormats_(leads, senders, templates, settings, system, inbox);
  var addedCols = [];
  try {
    addedCols = ensureTrackingColumns_() || [];
  } catch (colErr) {
    SpreadsheetApp.getUi().alert(
      'Sheets created, but open-rate columns failed:\n' +
        (colErr.message || colErr) +
        '\n\nRun Outreach → Setup → Setup sheets again after pasting Sheets.gs + Tracking.gs.'
    );
  }

  ss.setSpreadsheetTimeZone('Asia/Kolkata');
  ss.setActiveSheet(leads);
  system.hideSheet();
  inbox.hideSheet();
  buildOutreachMenu_();
  ensureOutreachMenuOnOpenTrigger_();

  var colList = Array.isArray(addedCols) ? addedCols : [];
  var colNote =
    colList.length > 0
      ? '\n\nAdded columns: ' + colList.join(', ')
      : '\n\nTracking columns OK (added during setup if missing).';
  SpreadsheetApp.getUi().alert(
    'Sheets are ready.' +
      colNote +
      '\n\nNext:\n1. Outreach → Setup → Save OAuth client (deploy web app in Apps Script)\n2. Outreach → Senders → Authorize Gmail (or Add SMTP)\n3. Replace SAMPLE templates\n4. Outreach → Setup → Install timer trigger\n\nNew sends auto-set Follow-up Date (Settings → FollowUpGapDays, default 3/4/5 days).'
  );
}

/** Menu: only adds Leads + Senders tracking columns (shows what changed). */
function addOpenTrackingColumns() {
  var ui = SpreadsheetApp.getUi();
  if (typeof ensureTrackingColumns_ !== 'function') {
    ui.alert(
      'ensureTrackingColumns_ is missing.\n\nPaste the latest Sheets.gs into Apps Script, click Save, reload this spreadsheet, then try again.'
    );
    return;
  }
  try {
    var added = ensureTrackingColumns_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var leads = ss.getSheetByName('Leads');
    var leadHeaders = leads
      ? leads.getRange(1, 1, 1, Math.max(leads.getLastColumn(), 1)).getValues()[0].join(' | ')
      : '(no Leads tab)';
    if (added.length) {
      ui.alert(
        'Added:\n' +
          added.join('\n') +
          '\n\nLeads row 1 now:\n' +
          leadHeaders +
          '\n\n(Also check Senders for EmailsSent, EmailsOpened, OpenRate)'
      );
    } else {
      ui.alert(
        'Those columns already exist on row 1.\n\nLeads headers now:\n' +
          leadHeaders +
          '\n\nIf you still do not see Open Status / Opened At, scroll right past Gmail Thread ID.'
      );
    }
  } catch (err) {
    ui.alert(
      'Could not add columns:\n' +
        (err.message || String(err)) +
        '\n\nPaste Sheets.gs + Setup.gs, Save, reload sheet, run Outreach → Setup → Setup sheets again.'
    );
  }
}

function openSetupLinksDialog() {
  var scriptId = ScriptApp.getScriptId();
  var deployUrl = 'https://script.google.com/home/projects/' + scriptId + '/deployments';
  var editorUrl = 'https://script.google.com/home/projects/' + scriptId + '/edit';
  var cloudCreds = 'https://console.cloud.google.com/apis/credentials';
  var gmailApi = 'https://console.cloud.google.com/apis/library/gmail.googleapis.com';
  var redirect = redirectUri_();
  var html = HtmlService.createHtmlOutput(
    buildSetupLinksHtml_(deployUrl, editorUrl, cloudCreds, gmailApi, redirect)
  )
    .setWidth(560)
    .setHeight(460)
    .setSandboxMode(HtmlService.SandboxMode.IFRAME);
  SpreadsheetApp.getUi().showModalDialog(html, 'Setup links');
}

function dialogLinkStyle_() {
  return (
    'body{font-family:Arial,sans-serif;font-size:14px;line-height:1.45;padding:14px;color:#202124;margin:0}' +
    'a.btn{display:block;width:100%;box-sizing:border-box;text-align:left;margin:0 0 10px;padding:12px 14px;' +
    'background:#1a73e8;color:#fff!important;border-radius:6px;font-size:14px;text-decoration:none}' +
    'code{display:block;background:#f1f3f4;padding:10px;border-radius:4px;word-break:break-all;font-size:12px;margin:6px 0 14px;user-select:all}' +
    'h3{margin:16px 0 8px;font-size:13px;color:#5f6368;font-weight:600}'
  );
}

function dialogLink_(href, label) {
  return (
    '<a class="btn" href="' +
    escapeHtml_(href) +
    '" target="_blank" rel="noopener noreferrer">' +
    escapeHtml_(label) +
    '</a>'
  );
}

function buildSetupLinksHtml_(deployUrl, editorUrl, cloudCreds, gmailApi, redirect) {
  return (
    '<html><head><base target="_blank"><style>' +
    dialogLinkStyle_() +
    '</style></head><body>' +
    '<p><b>Click each link</b> (opens in a new tab). No JavaScript required.</p>' +
    dialogLink_(gmailApi, '1. Enable Gmail API (Google Cloud)') +
    dialogLink_(cloudCreds, '2. OAuth credentials (create Web client)') +
    '<h3>Redirect URI (copy into that Web client)</h3>' +
    '<code>' +
    escapeHtml_(redirect) +
    '</code>' +
    '<p style="font-size:12px;color:#5f6368">Click inside the box above, then Cmd+C / Ctrl+C to copy.</p>' +
    dialogLink_(editorUrl, '3. Apps Script editor') +
    dialogLink_(deployUrl, '4. Deploy - Web app (Execute as: Me, Access: Anyone)') +
    '<p style="font-size:12px;color:#5f6368">After deploy, use Outreach - Authorize sender.</p>' +
    '</body></html>'
  );
}

function saveOAuthClient() {
  var ui = SpreadsheetApp.getUi();
  var idResult = ui.prompt(
    'OAuth client id',
    'Paste the Google Cloud OAuth client id.',
    ui.ButtonSet.OK_CANCEL
  );
  if (idResult.getSelectedButton() !== ui.Button.OK) return;
  var secretResult = ui.prompt(
    'OAuth client secret',
    'Paste the client secret. It is stored in script properties, not on the sheet.',
    ui.ButtonSet.OK_CANCEL
  );
  if (secretResult.getSelectedButton() !== ui.Button.OK) return;
  var props = PropertiesService.getScriptProperties();
  props.setProperty('CLIENT_ID', idResult.getResponseText().trim());
  props.setProperty('CLIENT_SECRET', secretResult.getResponseText().trim());
  ui.alert('Saved the OAuth client. Redirect URI for that client:\n\n' + redirectUri_());
}

function authorizeSender() {
  var ui = SpreadsheetApp.getUi();
  if (typeof OAuth2 === 'undefined') {
    ui.alert('Add the OAuth2 library first.\n\nLibrary id:\n1B7FSrk5Zi6L1rSxxTDgDEUsPzlukDsi4KGuTMorsTQHhGBzBkMun4iDF\n\nVersion 43.');
    return;
  }
  if (!clientConfigured_()) {
    ui.alert('Save the OAuth client first.');
    return;
  }
  var response = ui.prompt(
    'Authorize sender',
    'Enter the Gmail address that will send mail.',
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  var email = response.getResponseText().trim().toLowerCase();
  if (!isEmailAddress_(email)) {
    ui.alert('Enter a valid email address.');
    return;
  }
  var sender = ensureSender_(email);
  sender.authStatus = 'Needs auth';
  saveSender_(sender);
  PropertiesService.getUserProperties().setProperty('PENDING_AUTH_EMAIL', email);
  var service = getSenderService_(email);
  service.reset();
  var url = service.getAuthorizationUrl();
  var redirect = redirectUri_();
  var html = HtmlService.createHtmlOutput(
    '<html><head><base target="_blank"><style>' +
    dialogLinkStyle_() +
    '</style></head><body>' +
    '<p>Sign in as <b>' +
    escapeHtml_(email) +
    '</b> and allow Gmail send and read access.</p>' +
    dialogLink_(url, 'Open Google authorization page') +
    '<p style="font-size:12px;color:#5f6368">Link opens in a new tab. Allow pop-ups if the browser blocks it.</p>' +
    '<p>OAuth redirect URI on your Web client:</p><code>' +
    escapeHtml_(redirect) +
    '</code></body></html>'
  )
    .setWidth(520)
    .setHeight(340)
    .setSandboxMode(HtmlService.SandboxMode.IFRAME);
  ui.showModalDialog(html, 'Authorize sender');
}

function installQueueTrigger() {
  var ui = SpreadsheetApp.getUi();
  var settings = getSettings();
  var minutes = allowedTriggerMinutes_(settings.timerMinutes);
  var existing = ScriptApp.getProjectTriggers();
  for (var i = 0; i < existing.length; i++) {
    if (existing[i].getHandlerFunction() === 'processQueue') {
      ScriptApp.deleteTrigger(existing[i]);
    }
  }
  ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(minutes).create();
  ensureOutreachMenuOnOpenTrigger_();
  buildOutreachMenu_();
  ui.alert(
    'Installed one trigger. It runs processQueue every ' +
      minutes +
      ' minutes.\n\nInstall it while you are signed in as the sheet owner. That is the account whose sender tokens the trigger can use.'
  );
}

function setupCcEmail() {
  var ui = SpreadsheetApp.getUi();
  var settings = getSettings();
  var current = settings.ccEmail || '';
  var result = ui.prompt(
    'CC on every outreach email',
    'Initial emails and all follow-ups (fu1, fu2, fu3) include this address in Cc.\n' +
      'Use Reply all on the lead side so you stay on the thread.\n\n' +
      'Enter one or more emails (comma-separated). Leave blank to turn off Cc.\n\n' +
      'Current: ' +
      (current || '(none)'),
    ui.ButtonSet.OK_CANCEL
  );
  if (result.getSelectedButton() !== ui.Button.OK) return;
  var text = String(result.getResponseText() || '').trim();
  if (!text) {
    saveSetting_('CcEmail', '');
    ui.alert('Cc cleared. New sends will not Cc anyone.');
    return;
  }
  var emails = parseEmailList_(text);
  if (!emails.length) {
    ui.alert('No valid email addresses. Example: you@company.com');
    return;
  }
  saveSetting_('CcEmail', emails.join(', '));
  ui.alert(
    'Saved Cc for every send:\n' +
      emails.join(', ') +
      '\n\nAlso on Settings → CcEmail. Run Setup sheets if that row was missing.'
  );
}

function togglePause() {
  var ui = SpreadsheetApp.getUi();
  var settings = getSettings();
  var paused = !settings.pause;
  saveSetting_('Pause', paused);
  ui.alert(paused ? 'Paused. The timer will not send until you resume.' : 'Resumed. The timer will take the next slot in the send window.');
}

function writeMissingSettings_(sheet) {
  var grid = readGrid_(sheet);
  var present = {};
  for (var i = 1; i < grid.values.length; i++) {
    var key = String(cell_(grid.values[i], grid.index, 'Key') || '').trim();
    if (key) present[key] = true;
  }
  var missing = [];
  defaultSettingsList_().forEach(function (pair) {
    if (!present[pair[0]]) missing.push(pair);
  });
  if (!missing.length) return;
  var start = Math.max(sheet.getLastRow(), 1) + 1;
  rangeRect_(sheet, start, 1, start + missing.length - 1, 2).setValues(missing);
}

function writeSampleTemplates_(sheet) {
  if (sheet.getLastRow() > 1) return;
  var rows = sampleTemplates_().map(function (item) {
    return [item.setId, item.stage, item.subject, item.body, true];
  });
  rangeRect_(sheet, 2, 1, 1 + rows.length, TEMPLATE_HEADERS.length).setValues(rows);
}

function writeGuide_(sheet) {
  var current = String(sheet.getRange(1, 4).getValue() || '').trim();
  if (current && current !== 'How this runs') return;
  var scriptId = ScriptApp.getScriptId();
  var deployUrl = 'https://script.google.com/home/projects/' + scriptId + '/deployments';
  var cloudCreds = 'https://console.cloud.google.com/apis/credentials';
  var lines = [
    'How this runs',
    '→ Outreach → Setup → Save OAuth client; deploy web app from Apps Script editor',
    '1. In Google Cloud, enable the Gmail API and create an OAuth web client.',
    '2. Redirect URI (also in setup links dialog): ' + redirectUri_(),
    '3. Outreach → Save OAuth client. The secret stays in script properties.',
    '4. Deploy web app: ' + deployUrl + ' (Execute as: Me, Access: Anyone)',
    '5. Add every sender Gmail as a test user on the consent screen.',
    '6a. Gmail senders: Outreach → Authorize sender (Gmail OAuth), once per account.',
    '6b. Brevo/Sendinblue, SendGrid, Mailgun: Outreach → Add SMTP sender. Paste API/SMTP key (stored in script properties). Set Transport=smtp on Senders.',
    'SMTP senders skip Gmail inbox sync. Reply detection and in-thread follow-ups apply to OAuth Gmail senders only; SMTP still tracks opens via the pixel.',
    '7. On Leads, fill Name, Email ID, Business Name, Website URL, Service Required, and Country.',
    'Email ID may list 1–3 addresses in one cell (comma-separated). One send puts every address in To.',
    'Country decides the clock. Saturday and Sunday in that country are never mailed, including follow-ups.',
    'Mail goes only from 9:00am to 8:00pm local time. USA, Dubai, and European countries are recognized.',
    'At night, and on Sunday evening, the script only checks for replies. It does not send. One check at a time.',
    'USA uses Eastern time unless you write USA Central, USA Mountain, or USA Pacific.',
    '8. Replace the SAMPLE rows on Templates. Keep the Stage names: initial, fu1, fu2, fu3.',
    '9. Placeholders: {{name}} {{businessName}} {{websiteUrl}} {{serviceRequired}} {{email}} {{senderName}}',
    'Write prices as plain text ($10). Do not use {{10}}. Always use double braces {{likeThis}}.',
    'Optional: Outreach → Set CC email. That address is Cc on every initial and follow-up send so you see replies (lead should use Reply all).',
    '10. Outreach → Install trigger. Use the same Google account that authorized the senders.',
    'Each tick sends at most one email (to all addresses on that lead). Leads are never mailed in a burst.',
    'Follow-ups run after Settings → FollowUpGapDays (default 3, 4, 5 days). Edit Follow-up Date on Leads to pick when the next one sends.',
    'Outreach → Repair follow-ups fixes stuck rows (NeedsRecovery, missing date/thread). Outreach → Set follow-up date for manual schedule.',
    'Follow-ups use the same Gmail Thread ID when possible, then Status becomes Closed after fu3.',
    'If a follow-up date falls on Saturday or Sunday (lead Country timezone), Follow-up Date shows Monday instead.',
    'A reply fills Reply Date and stops that lead.',
    'Leads → Open Status / Opened At track the tracking pixel (images must load in the recipient mail client).',
    'Every https link in the email body gets ?utm_source=outreach&utm_medium=email&utm_campaign=gmail-automation for GA4.',
    'Senders → EmailsSent, EmailsOpened, OpenRate (e.g. 100 sent and 35 opened = 35%).',
    'Testing-mode refresh tokens expire after 7 days. Authorize sender again when AuthStatus says Needs auth.'
  ];
  var values = lines.map(function (line) {
    return [line];
  });
  var numRows = values.length;
  rangeRect_(sheet, 1, 4, numRows, 4).setValues(values);
  sheet.setColumnWidth(4, 520);
  applyGuideHyperlinks_(sheet, deployUrl, cloudCreds);
}

function applyGuideHyperlinks_(sheet, deployUrl, cloudCreds) {
  try {
    var redirect = redirectUri_();
    linkifyGuideCell_(sheet, 4, redirect);
    linkifyGuideCell_(sheet, 6, deployUrl);
    linkifyGuideCell_(sheet, 3, cloudCreds);
  } catch (err) {
    Logger.log('Guide hyperlinks: ' + (err.message || err));
  }
}

function linkifyGuideCell_(sheet, row, url) {
  if (!url) return;
  var cell = sheet.getRange(row, 4);
  var text = String(cell.getValue() || '');
  var start = text.indexOf(url);
  if (start === -1) return;
  var rich = SpreadsheetApp.newRichTextValue()
    .setText(text)
    .setLinkUrl(start, start + url.length, url);
  cell.setRichTextValue(rich.build());
}

function applySheetFormats_(leads, senders, templates, settings, system, inbox) {
  try {
    applySheetFormatsCore_(leads, senders, templates, settings, system, inbox);
  } catch (fmtErr) {
    throw new Error('Sheet formatting failed: ' + (fmtErr.message || fmtErr));
  }
}

function applySheetFormatsCore_(leads, senders, templates, settings, system, inbox) {
  textColumn_(leads, 'Lead ID');
  textColumn_(leads, 'Email ID');
  textColumn_(leads, 'Service Required');
  textColumn_(leads, 'Country');
  textColumn_(leads, 'Gmail Thread ID');
  dateTimeColumn_(leads, 'Sent Date');
  dateTimeColumn_(leads, 'Reply Date');
  dateTimeColumn_(leads, 'Opened At');
  textColumn_(leads, 'Open Status');
  dateTimeColumn_(leads, 'Follow-up Date');
  textColumn_(senders, 'Email');
  textColumn_(senders, 'Transport');
  textColumn_(senders, 'SmtpService');
  textColumn_(senders, 'AuthStatus');
  textColumn_(senders, 'QuotaDate');
  textColumn_(senders, 'InboxPageToken');
  textColumn_(senders, 'SyncQuery');
  dateTimeColumn_(senders, 'LastUsedAt');
  dateTimeColumn_(senders, 'SyncFinishedAt');
  compactSendersSheet_();
  checkboxColumn_(templates, 'Active');
  textColumn_(system, 'Lead ID');
  textColumn_(system, 'LastMessageId');
  textColumn_(system, 'GmailApiMessageId');
  textColumn_(system, 'SenderEmail');
  dateTimeColumn_(system, 'ClaimedAt');
  textColumn_(inbox, 'Message ID');
  textColumn_(inbox, 'Thread ID');
  dateTimeColumn_(inbox, 'Listed At');
  checkboxSetting_(settings, 'SendOnWeekends');
  checkboxSetting_(settings, 'Pause');
  plainSetting_(settings, 'SendWindowStart');
  plainSetting_(settings, 'SendWindowEnd');
  plainSetting_(settings, 'FollowUpGapDays');
  plainSetting_(settings, 'Timezone');
}

function checkboxColumn_(sheet, headerName) {
  var col = columnIndex_(sheet, headerName);
  if (!col) return;
  var rule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  var last = Math.max(2, Math.min(sheet.getLastRow(), 30));
  rangeRect_(sheet, 2, col, last, col).setDataValidation(rule);
}

function settingRow_(sheet, key) {
  var grid = readGrid_(sheet);
  for (var i = 1; i < grid.values.length; i++) {
    if (String(cell_(grid.values[i], grid.index, 'Key')).trim() === key) return i + 1;
  }
  return 0;
}

function checkboxSetting_(sheet, key) {
  var row = settingRow_(sheet, key);
  if (!row) return;
  var rule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  sheet.getRange(row, 2).setDataValidation(rule);
}

function plainSetting_(sheet, key) {
  var row = settingRow_(sheet, key);
  if (!row) return;
  sheet.getRange(row, 2).setNumberFormat('@');
}

function sampleTemplates_() {
  return [
    {
      setId: 1,
      stage: 'initial',
      subject: '[SAMPLE] Quick question for {{businessName}}',
      body: 'Hi {{name}},\n\nI was looking at {{websiteUrl}} and had a short question about how {{businessName}} handles new client work.\n\nWe help businesses with outreach and follow-up. If you are exploring that, I can share a few specific ideas.\n\nWould you be open to a short reply?'
    },
    {
      setId: 1,
      stage: 'fu1',
      subject: '[SAMPLE] Following up, {{name}}',
      body: 'Hi {{name}},\n\nI wrote a few days ago about {{businessName}}. I know inboxes get busy.\n\nIf this is not useful, no problem. If it is, reply and I will send the details.'
    },
    {
      setId: 1,
      stage: 'fu2',
      subject: '[SAMPLE] One more note for {{businessName}}',
      body: 'Hi {{name}},\n\nI will keep this short. I am still happy to share how we could help {{businessName}} if it is useful.\n\nIf now is a bad time, you can ignore this and I will send one last note later.'
    },
    {
      setId: 1,
      stage: 'fu3',
      subject: '[SAMPLE] Last note from me',
      body: 'Hi {{name}},\n\nThis is my last email about this. If you want to talk through {{websiteUrl}} and what we could take on, just reply.\n\nOtherwise I will close the loop here.'
    },
    {
      setId: 2,
      stage: 'initial',
      subject: '[SAMPLE] {{name}}, a note about {{websiteUrl}}',
      body: 'Hi {{name}},\n\nI came across {{businessName}} and {{websiteUrl}}.\n\nIf you are looking for help with client outreach, I can outline what that would look like for you.\n\nIs that worth a reply?'
    },
    {
      setId: 2,
      stage: 'fu1',
      subject: '[SAMPLE] Checking back with {{businessName}}',
      body: 'Hi {{name}},\n\nWanted to bump this in case my note about {{businessName}} was buried.\n\nHappy to share a short outline if it is relevant.'
    },
    {
      setId: 2,
      stage: 'fu2',
      subject: '[SAMPLE] Still open if useful, {{name}}',
      body: 'Hi {{name}},\n\nI have one more check-in after this. If outreach support is not something {{businessName}} needs, you can leave this unread.\n\nIf it is, tell me and I will send specifics.'
    },
    {
      setId: 2,
      stage: 'fu3',
      subject: '[SAMPLE] Closing the loop on {{businessName}}',
      body: 'Hi {{name}},\n\nThis is the last follow-up from me. I will not email again unless you reply.\n\nIf you want to revisit {{websiteUrl}} later, just answer this thread.'
    }
  ];
}

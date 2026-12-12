/**
 * Fix Senders tab when Transport/SmtpService columns were added but rows were misaligned.
 */

function repairSendersTab() {
  var ui = SpreadsheetApp.getUi();
  var sheet = sheetByName_(SENDERS_SHEET);
  ensureSenderHeaders_(sheet);
  textColumn_(sheet, 'Email');
  textColumn_(sheet, 'Transport');
  textColumn_(sheet, 'SmtpService');
  textColumn_(sheet, 'AuthStatus');
  textColumn_(sheet, 'InboxPageToken');
  textColumn_(sheet, 'SyncQuery');
  textColumn_(sheet, 'QuotaDate');
  dateTimeColumn_(sheet, 'LastUsedAt');
  dateTimeColumn_(sheet, 'SyncFinishedAt');
  checkboxColumn_(sheet, 'Active');

  var settings = getSettings();
  var today = todayString_(settings.timezone, new Date());
  var grid = readGrid_(sheet);
  var lines = [];
  var emails = [];

  for (var i = 1; i < grid.values.length; i++) {
    var row = grid.values[i];
    var email = String(cell_(row, grid.index, 'Email') || '').trim();
    if (!email || !isEmailAddress_(email)) continue;

    var sender = senderFromRow_(i + 1, grid.index, row);
    sender.transport = sender.transport || 'gmail';
    sender.active = true;
    if (!sender.dailyLimit) sender.dailyLimit = settings.dailyLimitDefault || 30;
    if (!sender.quotaDate || String(sender.quotaDate).indexOf('1970') !== -1) sender.quotaDate = today;
    if (!sender.openRate || sender.openRate === '0') {
      sender.openRate = typeof formatOpenRate_ === 'function' ? formatOpenRate_(sender) : '0%';
    }
    if (!sender.authStatus || sender.authStatus === 'Needs auth') {
      lines.push(email + ': AuthStatus → Needs auth (run Authorize sender when fixed)');
    } else if (/authorized/i.test(sender.authStatus)) {
      sender.authStatus = 'Authorized';
    } else if (/smtp ready/i.test(sender.authStatus)) {
      sender.authStatus = 'SMTP ready';
    }

    sender.inboxPageToken = '';
    sender.syncQuery = '';
    if (sender.syncFinishedAt && String(sender.syncFinishedAt).indexOf('1970') !== -1) {
      sender.syncFinishedAt = null;
    }
    if (sender.lastUsedAt && String(sender.lastUsedAt).indexOf('1970') !== -1) {
      sender.lastUsedAt = null;
    }

    saveSender_(sender, { skipCompact: true });
    emails.push(email);
    lines.push(
      email +
        ' | Transport=' +
        sender.transport +
        ', Active=TRUE, DailyLimit=' +
        sender.dailyLimit +
        ', Auth=' +
        sender.authStatus
    );
  }

  var msg =
    'Senders tab repaired for ' +
    emails.length +
    ' account(s).\n\n' +
    'Correct layout:\n' +
    '• Transport = gmail (or smtp) — not in Active\n' +
    '• Active = checked TRUE\n' +
    '• AuthStatus = Authorized or Needs auth (not a date)\n\n' +
    lines.join('\n').slice(0, 1200);
  if (lines.some(function (l) {
    return l.indexOf('Needs auth') !== -1;
  })) {
    msg += '\n\nThen: Outreach → Sender accounts → Authorize sender for each Gmail row.';
  }
  try {
    compactSendersSheet_();
    msg += '\n\nSender rows compacted to the top (row 2 onward).';
  } catch (compactErr) {
    msg += '\n\nCompact: ' + (compactErr.message || compactErr);
  }
  ui.alert(msg.slice(0, 1800));
}
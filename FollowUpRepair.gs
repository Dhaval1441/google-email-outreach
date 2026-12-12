/**
 * Fix stuck follow-ups and set Follow-up Date on Leads.
 */

function clearStaleRecovery_(ctx) {
  var cleared = 0;
  ctx.leads.forEach(function (lead) {
    if (!lead.leadId) return;
    var system = systemFor_(ctx, lead.leadId);
    if (!system.needsRecovery) return;
    var stage = system.sendStage || 'initial';
    if (alreadyApplied_(lead, stage)) {
      clearRecovery_(system);
      saveSystem_(system);
      cleared++;
    }
  });
  if (cleared) appendLog_('', 'Repair', '', 'Cleared NeedsRecovery on ' + cleared + ' lead(s) already marked sent');
}

function gapDaysForStatus_(status, gaps) {
  if (status === 'Sent') return gaps[0] || 3;
  if (status === 'Follow-up 1') return gaps[1] || 4;
  if (status === 'Follow-up 2') return gaps[2] || 5;
  return gaps[0] || 3;
}

function scheduleFollowUpWhen_(ctx, lead, status) {
  var gaps = ctx.settings.followUpGaps || [3, 4, 5];
  var base = lead.sentDate || ctx.now;
  if (status === 'Follow-up 1' || status === 'Follow-up 2') {
    base = lead.followUpDate || lead.sentDate || ctx.now;
  }
  var planned = followUpDateAfterGap_(base, gapDaysForStatus_(status, gaps), 0, ctx.settings, lead.country);
  if (planned.getTime() <= ctx.now.getTime()) {
    var zone = timezoneForCountry_(lead.country) || ctx.settings.timezone;
    if (withinSendWindow(ctx.settings, ctx.now, zone)) return ctx.now;
    return nextWindowOpen_(ctx.settings, zone, ctx.now);
  }
  return planned;
}

function tryBackfillThreadId_(ctx, lead) {
  if (lead.threadId) return true;
  if (!lead.senderEmail || !lead.leadId) return false;
  var sender = ctx.senderByEmail[String(lead.senderEmail).toLowerCase()];
  if (!sender) return false;
  if (senderUsesSmtp_(sender)) {
    lead.threadId = 'smtp:' + lead.leadId + ':initial';
    saveLead_(lead);
    return true;
  }
  var token = outreachToken_(lead.leadId, 'initial');
  var result = gmailListMessages_(sender.email, sentSearchQuery_(primaryLeadEmail_(lead) || lead.email, token), 5, '');
  if (result.ok && result.data && result.data.messages && result.data.messages.length) {
    lead.threadId = result.data.messages[0].threadId || '';
    saveLead_(lead);
    var system = systemFor_(ctx, lead.leadId);
    system.gmailApiMessageId = result.data.messages[0].id || system.gmailApiMessageId;
    saveSystem_(system);
    return !!lead.threadId;
  }
  return false;
}

/** Menu: fix common reasons follow-ups never start (recovery flag, dates, thread id, SMTP auth). */
function repairFollowUpLeads() {
  var ui = SpreadsheetApp.getUi();
  var ok = ui.alert(
    'Repair follow-ups',
    'This will:\n' +
      '• Clear stuck NeedsRecovery when the lead is already Sent\n' +
      '• Fill blank Follow-up Date from Sent Date + gap days (Settings)\n' +
      '• Set overdue dates to send in the next open window\n' +
      '• Try to fill missing Gmail Thread ID from Sent mail\n' +
      '• Reset SMTP senders to AuthStatus SMTP ready\n\n' +
      'Uses one Gmail search per lead missing a thread (one API call each).\n\nContinue?',
    ui.ButtonSet.YES_NO
  );
  if (ok !== ui.Button.YES) return;

  clearStaleRecovery_(loadContext_());
  var ctx = loadContext_();
  var lines = [];
  var blocked = [];

  ctx.leads.forEach(function (lead) {
    if (FINISHED_STATUSES[lead.status]) return;
    var system = systemFor_(ctx, lead.leadId);
    var status = normalizedStatus_(lead, system);
    if (status === 'Pending') return;
    if (!FOLLOW_UP_STATUSES[status]) return;

    if (system.needsRecovery) {
      blocked.push(lead.leadId + ': still NeedsRecovery — check System tab');
      return;
    }
    if (!lead.senderEmail) {
      blocked.push(lead.leadId + ': missing Sender Email');
      return;
    }
    if (!timezoneForCountry_(lead.country)) {
      blocked.push(lead.leadId + ': Country missing or not recognized');
    }

    var sender = ctx.senderByEmail[String(lead.senderEmail).toLowerCase()];
    if (sender && senderUsesSmtp_(sender) && String(sender.authStatus).toLowerCase() !== 'smtp ready') {
      sender.authStatus = 'SMTP ready';
      saveSender_(sender);
      lines.push('Sender ' + sender.email + ' → SMTP ready');
    }

    if (!lead.threadId) {
      if (tryBackfillThreadId_(ctx, lead)) lines.push(lead.leadId + ': filled Gmail Thread ID');
      else blocked.push(lead.leadId + ': no Thread ID (run while Gmail sender is authorized)');
    }

    var gapMs = gapDaysForStatus_(status, ctx.settings.followUpGaps || [3, 4, 5]) * 24 * 60 * 60 * 1000;
    var pastNaturalGap = lead.sentDate && lead.sentDate.getTime() + gapMs <= ctx.now.getTime();
    if (!lead.followUpDate || (pastNaturalGap && lead.followUpDate.getTime() > ctx.now.getTime())) {
      lead.followUpDate = scheduleFollowUpWhen_(ctx, lead, status);
      saveLead_(lead);
      lines.push(
        lead.leadId +
          ' (' +
          status +
          '): Follow-up Date → ' +
          Utilities.formatDate(lead.followUpDate, ctx.settings.timezone, 'yyyy-MM-dd HH:mm')
      );
    } else if (lead.followUpDate && lead.followUpDate.getTime() <= ctx.now.getTime()) {
      lead.followUpDate = scheduleFollowUpWhen_(ctx, lead, status);
      saveLead_(lead);
      lines.push(lead.leadId + ': overdue — next send ' + Utilities.formatDate(lead.followUpDate, ctx.settings.timezone, 'yyyy-MM-dd HH:mm'));
    }
  });

  var msg = '';
  if (lines.length) msg += 'Updated:\n' + lines.join('\n') + '\n\n';
  else msg += 'No rows were auto-fixed.\n\n';
  if (blocked.length) msg += 'Still blocked:\n' + blocked.join('\n') + '\n\n';
  msg += 'Then run Outreach → Run one slot now (during 9am–8pm lead local time).';
  ui.alert(msg.slice(0, 1800));
}

/** Menu: set Follow-up Date on selected Leads rows or reschedule all overdue Sent/FU leads. */
function setFollowUpDateWizard() {
  var ui = SpreadsheetApp.getUi();
  var ss = spreadsheet_();
  var sheet = ss.getActiveSheet();
  var mode = ui.alert(
    'Set follow-up date',
    'YES = apply to selected rows on the active sheet (must be Leads).\n' +
      'NO = apply to every lead whose follow-up is due (Sent / Follow-up 1 / 2, date in the past).\n' +
      'Cancel = exit.',
    ui.ButtonSet.YES_NO_CANCEL
  );
  if (mode === ui.Button.CANCEL) return;

  var whenResult = ui.prompt(
    'Date and time',
    'When should the next follow-up send?\n\n' +
      'Format: yyyy-MM-dd HH:mm (24-hour, spreadsheet timezone ' +
      getSettings().timezone +
      ')\n' +
      'Or type: now — send as soon as the send window allows\n' +
      'Or type: +3d — three days from today at current clock time',
    ui.ButtonSet.OK_CANCEL
  );
  if (whenResult.getSelectedButton() !== ui.Button.OK) return;
  var parsed = parseFollowUpWhenInput_(String(whenResult.getResponseText() || '').trim(), getSettings());
  if (!parsed) {
    ui.alert('Could not parse that date. Use yyyy-MM-dd HH:mm, now, or +3d / +4d / +5d');
    return;
  }

  var ctx = loadContext_();
  var targets = [];
  if (mode === ui.Button.YES) {
    if (sheet.getName() !== LEADS_SHEET) {
      ui.alert('Select rows on the Leads tab, then run this again.');
      return;
    }
    var rows = sheet.getActiveRange().getRow();
    var height = sheet.getActiveRange().getNumRows();
    for (var r = rows; r < rows + height; r++) {
      if (r < 2) continue;
      ctx.leads.forEach(function (lead) {
        if (lead.rowNumber === r) targets.push(lead);
      });
    }
    if (!targets.length) {
      ui.alert('No lead rows in the selection.');
      return;
    }
  } else {
    ctx.leads.forEach(function (lead) {
      var system = systemFor_(ctx, lead.leadId);
      var status = normalizedStatus_(lead, system);
      if (!FOLLOW_UP_STATUSES[status]) return;
      if (!followUpIsDue_(lead, ctx.now) && lead.followUpDate) return;
      targets.push(lead);
    });
  }

  var updated = 0;
  targets.forEach(function (lead) {
    lead.followUpDate = parsed;
    saveLead_(lead);
    updated++;
  });
  ui.alert('Set Follow-up Date on ' + updated + ' row(s).\n\nUse Run one slot now during weekday 9am–8pm (lead Country).');
}

function parseFollowUpWhenInput_(text, settings) {
  var tz = settings.timezone || 'Asia/Kolkata';
  if (!text) return null;
  var lower = text.toLowerCase();
  if (lower === 'now') return new Date();
  var rel = /^\+(\d+)d$/.exec(lower);
  if (rel) {
    var days = Number(rel[1]);
    if (days > 0) return followUpDateAfterGap_(new Date(), days, 0, settings, '');
  }
  var match = /^(\d{4})-(\d{2})-(\d{2})\s+(\d{1,2}):(\d{2})$/.exec(text);
  if (match) {
    var ymd = match[1] + '-' + match[2] + '-' + match[3];
    var mins = Number(match[4]) * 60 + Number(match[5]);
    return civilTime_(tz, ymd, mins);
  }
  var d = new Date(text);
  if (!isNaN(d.getTime())) return d;
  return null;
}

function diagnoseFollowUps() {
  var ui = SpreadsheetApp.getUi();
  var ctx = loadContext_();
  var waiting = 0;
  var due = 0;
  var blocked = [];
  var windowLines = [];

  ctx.leads.forEach(function (lead) {
    var system = systemFor_(ctx, lead.leadId);
    var status = normalizedStatus_(lead, system);
    if (!FOLLOW_UP_STATUSES[status]) return;
    if (system.needsRecovery) blocked.push(lead.leadId + ': NeedsRecovery=TRUE');
    if (!lead.threadId) blocked.push(lead.leadId + ': no Gmail Thread ID');
    if (!lead.senderEmail) blocked.push(lead.leadId + ': no Sender Email');
    if (!timezoneForCountry_(lead.country)) blocked.push(lead.leadId + ': bad Country');
    var sender = lead.senderEmail ? ctx.senderByEmail[lead.senderEmail.toLowerCase()] : null;
    if (sender && !sender.active) blocked.push(lead.leadId + ': sender not Active');
    if (sender && !senderCanSend_(sender, ctx, true)) blocked.push(lead.leadId + ': sender cannot send (auth/limit)');
    if (!lead.followUpDate) due++;
    else if (lead.followUpDate.getTime() <= ctx.now.getTime()) due++;
    else waiting++;

    var zone = timezoneForCountry_(lead.country) || ctx.settings.timezone;
    var local = leadSendWindow_(ctx, lead);
    var fuText = lead.followUpDate
      ? Utilities.formatDate(lead.followUpDate, zone, 'yyyy-MM-dd HH:mm')
      : '(blank)';
    var canSend = local.ok && followUpIsDue_(lead, ctx.now) && !system.needsRecovery && lead.threadId;
    if (windowLines.length < 5) {
      windowLines.push(
        lead.leadId +
          ': fu ' +
          fuText +
          ' | now ' +
          Utilities.formatDate(ctx.now, zone, 'EEE HH:mm') +
          ' | ' +
          (canSend ? 'READY if trigger runs' : local.ok ? 'wait for follow-up time' : 'outside 9–20h or weekend')
      );
    }
  });

  var gaps = (ctx.settings.followUpGaps || [3, 4, 5]).join(' / ');
  var sampleZone = 'Europe/Zurich';
  var weekday = Utilities.formatDate(ctx.now, sampleZone, 'EEEE');
  var msg =
    'Today (Switzerland example): ' +
    weekday +
    ' ' +
    Utilities.formatDate(ctx.now, sampleZone, 'HH:mm') +
    '\nWeekends: no sends unless Settings → SendOnWeekends is TRUE.\n\n' +
    'Follow-up gaps (days): ' +
    gaps +
    '\nDue now: ' +
    due +
    ', scheduled later: ' +
    waiting +
    '\n\n' +
    'Refresh Outreach menu does NOT change Follow-up Date.\n\n';
  if (windowLines.length) msg += 'Sample leads:\n' + windowLines.join('\n') + '\n\n';
  if (blocked.length) msg += 'Blockers (' + blocked.length + '):\n' + blocked.slice(0, 20).join('\n');
  else msg += 'No obvious blockers on Sent / Follow-up rows.';
  msg += '\n\nUse: Fix Senders tab → Repair follow-ups → Prepare due follow-ups now.';
  ui.alert(msg.slice(0, 1800));
}

/** Queue overdue follow-ups: set Follow-up Date so the next slot can send (respects 9–20h + no weekends). */
function prepareDueFollowUpsNow() {
  var ui = SpreadsheetApp.getUi();
  var ctx = loadContext_();
  clearStaleRecovery_(ctx);
  var updated = 0;
  var skipped = 0;

  ctx.leads.forEach(function (lead) {
    if (FINISHED_STATUSES[lead.status]) return;
    var system = systemFor_(ctx, lead.leadId);
    var status = normalizedStatus_(lead, system);
    if (!FOLLOW_UP_STATUSES[status]) return;
    if (!lead.senderEmail || !lead.threadId) {
      skipped++;
      return;
    }
    if (lead.followUpDate && lead.followUpDate.getTime() > ctx.now.getTime()) {
      skipped++;
      return;
    }
    lead.followUpDate = scheduleFollowUpWhen_(ctx, lead, status);
    saveLead_(lead);
    updated++;
  });

  var zone = 'Europe/Zurich';
  var w = Number(Utilities.formatDate(ctx.now, zone, 'u'));
  var weekendNote =
    !ctx.settings.sendOnWeekends && (w === 6 || w === 7)
      ? '\n\nToday is weekend in Switzerland — sends start Monday 9:00–20:00 (Country timezone).'
      : '\n\nIf Country = Switzerland: send only Mon–Fri 9:00–20:00 local.';

  ui.alert(
    'Prepared ' +
      updated +
      ' lead(s) for the next follow-up (updated Follow-up Date on sheet).\n' +
      'Skipped ' +
      skipped +
      ' (not due yet or missing sender/thread).' +
      weekendNote +
      '\n\n1. Outreach → Fix Senders tab columns\n' +
      '2. Authorize sender if AuthStatus is not Authorized\n' +
      '3. Outreach → Run one slot now (in the send window)\n' +
      '4. Install trigger if not already\n\n' +
      'Note: Refresh Outreach menu only rebuilds the menu; it does not change dates.'
  );
}
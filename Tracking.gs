/**
 * Email open pixel, UTM on links, and sender open-rate counters.
 */

var UTM_QUERY =
  'utm_source=outreach&utm_medium=email&utm_campaign=gmail-automation';

var TRANSPARENT_GIF_BYTES = Utilities.base64Decode(
  'R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7'
);

function webAppExecUrl_() {
  try {
    var url = ScriptApp.getService().getUrl();
    if (url) return url;
  } catch (err) {
    /* not deployed yet */
  }
  return 'https://script.google.com/macros/s/' + ScriptApp.getScriptId() + '/exec';
}

function openTrackingKey_(leadId, stage) {
  var salt =
    PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') ||
    ScriptApp.getScriptId();
  var raw = salt + '|' + String(leadId || '') + '|' + String(stage || 'initial');
  var dig = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
  return Utilities.base64EncodeWebSafe(dig).replace(/[^a-zA-Z0-9]/g, '').slice(0, 14);
}

function verifyOpenKey_(leadId, stage, key) {
  if (!leadId || !key) return false;
  return openTrackingKey_(leadId, stage) === String(key || '').trim();
}

function buildOpenTrackingUrl_(leadId, stage) {
  var base = webAppExecUrl_();
  var join = base.indexOf('?') >= 0 ? '&' : '?';
  return (
    base +
    join +
    't=open&lid=' +
    encodeURIComponent(leadId) +
    '&st=' +
    encodeURIComponent(stage) +
    '&k=' +
    encodeURIComponent(openTrackingKey_(leadId, stage))
  );
}

function appendUtmToUrl_(url) {
  var u = String(url || '').trim();
  if (!/^https?:\/\//i.test(u)) return u;
  if (/utm_source=/i.test(u)) return u;
  return u + (u.indexOf('?') >= 0 ? '&' : '?') + UTM_QUERY;
}

function appendUtmToAllLinks_(text) {
  var source = String(text || '');
  if (!source) return source;
  var looksLikeHtml = /<\/?[a-z][\s\S]*>/i.test(source);
  if (looksLikeHtml) {
    return source.replace(/\bhref\s*=\s*("([^"]*)"|'([^']*)')/gi, function (full, _q, d1, d2) {
      var url = (d1 != null ? d1 : d2) || '';
      var updated = appendUtmToUrl_(url);
      if (updated === url) return full;
      return 'href="' + updated.replace(/"/g, '&quot;') + '"';
    });
  }
  return source.replace(/https?:\/\/[^\s<>"']+/gi, function (url) {
    return appendUtmToUrl_(url);
  });
}

function prepareOutreachBodyHtml_(personalizedBody, token, leadId, stage) {
  var withUtm = appendUtmToAllLinks_(personalizedBody);
  var pixelUrl = leadId ? buildOpenTrackingUrl_(leadId, stage) : '';
  return htmlBody_(withUtm, token, pixelUrl);
}

function transparentGifResponse_() {
  return ContentService.createBinaryOutput(TRANSPARENT_GIF_BYTES).setMimeType(
    ContentService.MimeType.GIF
  );
}

function handleOpenTrackingRequest_(params) {
  var leadId = String((params && params.lid) || '').trim();
  var stage = String((params && params.st) || 'initial').trim();
  var key = String((params && params.k) || '').trim();
  if (leadId && verifyOpenKey_(leadId, stage, key)) {
    try {
      recordEmailOpen_(leadId, stage);
    } catch (err) {
      Logger.log('Open tracking failed: ' + (err.message || err));
    }
  }
  return transparentGifResponse_();
}

function openDedupePropertyKey_(leadId, stage) {
  return 'OPEN_LOGGED:' + leadId + ':' + stage;
}

function recordEmailOpen_(leadId, stage) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;
  try {
    var props = PropertiesService.getScriptProperties();
    var dedupe = openDedupePropertyKey_(leadId, stage);
    if (props.getProperty(dedupe)) return;

    var leads = loadLeads_();
    var lead = null;
    for (var i = 0; i < leads.length; i++) {
      if (leads[i].leadId === leadId) {
        lead = leads[i];
        break;
      }
    }
    if (!lead) return;

    props.setProperty(dedupe, String(Date.now()));
    var now = new Date();
    lead.openStatus = 'Opened';
    if (!lead.openedAt) lead.openedAt = now;
    saveLead_(lead);

    var senderEmail = lead.senderEmail;
    if (senderEmail) {
      var senders = loadSenders_();
      for (var s = 0; s < senders.length; s++) {
        if (senders[s].email.toLowerCase() === String(senderEmail).toLowerCase()) {
          senders[s].emailsOpened = (Number(senders[s].emailsOpened) || 0) + 1;
          senders[s].openRate = formatOpenRate_(senders[s]);
          saveSender_(senders[s]);
          break;
        }
      }
    }
    appendLog_(leadId, 'Opened', senderEmail || '', 'Stage: ' + stage);
  } finally {
    lock.releaseLock();
  }
}

function formatOpenRate_(sender) {
  var sent = Number(sender.emailsSent) || 0;
  var opened = Number(sender.emailsOpened) || 0;
  if (!sent) return '0%';
  return Math.round((opened / sent) * 1000) / 10 + '%';
}

function recalculateSenderOpenStats_() {
  ensureTrackingColumns_();
  var leads = loadLeads_();
  var senders = loadSenders_();
  var openedBySender = {};

  leads.forEach(function (lead) {
    if (String(lead.openStatus || '').toLowerCase() !== 'opened' || !lead.senderEmail) return;
    var key = lead.senderEmail.toLowerCase();
    openedBySender[key] = (openedBySender[key] || 0) + 1;
  });

  senders.forEach(function (sender) {
    var key = sender.email.toLowerCase();
    if (openedBySender[key] !== undefined) sender.emailsOpened = openedBySender[key];
    sender.openRate = formatOpenRate_(sender);
    saveSender_(sender);
  });
  SpreadsheetApp.getUi().alert(
    'Updated EmailsOpened from Leads Open Status.\nEmailsSent still increases each time the worker sends mail.'
  );
}
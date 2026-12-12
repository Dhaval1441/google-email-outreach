/**
 * Transactional send via provider HTTP APIs (Brevo/Sendinblue, SendGrid, Mailgun).
 * Apps Script cannot open raw SMTP sockets; use the SMTP/API key from the provider.
 */

var SMTP_PRESETS = {
  brevo: {
    label: 'Brevo (Sendinblue)',
    apiUrl: 'https://api.brevo.com/v3/smtp/email',
    authHeader: 'api-key',
    hint: 'Use your Brevo SMTP key or v3 API key (SMTP & API tab).'
  },
  sendgrid: {
    label: 'SendGrid',
    apiUrl: 'https://api.sendgrid.com/v3/mail/send',
    authHeader: 'Authorization',
    authPrefix: 'Bearer ',
    hint: 'Create an API key with Mail Send permission.'
  },
  mailgun: {
    label: 'Mailgun (API)',
    apiUrl: '', // set per domain in send
    authHeader: 'Authorization',
    authPrefix: 'Basic ',
    hint: 'Enter API key; domain asked separately (e.g. mg.yourdomain.com).'
  },
  custom: {
    label: 'Custom HTTP JSON endpoint',
    apiUrl: '',
    hint: 'POST JSON {fromEmail,fromName,to[],subject,html} to your URL; optional API key.'
  }
};

function smtpPropertyKey_(email) {
  return 'SMTP_CFG:' + String(email || '').trim().toLowerCase();
}

function saveSmtpCredentials_(email, config) {
  PropertiesService.getScriptProperties().setProperty(
    smtpPropertyKey_(email),
    JSON.stringify(config)
  );
}

function loadSmtpCredentials_(email) {
  var raw = PropertiesService.getScriptProperties().getProperty(smtpPropertyKey_(email));
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

function hasSmtpCredentials_(email) {
  var cfg = loadSmtpCredentials_(email);
  return !!(cfg && cfg.apiKey);
}

function senderUsesSmtp_(sender) {
  return sender && String(sender.transport || '').toLowerCase() === 'smtp';
}

function smtpSenderReady_(sender) {
  if (!senderUsesSmtp_(sender)) return false;
  return String(sender.authStatus || '').toLowerCase() === 'smtp ready' && hasSmtpCredentials_(sender.email);
}

/**
 * Menu wizard: add a row on Senders + store API key in script properties.
 */
function addSmtpSenderWizard() {
  var ui = SpreadsheetApp.getUi();
  var choice = ui.prompt(
    'Add SMTP / API sender',
    'Credentials are saved in script properties (not on the sheet).\n\n' +
      'Type a service id:\n' +
      '  brevo — Brevo / Sendinblue (SMTP key or v3 API key)\n' +
      '  sendgrid — SendGrid API key\n' +
      '  mailgun — Mailgun API key + domain\n' +
      '  custom — your HTTPS JSON mail endpoint\n\n' +
      'Default: brevo',
    ui.ButtonSet.OK_CANCEL
  );
  if (choice.getSelectedButton() !== ui.Button.OK) return;
  var service = String(choice.getResponseText() || 'brevo')
    .trim()
    .toLowerCase() || 'brevo';
  if (!SMTP_PRESETS[service]) {
    ui.alert('Unknown provider. Use brevo, sendgrid, mailgun, or custom.');
    return;
  }

  var preset = SMTP_PRESETS[service];
  var emailResult = ui.prompt('From email', 'Verified sender address at ' + preset.label + ':', ui.ButtonSet.OK_CANCEL);
  if (emailResult.getSelectedButton() !== ui.Button.OK) return;
  var email = String(emailResult.getResponseText() || '').trim().toLowerCase();
  if (!isEmailAddress_(email)) {
    ui.alert('Enter a valid from email.');
    return;
  }

  var nameResult = ui.prompt(
    'Display name',
    'Name recipients see (e.g. your company):',
    ui.ButtonSet.OK_CANCEL
  );
  if (nameResult.getSelectedButton() !== ui.Button.OK) return;
  var displayName = String(nameResult.getResponseText() || '').trim() || email.split('@')[0];

  var keyResult = ui.prompt(
    'API / SMTP key',
    preset.hint + '\n\nPaste key here (stored in script properties only):',
    ui.ButtonSet.OK_CANCEL
  );
  if (keyResult.getSelectedButton() !== ui.Button.OK) return;
  var apiKey = String(keyResult.getResponseText() || '').trim();
  if (!apiKey) {
    ui.alert('API key cannot be empty.');
    return;
  }

  var config = { service: service, apiKey: apiKey, fromEmail: email, fromName: displayName };

  if (service === 'mailgun') {
    var dom = ui.prompt('Mailgun domain', 'e.g. mg.yourdomain.com', ui.ButtonSet.OK_CANCEL);
    if (dom.getSelectedButton() !== ui.Button.OK) return;
    config.mailgunDomain = String(dom.getResponseText() || '').trim();
    if (!config.mailgunDomain) {
      ui.alert('Mailgun domain is required.');
      return;
    }
  }

  if (service === 'custom') {
    var urlR = ui.prompt('Custom API URL', 'HTTPS endpoint that accepts JSON mail payload', ui.ButtonSet.OK_CANCEL);
    if (urlR.getSelectedButton() !== ui.Button.OK) return;
    config.customUrl = String(urlR.getResponseText() || '').trim();
    if (!/^https:\/\//i.test(config.customUrl)) {
      ui.alert('Custom URL must start with https://');
      return;
    }
  }

  saveSmtpCredentials_(email, config);

  var settings = getSettings();
  var sender = ensureSender_(email);
  sender.displayName = displayName;
  sender.transport = 'smtp';
  sender.smtpService = service;
  sender.active = true;
  sender.authStatus = 'SMTP ready';
  sender.inboxPageToken = '';
  sender.syncQuery = '';
  sender.dailyLimit = sender.dailyLimit || settings.dailyLimitDefault;
  saveSender_(sender);

  ui.alert(
    'SMTP sender added:\n' +
      email +
      ' (' +
      preset.label +
      ')\n\nAssign this address in Leads → Sender Email, or leave blank to rotate with other active senders.\n\n' +
      'Reply detection uses Gmail OAuth senders only; SMTP sends still track opens via the pixel.'
  );
}

function smtpSendForSender_(sender, toEmails, subject, htmlContent, options) {
  options = options || {};
  var cfg = loadSmtpCredentials_(sender.email);
  if (!cfg || !cfg.apiKey) {
    return { ok: false, type: 'auth', message: 'Missing SMTP/API credentials for ' + sender.email };
  }
  var service = String(cfg.service || sender.smtpService || 'brevo').toLowerCase();
  if (service === 'brevo') return brevoApiSend_(cfg, sender, toEmails, subject, htmlContent, options);
  if (service === 'sendgrid') return sendgridApiSend_(cfg, sender, toEmails, subject, htmlContent, options);
  if (service === 'mailgun') return mailgunApiSend_(cfg, sender, toEmails, subject, htmlContent, options);
  if (service === 'custom') return customApiSend_(cfg, sender, toEmails, subject, htmlContent, options);
  return { ok: false, type: 'other', message: 'Unknown SMTP service: ' + service };
}

function brevoApiSend_(cfg, sender, toEmails, subject, htmlContent, options) {
  var payload = {
    sender: {
      name: sender.displayName || cfg.fromName || sender.email,
      email: sender.email
    },
    to: toEmails.map(function (e) {
      return { email: e };
    }),
    subject: subject,
    htmlContent: htmlContent,
    headers: {
      'X-Outreach-Token': options.token || ''
    }
  };
  if (options.inReplyTo) {
    payload.headers['In-Reply-To'] = options.inReplyTo;
    payload.headers.References = options.references || options.inReplyTo;
  }
  appendSmtpCc_(payload, options.cc, 'brevo');
  return httpMailSend_(
    'https://api.brevo.com/v3/smtp/email',
    { 'api-key': cfg.apiKey, 'Content-Type': 'application/json' },
    payload,
    'brevo'
  );
}

function appendSmtpCc_(payload, ccEmails, provider) {
  if (!ccEmails || !ccEmails.length) return;
  if (provider === 'brevo') {
    payload.cc = ccEmails.map(function (e) {
      return { email: e };
    });
    return;
  }
  if (provider === 'sendgrid') {
    if (!payload.personalizations || !payload.personalizations.length) {
      payload.personalizations = [{}];
    }
    payload.personalizations[0].cc = ccEmails.map(function (e) {
      return { email: e };
    });
    return;
  }
  if (provider === 'mailgun') {
    payload._cc = ccEmails.join(',');
    return;
  }
  if (provider === 'custom') {
    payload.cc = ccEmails;
  }
}

function sendgridApiSend_(cfg, sender, toEmails, subject, htmlContent, options) {
  var payload = {
    personalizations: [{ to: toEmails.map(function (e) { return { email: e }; }) }],
    from: { email: sender.email, name: sender.displayName || '' },
    subject: subject,
    content: [{ type: 'text/html', value: htmlContent }],
    headers: { 'X-Outreach-Token': options.token || '' }
  };
  if (options.inReplyTo) {
    payload.headers['In-Reply-To'] = options.inReplyTo;
  }
  appendSmtpCc_(payload, options.cc, 'sendgrid');
  return httpMailSend_(
    'https://api.sendgrid.com/v3/mail/send',
    { Authorization: 'Bearer ' + cfg.apiKey, 'Content-Type': 'application/json' },
    payload,
    'sendgrid'
  );
}

function mailgunApiSend_(cfg, sender, toEmails, subject, htmlContent, options) {
  var domain = cfg.mailgunDomain;
  if (!domain) return { ok: false, type: 'other', message: 'Mailgun domain not configured' };
  var form = {
    from: (sender.displayName ? sender.displayName + ' ' : '') + '<' + sender.email + '>',
    to: toEmails.join(','),
    subject: subject,
    html: htmlContent
  };
  if (options.token) form['h:X-Outreach-Token'] = options.token;
  if (options.cc && options.cc.length) form.cc = options.cc.join(',');
  var url = 'https://api.mailgun.net/v3/' + domain + '/messages';
  var auth = Utilities.base64Encode('api:' + cfg.apiKey);
  try {
    var res = UrlFetchApp.fetch(url, {
      method: 'post',
      headers: { Authorization: 'Basic ' + auth },
      payload: form,
      muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    if (code >= 200 && code < 300) {
      var body = res.getContentText();
      var id = '';
      try {
        id = JSON.parse(body).id || '';
      } catch (e) {
        id = body.slice(0, 80);
      }
      return { ok: true, data: { threadId: 'smtp:mailgun:' + id, id: id } };
    }
    return { ok: false, type: 'other', message: 'Mailgun HTTP ' + code + ': ' + res.getContentText().slice(0, 200) };
  } catch (err) {
    return { ok: false, type: 'other', message: err.message || String(err) };
  }
}

function customApiSend_(cfg, sender, toEmails, subject, htmlContent, options) {
  var payload = {
    fromEmail: sender.email,
    fromName: sender.displayName || '',
    to: toEmails,
    subject: subject,
    html: htmlContent,
    token: options.token || '',
    cc: options.cc || []
  };
  var headers = { 'Content-Type': 'application/json' };
  if (cfg.apiKey) headers['Authorization'] = 'Bearer ' + cfg.apiKey;
  return httpMailSend_(cfg.customUrl, headers, payload, 'custom');
}

function httpMailSend_(url, headers, payload, provider) {
  try {
    var res = UrlFetchApp.fetch(url, {
      method: 'post',
      headers: headers,
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    if (code >= 200 && code < 300) {
      var msgId = provider + '-' + Utilities.getUuid();
      return { ok: true, data: { threadId: 'smtp:' + msgId, id: msgId } };
    }
    return {
      ok: false,
      type: code === 401 || code === 403 ? 'auth' : 'other',
      message: provider + ' HTTP ' + code + ': ' + res.getContentText().slice(0, 250)
    };
  } catch (err) {
    return { ok: false, type: 'other', message: err.message || String(err) };
  }
}
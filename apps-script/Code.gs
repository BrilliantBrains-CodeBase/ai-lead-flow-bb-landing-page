/**
 * AI Lead Flow landing page: saves form submissions to a Google Sheet.
 *
 * SETUP
 *  1. Create a Google Sheet, then Extensions > Apps Script. Replace Code.gs with this file.
 *  2. Project Settings > Script properties, add either or both:
 *       CHAT_WEBHOOK_URL  Google Chat space webhook, for a message per lead
 *       NOTIFY_EMAIL      for an email per lead (comma-separate several addresses)
 *     Keep the webhook URL out of this file: the repo is public, and anyone who has
 *     the URL can post in the space.
 *  3. Select `setup` in the toolbar, click Run, and approve the permissions.
 *     Then run `testNotifications` to send a sample alert.
 *  4. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *  5. Put the /exec URL in form-config.js at the root of the site.
 *
 * After editing this script: Deploy > Manage deployments > Edit > New version.
 * That keeps the same URL; "New deployment" would create a different one.
 */

var SHEET_NAME = 'Leads';
var HEADERS = ['Submitted at', 'Name', 'Company', 'WhatsApp', 'Industry',
  'Company size', 'Needs', 'Consent', 'Request ID'];
var REQUEST_ID_COLUMN = HEADERS.indexOf('Request ID') + 1;

/** Run once from the editor. Safe to run again. */
function setup() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', spreadsheet.getId());
  getLeadsSheet_(spreadsheet);
  Logger.log('Ready. Remaining email quota today: ' + MailApp.getRemainingDailyQuota());
}

/** Run from the editor to check the alerts. Nothing is saved to the sheet. */
function testNotifications() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CHAT_WEBHOOK_URL') && !props.getProperty('NOTIFY_EMAIL')) {
    throw new Error('Add CHAT_WEBHOOK_URL or NOTIFY_EMAIL in Script properties first.');
  }
  notify_({ name: 'Test lead', company: 'Please ignore', phone: '+971 50 000 0000',
    industry: 'IT', size: '1–10', needs: 'Outreach, Ads' });
  Logger.log('Done. Any failure is listed above.');
}

/** Opening the /exec URL in a browser shows whether the deployment is live. */
function doGet() {
  return json_({ ok: true, service: 'lead-form' });
}

function doPost(e) {
  try {
    var lead = parseLead_(e);
    var isNew = saveLead_(lead);
    if (isNew) notify_(lead);
    return json_({ ok: true });
  } catch (err) {
    if (err && err.isValidation) return json_({ ok: false, error: err.message });
    console.error(err && err.stack ? err.stack : err);
    return json_({ ok: false, error: 'Your enquiry could not be saved. Please try again.' });
  }
}

function parseLead_(e) {
  var raw = e && e.postData && e.postData.contents;
  if (!raw || raw.length > 10000) throw invalid_('Invalid submission.');

  var data;
  try { data = JSON.parse(raw); } catch (_) { throw invalid_('Invalid submission.'); }
  if (!data || typeof data !== 'object') throw invalid_('Invalid submission.');

  var lead = {
    name: field_(data.name, 100, 'Enter your name.'),
    company: field_(data.company, 160, 'Enter your company name.'),
    phone: field_(data.phone, 23, 'Enter your WhatsApp number with the country code.'),
    industry: field_(data.industry, 60, 'Select your industry.'),
    size: field_(data.size, 20, 'Select your company size.'),
    requestId: field_(data.requestId, 36, 'Invalid submission.')
  };

  var digits = lead.phone.replace(/\D/g, '').length;
  if (!/^\+[0-9\s()\-]{8,22}$/.test(lead.phone) || digits < 8 || digits > 15) {
    throw invalid_('Enter your WhatsApp number with the country code.');
  }
  if (!/^[0-9a-f\-]{36}$/i.test(lead.requestId)) throw invalid_('Invalid submission.');
  if (!Array.isArray(data.needs) || !data.needs.length || data.needs.length > 10) {
    throw invalid_('Choose at least one service.');
  }
  lead.needs = data.needs.map(function (need) {
    return field_(need, 50, 'Choose at least one service.');
  }).join(', ');
  if (data.consent !== true) throw invalid_('Consent is required.');
  return lead;
}

/** Returns false when this request was already saved (a retry after a lost response). */
function saveLead_(lead) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!id) throw new Error('SPREADSHEET_ID is missing: run setup() once from the editor.');
    var sheet = getLeadsSheet_(SpreadsheetApp.openById(id));
    var lastRow = sheet.getLastRow();

    if (lastRow > 1) {
      var match = sheet.getRange(2, REQUEST_ID_COLUMN, lastRow - 1, 1)
        .createTextFinder(lead.requestId).matchEntireCell(true).findNext();
      if (match) return false;
    }

    sheet.getRange(lastRow + 1, 1, 1, HEADERS.length).setValues([[
      new Date(), text_(lead.name), text_(lead.company), text_(lead.phone),
      text_(lead.industry), text_(lead.size), text_(lead.needs), 'Yes', text_(lead.requestId)
    ]]);
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

function getLeadsSheet_(spreadsheet) {
  var sheet = spreadsheet.getSheetByName(SHEET_NAME) || spreadsheet.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** The lead is already saved by now, so a failed alert must not fail the request. */
function notify_(lead) {
  [sendChat_, sendEmail_].forEach(function (send) {
    try {
      send(lead);
    } catch (err) {
      console.error('Lead alert failed: ' + err);
    }
  });
}

function sendChat_(lead) {
  var url = PropertiesService.getScriptProperties().getProperty('CHAT_WEBHOOK_URL');
  if (!url) return;
  // Chat reads <...> as mentions and links, so a visitor could otherwise ping <users/all>.
  var text = '*New lead: AI Lead Flow*\n' + leadLines_(lead).join('\n').replace(/[<>]/g, '');
  var response = UrlFetchApp.fetch(url.trim(), {
    method: 'post',
    contentType: 'application/json; charset=UTF-8',
    payload: JSON.stringify({ text: text }),
    muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) {
    throw new Error('Google Chat returned ' + response.getResponseCode() + ': ' +
      response.getContentText().slice(0, 300));
  }
}

function sendEmail_(lead) {
  var to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
  if (!to) return;
  MailApp.sendEmail({
    to: to,
    subject: 'New lead: ' + lead.name + ' (' + lead.company + ')',
    body: leadLines_(lead).join('\n')
  });
}

function leadLines_(lead) {
  return [
    'Name: ' + lead.name,
    'Company: ' + lead.company,
    'WhatsApp: ' + lead.phone,
    'Chat: https://wa.me/' + lead.phone.replace(/\D/g, ''),
    'Industry: ' + lead.industry,
    'Company size: ' + lead.size,
    'Needs: ' + lead.needs
  ];
}

function field_(value, max, message) {
  var clean = typeof value === 'string' ? value.replace(/[\x00-\x1f\x7f]+/g, ' ').trim() : '';
  if (!clean || clean.length > max) throw invalid_(message);
  return clean;
}

/**
 * A leading apostrophe makes Sheets store plain text. It keeps the "+" on phone numbers,
 * stops sizes such as 1–10 becoming dates, and stops input being run as a formula.
 */
function text_(value) {
  return "'" + value;
}

function invalid_(message) {
  var err = new Error(message);
  err.isValidation = true;
  return err;
}

function json_(body) {
  return ContentService.createTextOutput(JSON.stringify(body))
    .setMimeType(ContentService.MimeType.JSON);
}

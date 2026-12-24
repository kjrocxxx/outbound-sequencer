/**
 * Outbound Sequencer — Single-file Google Apps Script
 *
 * HubSpot Dynamic List -> Google Sheets -> Gmail -> HubSpot Contact activity
 *
 * IMPORTANT:
 * - DRY_RUN defaults to TRUE.
 * - The script never spoofs sales@example.com.
 * - Add HUBSPOT_PRIVATE_APP_TOKEN to Script Properties.
 * - Run initializeProject() first.
 *
 * The sections below are combined from the modular production version.
 */


// ==============================================================================
// BEGIN Config.gs
// ==============================================================================

/**
 * Config.gs
 * Configuration reader + secret helpers.
 */
const SHEET_NAMES = {
  CONFIG: 'Config',
  PROSPECTS: 'Prospects',
  LOGS: 'Logs',
  SEQUENCE_STEPS: 'SequenceSteps',
  DASHBOARD: 'Dashboard',
  DEBUG_LOG: 'DebugLog'
};

const CONFIG_DEFAULTS = {
  HUBSPOT_LIST_ID: '',
  HUBSPOT_SYNC_ENABLED: true,
  HUBSPOT_SYNC_INTERVAL_MINUTES: 60,
  HUBSPOT_CREATE_MISSING_SHEET_ROWS: true,
  HUBSPOT_PORTAL_ID: '',
  HUBSPOT_CREATE_CONTACTS: false,

  STOP_SEQUENCE_IF_REMOVED_FROM_LIST: false,
  REQUIRE_LIST_MEMBERSHIP_FOR_FOLLOWUPS: false,

  SENDER_EMAIL: 'sales@example.com',
  SENDER_NAME: 'Sales Team',
  REPLY_TO_EMAIL: 'sales@example.com',
  SIGNATURE: '',

  DAILY_SEND_LIMIT: 25,
  MIN_DELAY_BETWEEN_EMAILS_SECONDS: 5,
  MAX_EXECUTION_TIME_SECONDS: 240,
  DRY_RUN: true,

  DEFAULT_SEQUENCE_NAME: 'Outbound Sequence',
  SEQUENCE_ENABLED: true,

  HUBSPOT_EXTRA_CONTACT_PROPERTIES: 'linkedin_url',

  HUBSPOT_CREATE_EMAIL_ACTIVITIES: true,
  HUBSPOT_OWNER_ID: '',
  HUBSPOT_SEQUENCE_PROPERTY: '',
  HUBSPOT_SEQUENCE_STEP_PROPERTY: '',
  HUBSPOT_OUTREACH_STATUS_PROPERTY: '',
  HUBSPOT_LAST_OUTREACH_DATE_PROPERTY: '',

  HUBSPOT_BCC_ENABLED: false,
  HUBSPOT_BCC_ADDRESS: '',

  HUBSPOT_SYNC_INTERVAL_ENABLED: true,

  TEST_EMAIL: '',

  UNSUBSCRIBE_KEYWORDS:
    'unsubscribe|remove me|remove my email|stop emailing|stop contacting|do not contact|dont contact me|do not email|dont email me'
};

const BOOLEAN_KEYS = [
  'HUBSPOT_SYNC_ENABLED',
  'HUBSPOT_CREATE_MISSING_SHEET_ROWS',
  'HUBSPOT_CREATE_CONTACTS',
  'STOP_SEQUENCE_IF_REMOVED_FROM_LIST',
  'REQUIRE_LIST_MEMBERSHIP_FOR_FOLLOWUPS',
  'DRY_RUN',
  'SEQUENCE_ENABLED',
  'HUBSPOT_CREATE_EMAIL_ACTIVITIES',
  'HUBSPOT_BCC_ENABLED',
  'HUBSPOT_SYNC_INTERVAL_ENABLED'
];

const NUMBER_KEYS = [
  'HUBSPOT_SYNC_INTERVAL_MINUTES',
  'DAILY_SEND_LIMIT',
  'MIN_DELAY_BETWEEN_EMAILS_SECONDS',
  'MAX_EXECUTION_TIME_SECONDS'
];

function getConfig_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const config = Object.assign({}, CONFIG_DEFAULTS);

  if (sheet && sheet.getLastRow() >= 2) {
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
    rows.forEach(row => {
      const key = String(row[0] || '').trim();
      if (!key) return;
      config[key] = castConfigValue_(key, row[1]);
    });
  }

  BOOLEAN_KEYS.forEach(k => config[k] = castConfigValue_(k, config[k]));
  NUMBER_KEYS.forEach(k => config[k] = castConfigValue_(k, config[k]));
  return config;
}

function castConfigValue_(key, raw) {
  if (raw === '' || raw === null || raw === undefined) {
    return Object.prototype.hasOwnProperty.call(CONFIG_DEFAULTS, key)
      ? CONFIG_DEFAULTS[key] : raw;
  }
  if (BOOLEAN_KEYS.indexOf(key) !== -1) {
    if (typeof raw === 'boolean') return raw;
    return String(raw).trim().toUpperCase() === 'TRUE';
  }
  if (NUMBER_KEYS.indexOf(key) !== -1) {
    const n = Number(raw);
    return isFinite(n) ? n : CONFIG_DEFAULTS[key];
  }
  return raw;
}

function getHubSpotToken_() {
  const token = PropertiesService.getScriptProperties()
    .getProperty('HUBSPOT_PRIVATE_APP_TOKEN');
  if (!token) {
    throw new Error(
      'HUBSPOT_PRIVATE_APP_TOKEN is missing from Script Properties.'
    );
  }
  return token;
}

// END Config.gs

// ==============================================================================
// BEGIN Utils.gs
// ==============================================================================

/**
 * Utils.gs
 * Sheet schema, shared helpers, logging, template rendering.
 */
const PCOL = {
  PROSPECT_ID: 1,
  HUBSPOT_CONTACT_ID: 2,
  HS_LIST_MEMBER: 3,
  HS_LIST_LAST_SEEN_AT: 4,
  FIRST_NAME: 5,
  LAST_NAME: 6,
  EMAIL: 7,
  COMPANY: 8,
  STATUS: 9,
  SEQUENCE: 10,
  CURRENT_STEP: 11,
  LAST_SENT_AT: 12,
  NEXT_SEND_AT: 13,
  THREAD_ID: 14,
  REPLY_DETECTED: 15,
  UNSUBSCRIBED: 16,
  DO_NOT_CONTACT: 17,
  HUBSPOT_CONTACT_URL: 18,
  LAST_HS_ACTIVITY_ID: 19,
  LAST_ERROR: 20,
  CREATED_AT: 21,
  UPDATED_AT: 22,
  RETRY_COUNT: 23,
  LAST_ATTEMPT_AT: 24,
  HUBSPOT_LIST_LAST_SYNC_AT: 25
};

const PROSPECTS_HEADER = [
  'Prospect ID', 'HubSpot Contact ID', 'HubSpot List Member',
  'HubSpot List Last Seen At', 'First Name', 'Last Name', 'Email', 'Company',
  'Status', 'Sequence', 'Current Step', 'Last Sent At', 'Next Send At',
  'Thread ID', 'Reply Detected', 'Unsubscribed', 'Do Not Contact',
  'HubSpot Contact URL', 'Last HubSpot Activity ID', 'Last Error',
  'Created At', 'Updated At', 'Retry Count', 'Last Attempt At',
  'HubSpot List Last Sync At'
];

const LOGS_HEADER = [
  'Timestamp', 'Prospect ID', 'HubSpot Contact ID', 'Email', 'Action',
  'Sequence', 'Sequence Step', 'Subject', 'Gmail Thread ID',
  'Gmail Message ID', 'HubSpot Activity ID', 'Status', 'Error', 'Execution ID'
];

const SEQUENCE_STEPS_HEADER = [
  'Sequence', 'Step', 'Delay Days After Previous Step',
  'Subject Template', 'Body Template (plain text; {{FirstName}}, {{LastName}}, {{Company}}, {{Email}}, {{signature}})'
];

const STATUS = {
  READY: 'READY',
  ACTIVE: 'ACTIVE',
  REPLIED: 'REPLIED',
  COMPLETED: 'COMPLETED',
  UNSUBSCRIBED: 'UNSUBSCRIBED',
  DO_NOT_CONTACT: 'DO_NOT_CONTACT',
  ERROR: 'ERROR',
  PAUSED: 'PAUSED'
};

function initializeProject() {
  const started = new Date();
  debugLog_('INIT_START', 'Starting initialization. No HubSpot API calls are made by this function.');

  try {
    debugLog_('INIT_STEP', 'Getting active spreadsheet');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) throw new Error('No active spreadsheet found. Open the bound Google Sheet and run initializeProject() from Apps Script.');
    debugLog_('INIT_STEP', 'Spreadsheet: ' + ss.getName());

    debugLog_('INIT_STEP', 'Creating/repairing Prospects sheet');
    ensureSheet_(ss, SHEET_NAMES.PROSPECTS, PROSPECTS_HEADER);

    debugLog_('INIT_STEP', 'Creating/repairing Logs sheet');
    ensureSheet_(ss, SHEET_NAMES.LOGS, LOGS_HEADER);

    debugLog_('INIT_STEP', 'Creating/repairing SequenceSteps sheet');
    ensureSheet_(ss, SHEET_NAMES.SEQUENCE_STEPS, SEQUENCE_STEPS_HEADER);

    debugLog_('INIT_STEP', 'Creating/repairing Config sheet');
    const configSheet = ensureSheet_(ss, SHEET_NAMES.CONFIG, ['Key', 'Value']);

    if (configSheet.getLastRow() < 2) {
      debugLog_('INIT_STEP', 'Writing default configuration values');
      const rows = Object.keys(CONFIG_DEFAULTS).map(k => [k, CONFIG_DEFAULTS[k]]);
      configSheet.getRange(2, 1, rows.length, 2).setValues(rows);
      configSheet.autoResizeColumns(1, 2);
    } else {
      debugLog_('INIT_STEP', 'Config already contains values; leaving existing configuration unchanged');
    }

    debugLog_('INIT_STEP', 'Creating/repairing Dashboard sheet');
    ensureSheet_(ss, SHEET_NAMES.DASHBOARD, ['Metric', 'Value']);

    debugLog_('INIT_STEP', 'Creating/repairing DebugLog sheet');
    ensureSheet_(ss, SHEET_NAMES.DEBUG_LOG, ['Timestamp', 'Level', 'Message', 'Execution ID']);

    // Re-log completion after DebugLog exists so the completion record is persisted.
    debugLog_('INIT_COMPLETE', 'Initialization completed successfully in ' + ((new Date() - started) / 1000) + ' seconds.');
    ss.toast('Initialization complete. HubSpot is not required yet.', 'Outbound Sequencer', 5);
  } catch (err) {
    debugLog_('INIT_ERROR', formatError_(err));
    throw err;
  }
}

function debugLog_(level, message) {
  const text = String(message || '');
  console.log('[' + level + '] ' + text);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return;

    let sheet = ss.getSheetByName(SHEET_NAMES.DEBUG_LOG);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAMES.DEBUG_LOG);
      sheet.getRange(1, 1, 1, 4).setValues([['Timestamp', 'Level', 'Message', 'Execution ID']]);
      sheet.setFrozenRows(1);
    }

    sheet.appendRow([new Date(), level, text, getExecutionId_()]);
  } catch (loggingError) {
    console.log('[DEBUG_LOG_FAILURE] ' + formatError_(loggingError));
  }
}

function formatError_(err) {
  if (!err) return 'Unknown error';
  return (err.name ? err.name + ': ' : '') + (err.message || String(err));
}

function ensureSheet_(ss, name, header) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Outbound System')
    .addItem('Initialize / repair sheets', 'initializeProject')
    .addItem('Validate Sender', 'validateSender')
    .addItem('Sync HubSpot list now', 'syncHubSpotContacts')
    .addItem('Send due emails now', 'processDueEmails')
    .addItem('Check for replies now', 'checkForReplies')
    .addItem('Refresh dashboard', 'updateDashboard')
    .addSeparator()
    .addItem('Test Sender', 'testSender')
    .addItem('Test HubSpot', 'testHubSpotConnection')
    .addItem('Run Dry Run', 'runDryRun')
    .addItem('Install / repair triggers', 'setupTriggers')
    .addToUi();
}

function loadProspects_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(SHEET_NAMES.PROSPECTS);

  if (!sheet || sheet.getLastRow() < 2) {
    return { sheet: sheet, rows: [], byContactId: {}, byEmail: {} };
  }

  const n = sheet.getLastRow() - 1;
  const values = sheet.getRange(2, 1, n, PROSPECTS_HEADER.length).getValues();
  const byContactId = {};
  const byEmail = {};

  const rows = values.map((row, i) => {
    const record = { rowNumber: i + 2, values: row };
    const cid = String(row[PCOL.HUBSPOT_CONTACT_ID - 1] || '').trim();
    const email = normalizeEmail_(row[PCOL.EMAIL - 1]);

    if (cid) byContactId[cid] = record;
    if (email) byEmail[email] = record;

    return record;
  });

  return { sheet: sheet, rows: rows, byContactId: byContactId, byEmail: byEmail };
}

function getCell_(row, col) {
  return row.values[col - 1];
}

function setCell_(row, col, value) {
  row.values[col - 1] = value;
}

function flushRow_(sheet, row) {
  sheet.getRange(row.rowNumber, 1, 1, PROSPECTS_HEADER.length)
    .setValues([row.values]);
}

function nextProspectId_() {
  return 'P' + Utilities.getUuid().split('-')[0].toUpperCase();
}

function appendLog_(action, fields) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(SHEET_NAMES.LOGS);
  if (!sheet) return;

  sheet.appendRow([
    new Date(),
    fields.prospectId || '',
    fields.hubspotContactId || '',
    fields.email || '',
    action,
    fields.sequence || '',
    fields.step !== undefined ? fields.step : '',
    fields.subject || '',
    fields.threadId || '',
    fields.messageId || '',
    fields.hubspotActivityId || '',
    fields.status || '',
    fields.error || '',
    getExecutionId_()
  ]);
}

let _executionId = null;
function getExecutionId_() {
  if (!_executionId) _executionId = Utilities.getUuid();
  return _executionId;
}

function buildHubSpotContactUrl_(portalId, contactId) {
  if (!portalId || !contactId) return '';
  return 'https://app.hubspot.com/contacts/' + encodeURIComponent(portalId) +
    '/record/0-1/' + encodeURIComponent(contactId);
}

function isTruthy_(value) {
  if (typeof value === 'boolean') return value;
  return String(value).trim().toUpperCase() === 'TRUE';
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function fillTemplate_(template, row, config) {
  const map = {
    FirstName: getCell_(row, PCOL.FIRST_NAME) || '',
    LastName: getCell_(row, PCOL.LAST_NAME) || '',
    Company: getCell_(row, PCOL.COMPANY) || '',
    Email: getCell_(row, PCOL.EMAIL) || '',
    signature: config.SIGNATURE || ''
  };

  return String(template || '').replace(/\{\{(\w+)\}\}/g, function(m, key) {
    return Object.prototype.hasOwnProperty.call(map, key) ? map[key] : m;
  });
}

function parseDate_(value) {
  if (!value) return null;
  const d = value instanceof Date ? new Date(value.getTime()) : new Date(value);
  return isNaN(d.getTime()) ? null : d;
}

function addDays_(date, days) {
  const d = new Date(date.getTime());
  d.setDate(d.getDate() + Number(days || 0));
  return d;
}

function getSpreadsheetTimezone_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() ||
    Session.getScriptTimeZone() || 'Asia/Kolkata';
}

function startOfToday_(now) {
  const tz = getSpreadsheetTimezone_();
  const dateText = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  return new Date(dateText + 'T00:00:00');
}

function countSentToday_(rows, now) {
  const start = startOfToday_(now).getTime();

  return rows.reduce(function(count, row) {
    const d = parseDate_(getCell_(row, PCOL.LAST_SENT_AT));
    return count + (d && d.getTime() >= start ? 1 : 0);
  }, 0);
}

function sanitizeForLog_(value) {
  return String(value || '').replace(/\s+/g, ' ').trim().substring(0, 500);
}

function validateRequiredSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  [
    SHEET_NAMES.CONFIG,
    SHEET_NAMES.PROSPECTS,
    SHEET_NAMES.LOGS,
    SHEET_NAMES.SEQUENCE_STEPS
  ].forEach(name => {
    if (!ss.getSheetByName(name)) {
      throw new Error(
        'Missing sheet "' + name + '". Run Initialize / repair sheets first.'
      );
    }
  });
}

// END Utils.gs

// ==============================================================================
// BEGIN HubSpotClient.gs
// ==============================================================================

/**
 * HubSpotClient.gs
 * Current HubSpot Lists + CRM Contacts + Email Activities API wrappers.
 */
const HUBSPOT_API_BASE = 'https://api.hubapi.com';
const HUBSPOT_LISTS_API_VERSION = '2026-03';
const HUBSPOT_EMAILS_API_VERSION = '2026-03';
const HUBSPOT_EMAIL_TO_CONTACT_ASSOCIATION_TYPE_ID = 198;

function hubspotRequest_(method, path, payload) {
  const token = getHubSpotToken_();

  const options = {
    method: method,
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  };

  if (payload !== undefined) {
    options.payload = JSON.stringify(payload);
  }

  const url = HUBSPOT_API_BASE + path;
  const maxAttempts = 5;
  let lastText = '';

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    const response = UrlFetchApp.fetch(url, options);
    const code = response.getResponseCode();
    lastText = response.getContentText();

    if (code >= 200 && code < 300) {
      if (!lastText) return {};
      try {
        return JSON.parse(lastText);
      } catch (e) {
        return { raw: lastText };
      }
    }

    if (code === 429 || code >= 500) {
      const headers = response.getHeaders();
      const retryAfter = Number(headers['Retry-After'] || headers['retry-after'] || 0);
      const waitMs = retryAfter > 0
        ? Math.min(60000, retryAfter * 1000)
        : Math.min(30000, 1000 * Math.pow(2, attempt - 1));

      Utilities.sleep(waitMs);
      continue;
    }

    throw new Error(
      'HubSpot API ' + method + ' ' + path +
      ' failed (' + code + '): ' + lastText
    );
  }

  throw new Error(
    'HubSpot API ' + method + ' ' + path +
    ' failed after retries: ' + lastText
  );
}

function hubspotGetAllListMemberIds_(listId) {
  const ids = [];
  let after = null;
  const limit = 250;

  do {
    let path = '/crm/lists/' + HUBSPOT_LISTS_API_VERSION + '/' +
      encodeURIComponent(listId) + '/memberships?limit=' + limit;

    if (after) path += '&after=' + encodeURIComponent(after);

    const data = hubspotRequest_('GET', path);

    (data.results || []).forEach(r => {
      if (r.recordId !== undefined && r.recordId !== null) {
        ids.push(String(r.recordId));
      }
    });

    after = data.paging && data.paging.next
      ? data.paging.next.after
      : null;
  } while (after);

  return ids;
}

function hubspotBatchReadContacts_(contactIds, properties) {
  const results = [];
  const chunkSize = 100;

  for (let i = 0; i < contactIds.length; i += chunkSize) {
    const chunk = contactIds.slice(i, i + chunkSize);

    const payload = {
      properties: properties,
      inputs: chunk.map(id => ({ id: String(id) }))
    };

    const data = hubspotRequest_(
      'POST',
      '/crm/v3/objects/contacts/batch/read',
      payload
    );

    (data.results || []).forEach(r => results.push(r));
  }

  return results;
}

function hubspotUpdateContact_(contactId, properties) {
  return hubspotRequest_(
    'PATCH',
    '/crm/v3/objects/contacts/' + encodeURIComponent(contactId),
    { properties: properties }
  );
}

function hubspotLogEmailEngagement_(contactId, opts) {
  const headers = {
    from: {
      email: opts.from || '',
      firstName: opts.fromFirstName || '',
      lastName: opts.fromLastName || ''
    },
    to: [{
      email: opts.to || '',
      firstName: opts.toFirstName || '',
      lastName: opts.toLastName || ''
    }],
    cc: [],
    bcc: []
  };

  const properties = {
    hs_timestamp: opts.timestamp
      ? new Date(opts.timestamp).toISOString()
      : new Date().toISOString(),
    hs_email_direction: 'EMAIL',
    hs_email_status: 'SENT',
    hs_email_subject: opts.subject || '',
    hs_email_text: opts.body || '',
    hs_email_headers: JSON.stringify(headers)
  };

  if (opts.ownerId) {
    properties.hubspot_owner_id = String(opts.ownerId);
  }

  const payload = {
    properties: properties,
    associations: [{
      to: { id: String(contactId) },
      types: [{
        associationCategory: 'HUBSPOT_DEFINED',
        associationTypeId: HUBSPOT_EMAIL_TO_CONTACT_ASSOCIATION_TYPE_ID
      }]
    }]
  };

  const data = hubspotRequest_(
    'POST',
    '/crm/objects/' + HUBSPOT_EMAILS_API_VERSION + '/emails',
    payload
  );

  return data.id || '';
}

function testHubSpotConnection() {
  const config = getConfig_();

  if (!config.HUBSPOT_LIST_ID) {
    throw new Error('Set HUBSPOT_LIST_ID first.');
  }

  const ids = hubspotGetAllListMemberIds_(config.HUBSPOT_LIST_ID);

  const message =
    'HubSpot connection PASSED.\n\n' +
    'List ID: ' + config.HUBSPOT_LIST_ID + '\n' +
    'Current list members: ' + ids.length;

  Logger.log(message);
  SpreadsheetApp.getUi().alert(message);
  return { listId: String(config.HUBSPOT_LIST_ID), memberCount: ids.length };
}

// END HubSpotClient.gs

// ==============================================================================
// BEGIN HubSpotSync.gs
// ==============================================================================

/**
 * HubSpotSync.gs
 * Synchronizes the configured HubSpot Contact List into Prospects.
 *
 * The HubSpot List is the audience source of truth.
 * The Sheet remains the source of truth for sequence state.
 * Sync never sends email.
 */
function syncHubSpotContacts() {
  const config = getConfig_();

  if (!config.HUBSPOT_SYNC_ENABLED) return;
  if (!config.HUBSPOT_LIST_ID) {
    throw new Error('HUBSPOT_LIST_ID is not set.');
  }

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    Logger.log('Another sync/send execution holds the lock. Skipping sync.');
    return;
  }

  try {
    runHubSpotSync_(config);
  } finally {
    lock.releaseLock();
  }
}

function runHubSpotSync_(config) {
  validateRequiredSheets_();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.PROSPECTS);
  const prospectData = loadProspects_();
  const now = new Date();

  const memberIds = hubspotGetAllListMemberIds_(config.HUBSPOT_LIST_ID);
  const memberSet = {};

  memberIds.forEach(id => memberSet[String(id)] = true);

  const extra = String(config.HUBSPOT_EXTRA_CONTACT_PROPERTIES || '')
    .split(',')
    .map(s => s.trim())
    .filter(Boolean);

  const properties = ['firstname', 'lastname', 'email', 'company'].concat(extra);

  const contacts = memberIds.length
    ? hubspotBatchReadContacts_(memberIds, properties)
    : [];

  const newRows = [];
  let created = 0;
  let updated = 0;
  let skippedNoEmail = 0;

  contacts.forEach(contact => {
    const contactId = String(contact.id);
    const props = contact.properties || {};
    const email = normalizeEmail_(props.email);

    if (!email) skippedNoEmail++;

    const existing = prospectData.byContactId[contactId];

    if (existing) {
      setCell_(existing, PCOL.HS_LIST_MEMBER, true);
      setCell_(existing, PCOL.HS_LIST_LAST_SEEN_AT, now);
      setCell_(existing, PCOL.FIRST_NAME, props.firstname || '');
      setCell_(existing, PCOL.LAST_NAME, props.lastname || '');
      setCell_(existing, PCOL.EMAIL, email);
      setCell_(existing, PCOL.COMPANY, props.company || '');
      setCell_(
        existing,
        PCOL.HUBSPOT_CONTACT_URL,
        buildHubSpotContactUrl_(config.HUBSPOT_PORTAL_ID, contactId)
      );
      setCell_(existing, PCOL.HUBSPOT_LIST_LAST_SYNC_AT, now);
      setCell_(existing, PCOL.UPDATED_AT, now);
      updated++;
      return;
    }

    if (!config.HUBSPOT_CREATE_MISSING_SHEET_ROWS) return;

    const row = new Array(PROSPECTS_HEADER.length).fill('');

    row[PCOL.PROSPECT_ID - 1] = nextProspectId_();
    row[PCOL.HUBSPOT_CONTACT_ID - 1] = contactId;
    row[PCOL.HS_LIST_MEMBER - 1] = true;
    row[PCOL.HS_LIST_LAST_SEEN_AT - 1] = now;
    row[PCOL.FIRST_NAME - 1] = props.firstname || '';
    row[PCOL.LAST_NAME - 1] = props.lastname || '';
    row[PCOL.EMAIL - 1] = email;
    row[PCOL.COMPANY - 1] = props.company || '';
    row[PCOL.STATUS - 1] = email ? STATUS.READY : STATUS.ERROR;
    row[PCOL.SEQUENCE - 1] = config.DEFAULT_SEQUENCE_NAME;
    row[PCOL.CURRENT_STEP - 1] = 0;
    row[PCOL.REPLY_DETECTED - 1] = false;
    row[PCOL.UNSUBSCRIBED - 1] = false;
    row[PCOL.DO_NOT_CONTACT - 1] = false;
    row[PCOL.HUBSPOT_CONTACT_URL - 1] =
      buildHubSpotContactUrl_(config.HUBSPOT_PORTAL_ID, contactId);
    row[PCOL.LAST_ERROR - 1] =
      email ? '' : 'HubSpot contact has no email address.';
    row[PCOL.CREATED_AT - 1] = now;
    row[PCOL.UPDATED_AT - 1] = now;
    row[PCOL.HUBSPOT_LIST_LAST_SYNC_AT - 1] = now;
    row[PCOL.RETRY_COUNT - 1] = 0;

    newRows.push(row);
    created++;
  });

  let removed = 0;

  prospectData.rows.forEach(row => {
    const contactId = String(
      getCell_(row, PCOL.HUBSPOT_CONTACT_ID) || ''
    ).trim();

    if (!contactId || memberSet[contactId]) return;

    if (isTruthy_(getCell_(row, PCOL.HS_LIST_MEMBER))) {
      setCell_(row, PCOL.HS_LIST_MEMBER, false);
      setCell_(row, PCOL.UPDATED_AT, now);
      removed++;

      if (config.STOP_SEQUENCE_IF_REMOVED_FROM_LIST) {
        const status = getCell_(row, PCOL.STATUS);

        if (status === STATUS.ACTIVE || status === STATUS.READY) {
          setCell_(row, PCOL.STATUS, STATUS.PAUSED);
        }
      }
    }
  });

  if (prospectData.rows.length) {
    sheet.getRange(
      2, 1, prospectData.rows.length, PROSPECTS_HEADER.length
    ).setValues(prospectData.rows.map(r => r.values));
  }

  if (newRows.length) {
    sheet.getRange(
      sheet.getLastRow() + 1,
      1,
      newRows.length,
      PROSPECTS_HEADER.length
    ).setValues(newRows);
  }

  appendLog_('SYNC', {
    status: 'OK',
    error: skippedNoEmail
      ? skippedNoEmail + ' list member(s) had no email'
      : ''
  });

  updateDashboard();

  Logger.log(
    'HubSpot sync: %s members, %s created, %s updated, %s removed, %s without email.',
    memberIds.length, created, updated, removed, skippedNoEmail
  );
}

// END HubSpotSync.gs

// ==============================================================================
// BEGIN EmailSender.gs
// ==============================================================================

/**
 * EmailSender.gs
 *
 * Sends the sequence. This is the ONLY function that sends campaign email.
 *
 * Safety:
 * - DRY_RUN defaults to TRUE.
 * - Sender must be primary account or Gmail send-as alias.
 * - Script lock prevents concurrent senders.
 * - Eligibility is checked immediately before sending.
 * - Reply/unsubscribe/DNC suppression is enforced.
 * - Daily send limit is enforced.
 * - Gmail first-send thread is captured from the returned GmailMessage.
 * - Follow-ups reply to the stored GmailThread.
 */
function processDueEmails() {
  const config = getConfig_();

  if (!config.SEQUENCE_ENABLED) return;
  if (!config.SENDER_EMAIL) throw new Error('SENDER_EMAIL is empty.');

  validateSenderAlias_(config.SENDER_EMAIL);

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    Logger.log('Another execution holds the send lock. Skipping.');
    return;
  }

  try {
    runSend_(config);
  } finally {
    lock.releaseLock();
  }
}

function runSend_(config) {
  validateRequiredSheets_();

  const data = loadProspects_();
  if (!data.rows.length) return;

  const steps = loadSequenceSteps_();
  const now = new Date();
  const startedMs = Date.now();
  let sentToday = countSentToday_(data.rows, now);
  let sentThisRun = 0;

  for (let i = 0; i < data.rows.length; i++) {
    if (sentToday >= config.DAILY_SEND_LIMIT) break;

    if (Date.now() - startedMs >= config.MAX_EXECUTION_TIME_SECONDS * 1000) {
      appendLog_('EXECUTION_TIME_LIMIT', { status: 'STOPPED' });
      break;
    }

    const row = data.rows[i];
    const eligibility = checkEligibility_(row, config, now);

    if (!eligibility.eligible) continue;

    const sequence = String(
      getCell_(row, PCOL.SEQUENCE) || config.DEFAULT_SEQUENCE_NAME
    ).trim();

    const currentStep = Number(getCell_(row, PCOL.CURRENT_STEP)) || 0;
    const stepDef = steps[sequence] && steps[sequence][currentStep];

    if (!stepDef) {
      setCell_(row, PCOL.STATUS, STATUS.COMPLETED);
      setCell_(row, PCOL.UPDATED_AT, now);
      flushRow_(data.sheet, row);

      appendLog_('SEQUENCE_COMPLETE', {
        prospectId: getCell_(row, PCOL.PROSPECT_ID),
        hubspotContactId: getCell_(row, PCOL.HUBSPOT_CONTACT_ID),
        email: getCell_(row, PCOL.EMAIL),
        sequence: sequence,
        step: currentStep,
        status: 'OK'
      });
      continue;
    }

    try {
      const result = sendOneEmail_(
        row,
        data.sheet,
        config,
        sequence,
        currentStep,
        stepDef,
        steps,
        now
      );

      if (!config.DRY_RUN && result.sent) {
        sentToday++;
        sentThisRun++;
      }

      if (!config.DRY_RUN && config.MIN_DELAY_BETWEEN_EMAILS_SECONDS > 0) {
        Utilities.sleep(config.MIN_DELAY_BETWEEN_EMAILS_SECONDS * 1000);
      }
    } catch (err) {
      handleSendError_(
        row,
        data.sheet,
        sequence,
        currentStep,
        err
      );
    }
  }

  updateDashboard();
  Logger.log('Send run complete: %s real emails sent.', sentThisRun);
}

function checkEligibility_(row, config, now) {
  const contactId = String(
    getCell_(row, PCOL.HUBSPOT_CONTACT_ID) || ''
  ).trim();

  const email = normalizeEmail_(getCell_(row, PCOL.EMAIL));
  const status = String(getCell_(row, PCOL.STATUS) || '').trim();
  const currentStep = Number(getCell_(row, PCOL.CURRENT_STEP)) || 0;

  if (!contactId || !email) {
    return { eligible: false, reason: 'missing id/email' };
  }

  if (isTruthy_(getCell_(row, PCOL.UNSUBSCRIBED)) ||
      status === STATUS.UNSUBSCRIBED) {
    return { eligible: false, reason: 'unsubscribed' };
  }

  if (isTruthy_(getCell_(row, PCOL.DO_NOT_CONTACT)) ||
      status === STATUS.DO_NOT_CONTACT) {
    return { eligible: false, reason: 'do_not_contact' };
  }

  if (isTruthy_(getCell_(row, PCOL.REPLY_DETECTED)) ||
      status === STATUS.REPLIED) {
    return { eligible: false, reason: 'replied' };
  }

  const isFirstSend = status === STATUS.READY && currentStep === 0;

  if (isFirstSend) {
    if (!isTruthy_(getCell_(row, PCOL.HS_LIST_MEMBER))) {
      return { eligible: false, reason: 'not_list_member' };
    }

    return { eligible: true };
  }

  if (status !== STATUS.ACTIVE) {
    return { eligible: false, reason: 'not_active' };
  }

  if (config.REQUIRE_LIST_MEMBERSHIP_FOR_FOLLOWUPS &&
      !isTruthy_(getCell_(row, PCOL.HS_LIST_MEMBER))) {
    return {
      eligible: false,
      reason: 'not_list_member_followup'
    };
  }

  const nextSendAt = parseDate_(
    getCell_(row, PCOL.NEXT_SEND_AT)
  );

  if (!nextSendAt || nextSendAt.getTime() > now.getTime()) {
    return { eligible: false, reason: 'not_due' };
  }

  return { eligible: true };
}

function sendOneEmail_(
  row,
  sheet,
  config,
  sequence,
  currentStep,
  stepDef,
  allSteps,
  now
) {
  const prospectId = getCell_(row, PCOL.PROSPECT_ID);
  const contactId = getCell_(row, PCOL.HUBSPOT_CONTACT_ID);
  const email = normalizeEmail_(getCell_(row, PCOL.EMAIL));

  const subject = fillTemplate_(stepDef.subject, row, config);
  const body = fillTemplate_(stepDef.body, row, config);

  if (!subject || !body) {
    throw new Error(
      'Sequence step ' + currentStep + ' has an empty subject/body.'
    );
  }

  if (config.DRY_RUN) {
    appendLog_('DRY_RUN', {
      prospectId: prospectId,
      hubspotContactId: contactId,
      email: email,
      sequence: sequence,
      step: currentStep,
      subject: subject,
      status: 'DRY_RUN'
    });

    Logger.log(
      '[DRY_RUN] Step %s -> %s | %s\n%s',
      currentStep,
      email,
      subject,
      body
    );

    return { sent: false, threadId: '', messageId: '' };
  }

  validateSenderAlias_(config.SENDER_EMAIL);

  const existingThreadId = String(
    getCell_(row, PCOL.THREAD_ID) || ''
  ).trim();

  let sentMessage;
  let thread;

  if (existingThreadId) {
    try {
      thread = GmailApp.getThreadById(existingThreadId);
    } catch (e) {
      throw new Error(
        'Stored Gmail thread is inaccessible. Refusing to create a new thread to avoid duplicate outreach.'
      );
    }

    if (!thread) {
      throw new Error(
        'Stored Gmail thread was not found. Refusing to create a new thread.'
      );
    }

    const draft = thread.createDraftReply(
      body,
      buildReplyOptions_(config)
    );

    sentMessage = draft.send();
    thread = sentMessage.getThread();
  } else {
    const draft = GmailApp.createDraft(
      email,
      subject,
      body,
      buildSendOptions_(config)
    );

    sentMessage = draft.send();
    thread = sentMessage.getThread();
  }

  const threadId = thread ? thread.getId() : '';
  const messageId = sentMessage ? sentMessage.getId() : '';

  if (!threadId || !messageId) {
    throw new Error(
      'Gmail reported a send but did not return a usable message/thread ID. Refusing to advance sequence state.'
    );
  }

  const nextStep = currentStep + 1;
  const nextDef = allSteps[sequence] && allSteps[sequence][nextStep];

  setCell_(
    row,
    PCOL.STATUS,
    nextDef ? STATUS.ACTIVE : STATUS.COMPLETED
  );
  setCell_(row, PCOL.CURRENT_STEP, nextStep);
  setCell_(row, PCOL.LAST_SENT_AT, now);
  setCell_(
    row,
    PCOL.NEXT_SEND_AT,
    nextDef
      ? addDays_(now, Number(nextDef.delayDays || 0))
      : ''
  );
  setCell_(row, PCOL.THREAD_ID, threadId);
  setCell_(row, PCOL.LAST_ERROR, '');
  setCell_(row, PCOL.RETRY_COUNT, 0);
  setCell_(row, PCOL.LAST_ATTEMPT_AT, now);
  setCell_(row, PCOL.UPDATED_AT, now);
  flushRow_(sheet, row);

  appendLog_('EMAIL_SENT', {
    prospectId: prospectId,
    hubspotContactId: contactId,
    email: email,
    sequence: sequence,
    step: currentStep,
    subject: subject,
    threadId: threadId,
    messageId: messageId,
    status: 'SENT'
  });

  try {
    if (config.HUBSPOT_CREATE_EMAIL_ACTIVITIES) {
      const activityId = hubspotLogEmailEngagement_(contactId, {
        subject: subject,
        body: body,
        from: config.SENDER_EMAIL,
        to: email,
        toFirstName: getCell_(row, PCOL.FIRST_NAME),
        ownerId: config.HUBSPOT_OWNER_ID,
        timestamp: now
      });

      setCell_(row, PCOL.LAST_HS_ACTIVITY_ID, activityId || '');
      flushRow_(sheet, row);

      appendLog_('HUBSPOT_EMAIL_LOGGED', {
        prospectId: prospectId,
        hubspotContactId: contactId,
        email: email,
        sequence: sequence,
        step: currentStep,
        threadId: threadId,
        messageId: messageId,
        hubspotActivityId: activityId,
        status: 'OK'
      });
    }
  } catch (hsErr) {
    appendLog_('HUBSPOT_EMAIL_LOG_FAILED', {
      prospectId: prospectId,
      hubspotContactId: contactId,
      email: email,
      sequence: sequence,
      step: currentStep,
      threadId: threadId,
      messageId: messageId,
      status: 'ERROR',
      error: sanitizeForLog_(hsErr)
    });
  }

  updateHubSpotSequenceProperties_(
    config,
    contactId,
    sequence,
    nextStep,
    now,
    prospectId,
    email
  );

  return {
    sent: true,
    threadId: threadId,
    messageId: messageId
  };
}

function buildSendOptions_(config) {
  const options = {
    from: config.SENDER_EMAIL,
    name: config.SENDER_NAME || 'Sales Team',
    replyTo: config.REPLY_TO_EMAIL || config.SENDER_EMAIL
  };

  if (config.HUBSPOT_BCC_ENABLED && config.HUBSPOT_BCC_ADDRESS) {
    options.bcc = config.HUBSPOT_BCC_ADDRESS;
  }

  return options;
}

function buildReplyOptions_(config) {
  const options = {
    from: config.SENDER_EMAIL,
    name: config.SENDER_NAME || 'Sales Team',
    replyTo: config.REPLY_TO_EMAIL || config.SENDER_EMAIL
  };

  if (config.HUBSPOT_BCC_ENABLED && config.HUBSPOT_BCC_ADDRESS) {
    options.bcc = config.HUBSPOT_BCC_ADDRESS;
  }

  return options;
}

function handleSendError_(row, sheet, sequence, step, err) {
  const now = new Date();
  const retryCount = Number(getCell_(row, PCOL.RETRY_COUNT)) || 0;

  setCell_(row, PCOL.RETRY_COUNT, retryCount + 1);
  setCell_(row, PCOL.LAST_ATTEMPT_AT, now);
  setCell_(row, PCOL.LAST_ERROR, sanitizeForLog_(err));
  setCell_(row, PCOL.STATUS, STATUS.ERROR);
  setCell_(row, PCOL.UPDATED_AT, now);
  flushRow_(sheet, row);

  appendLog_('SEND_ERROR', {
    prospectId: getCell_(row, PCOL.PROSPECT_ID),
    hubspotContactId: getCell_(row, PCOL.HUBSPOT_CONTACT_ID),
    email: getCell_(row, PCOL.EMAIL),
    sequence: sequence,
    step: step,
    status: 'ERROR',
    error: sanitizeForLog_(err)
  });
}

function updateHubSpotSequenceProperties_(
  config,
  contactId,
  sequence,
  step,
  now,
  prospectId,
  email
) {
  const props = {};

  if (config.HUBSPOT_SEQUENCE_PROPERTY) {
    props[config.HUBSPOT_SEQUENCE_PROPERTY] = sequence;
  }

  if (config.HUBSPOT_SEQUENCE_STEP_PROPERTY) {
    props[config.HUBSPOT_SEQUENCE_STEP_PROPERTY] = String(step);
  }

  if (config.HUBSPOT_OUTREACH_STATUS_PROPERTY) {
    props[config.HUBSPOT_OUTREACH_STATUS_PROPERTY] = 'Active';
  }

  if (config.HUBSPOT_LAST_OUTREACH_DATE_PROPERTY) {
    props[config.HUBSPOT_LAST_OUTREACH_DATE_PROPERTY] =
      Utilities.formatDate(now, 'UTC', 'yyyy-MM-dd');
  }

  if (!Object.keys(props).length) return;

  try {
    hubspotUpdateContact_(contactId, props);
  } catch (err) {
    appendLog_('HUBSPOT_PROPERTY_UPDATE_FAILED', {
      prospectId: prospectId,
      hubspotContactId: contactId,
      email: email,
      status: 'ERROR',
      error: sanitizeForLog_(err)
    });
  }
}

function loadSequenceSteps_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(SHEET_NAMES.SEQUENCE_STEPS);

  const steps = {};

  if (!sheet || sheet.getLastRow() < 2) return steps;

  const values = sheet.getRange(
    2,
    1,
    sheet.getLastRow() - 1,
    SEQUENCE_STEPS_HEADER.length
  ).getValues();

  values.forEach(row => {
    const sequence = String(row[0] || '').trim();
    const step = Number(row[1]);

    if (!sequence || !isFinite(step)) return;

    if (!steps[sequence]) steps[sequence] = {};

    steps[sequence][step] = {
      delayDays: Number(row[2]) || 0,
      subject: String(row[3] || ''),
      body: String(row[4] || '')
    };
  });

  return steps;
}

function validateSenderAlias_(senderEmail) {
  const target = normalizeEmail_(senderEmail);
  const primary = normalizeEmail_(Session.getEffectiveUser().getEmail());
  const aliases = GmailApp.getAliases().map(normalizeEmail_);

  if (target !== primary && aliases.indexOf(target) === -1) {
    throw new Error(
      'Sender ' + senderEmail +
      ' is not the authenticated Gmail account or a Gmail send-as alias. ' +
      'Apps Script will not spoof the From address. Available aliases: ' +
      aliases.join(', ')
    );
  }
}

function validateSender() {
  const config = getConfig_();

  validateSenderAlias_(config.SENDER_EMAIL);

  const primary = Session.getEffectiveUser().getEmail();
  const aliases = GmailApp.getAliases();

  const message =
    'Sender validation PASSED.\n\n' +
    'Authenticated account: ' + primary + '\n' +
    'Configured sender: ' + config.SENDER_EMAIL + '\n' +
    'Aliases: ' + (aliases.length ? aliases.join(', ') : '(none)');

  Logger.log(message);
  SpreadsheetApp.getUi().alert(message);
}

function testSender() {
  const config = getConfig_();

  if (!config.TEST_EMAIL) {
    throw new Error('Set TEST_EMAIL in Config first.');
  }

  validateSenderAlias_(config.SENDER_EMAIL);

  const subject = '[TEST] Outbound sender';

  const body =
    'This is a sender configuration test.\n\n' +
    'Configured sender: ' + config.SENDER_EMAIL + '\n' +
    'Authenticated account: ' +
    Session.getEffectiveUser().getEmail();

  if (config.DRY_RUN) {
    appendLog_('TEST_SENDER_DRY_RUN', {
      email: config.TEST_EMAIL,
      subject: subject,
      status: 'DRY_RUN'
    });

    SpreadsheetApp.getUi().alert(
      'DRY_RUN is TRUE. No email was sent. Check Logs.'
    );
    return;
  }

  const draft = GmailApp.createDraft(
    config.TEST_EMAIL,
    subject,
    body,
    buildSendOptions_(config)
  );

  const message = draft.send();

  appendLog_('TEST_SENDER_SENT', {
    email: config.TEST_EMAIL,
    subject: subject,
    threadId: message.getThread().getId(),
    messageId: message.getId(),
    status: 'SENT'
  });

  SpreadsheetApp.getUi().alert(
    'Test email sent to ' + config.TEST_EMAIL
  );
}

function runDryRun() {
  const config = getConfig_();

  if (!config.DRY_RUN) {
    throw new Error(
      'DRY_RUN is FALSE. Set it back to TRUE before running this test.'
    );
  }

  processDueEmails();
}

// END EmailSender.gs

// ==============================================================================
// BEGIN ReplyDetection.gs
// ==============================================================================

/**
 * ReplyDetection.gs
 *
 * Gmail is the source of truth for replies.
 * Also detects clear unsubscribe language in inbound messages.
 */
function checkForReplies() {
  const config = getConfig_();
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    Logger.log('Another execution holds the lock. Skipping reply check.');
    return;
  }

  try {
    const data = loadProspects_();
    const now = new Date();
    let replies = 0;
    let unsubscribes = 0;

    data.rows.forEach(row => {
      const status = String(getCell_(row, PCOL.STATUS) || '').trim();

      if (status !== STATUS.ACTIVE) return;

      const threadId = String(
        getCell_(row, PCOL.THREAD_ID) || ''
      ).trim();

      const email = normalizeEmail_(getCell_(row, PCOL.EMAIL));

      if (!threadId || !email) return;
      if (isTruthy_(getCell_(row, PCOL.REPLY_DETECTED))) return;

      let thread;

      try {
        thread = GmailApp.getThreadById(threadId);
      } catch (e) {
        appendLog_('REPLY_CHECK_FAILED', {
          prospectId: getCell_(row, PCOL.PROSPECT_ID),
          hubspotContactId: getCell_(row, PCOL.HUBSPOT_CONTACT_ID),
          email: email,
          threadId: threadId,
          status: 'ERROR',
          error: sanitizeForLog_(e)
        });
        return;
      }

      if (!thread) return;

      const lastSentAt = parseDate_(
        getCell_(row, PCOL.LAST_SENT_AT)
      );

      const messages = thread.getMessages();

      const inbound = messages.filter(message => {
        const from = extractEmailAddress_(message.getFrom());

        if (from !== email) return false;

        if (!lastSentAt) return true;

        return message.getDate().getTime() >
          lastSentAt.getTime();
      });

      if (!inbound.length) return;

      const unsubscribe = inbound.some(message =>
        containsUnsubscribeRequest_(
          message.getPlainBody() || message.getBody(),
          config
        )
      );

      if (unsubscribe) {
        setCell_(row, PCOL.STATUS, STATUS.UNSUBSCRIBED);
        setCell_(row, PCOL.UNSUBSCRIBED, true);
        setCell_(row, PCOL.REPLY_DETECTED, true);
        setCell_(row, PCOL.UPDATED_AT, now);
        flushRow_(data.sheet, row);

        appendLog_('UNSUBSCRIBE_DETECTED', {
          prospectId: getCell_(row, PCOL.PROSPECT_ID),
          hubspotContactId: getCell_(row, PCOL.HUBSPOT_CONTACT_ID),
          email: email,
          threadId: threadId,
          status: 'OK'
        });

        updateHubSpotOutreachStatus_(
          config,
          row,
          'Unsubscribed'
        );

        unsubscribes++;
        return;
      }

      setCell_(row, PCOL.STATUS, STATUS.REPLIED);
      setCell_(row, PCOL.REPLY_DETECTED, true);
      setCell_(row, PCOL.UPDATED_AT, now);
      flushRow_(data.sheet, row);

      appendLog_('REPLY_DETECTED', {
        prospectId: getCell_(row, PCOL.PROSPECT_ID),
        hubspotContactId: getCell_(row, PCOL.HUBSPOT_CONTACT_ID),
        email: email,
        threadId: threadId,
        status: 'OK'
      });

      updateHubSpotOutreachStatus_(
        config,
        row,
        'Replied'
      );

      replies++;
    });

    if (replies || unsubscribes) updateDashboard();

    Logger.log(
      'Reply check complete: %s replies, %s unsubscribes.',
      replies,
      unsubscribes
    );
  } finally {
    lock.releaseLock();
  }
}

function containsUnsubscribeRequest_(text, config) {
  const normalized = String(text || '')
    .toLowerCase()
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/\s+/g, ' ')
    .trim();

  const keywords = String(
    config.UNSUBSCRIBE_KEYWORDS || ''
  )
    .split('|')
    .map(s => s.trim().toLowerCase())
    .filter(Boolean);

  return keywords.some(keyword =>
    normalized.indexOf(keyword) !== -1
  );
}

function extractEmailAddress_(value) {
  const text = String(value || '').trim().toLowerCase();
  const match = text.match(/<([^>]+)>/);
  return normalizeEmail_(match ? match[1] : text);
}

function updateHubSpotOutreachStatus_(
  config,
  row,
  statusValue
) {
  if (!config.HUBSPOT_OUTREACH_STATUS_PROPERTY) return;

  const contactId = getCell_(
    row,
    PCOL.HUBSPOT_CONTACT_ID
  );

  if (!contactId) return;

  try {
    hubspotUpdateContact_(
      contactId,
      {
        [config.HUBSPOT_OUTREACH_STATUS_PROPERTY]:
          statusValue
      }
    );
  } catch (err) {
    appendLog_('HUBSPOT_PROPERTY_UPDATE_FAILED', {
      prospectId: getCell_(row, PCOL.PROSPECT_ID),
      hubspotContactId: contactId,
      email: getCell_(row, PCOL.EMAIL),
      status: 'ERROR',
      error: sanitizeForLog_(err)
    });
  }
}

function testReplyDetection() {
  const data = loadProspects_();

  const active = data.rows.filter(row =>
    String(getCell_(row, PCOL.STATUS) || '').trim() ===
      STATUS.ACTIVE &&
    getCell_(row, PCOL.THREAD_ID)
  );

  Logger.log(
    'Active prospects with stored threads: ' + active.length
  );

  return active.length;
}

function testUnsubscribeDetection() {
  const config = getConfig_();

  const examples = [
    'Please unsubscribe me.',
    'remove me from your list',
    'Please stop emailing me',
    'Not interested right now'
  ];

  return examples.map(text => ({
    text: text,
    detected: containsUnsubscribeRequest_(text, config)
  }));
}

// END ReplyDetection.gs

// ==============================================================================
// BEGIN Dashboard.gs
// ==============================================================================

/**
 * Dashboard.gs
 * Read-only monitoring. Never drives sequence logic.
 */
function updateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ensureSheet_(
    ss,
    SHEET_NAMES.DASHBOARD,
    ['Metric', 'Value']
  );

  const config = getConfig_();
  const data = loadProspects_();
  const now = new Date();
  const start = startOfToday_(now).getTime();

  const counts = {
    READY: 0,
    ACTIVE: 0,
    REPLIED: 0,
    COMPLETED: 0,
    UNSUBSCRIBED: 0,
    DO_NOT_CONTACT: 0,
    ERROR: 0,
    PAUSED: 0
  };

  let inList = 0;
  let sentToday = 0;
  let nextSendAt = null;

  data.rows.forEach(row => {
    const status = String(
      getCell_(row, PCOL.STATUS) || ''
    ).trim();

    if (Object.prototype.hasOwnProperty.call(counts, status)) {
      counts[status]++;
    }

    if (isTruthy_(
      getCell_(row, PCOL.HS_LIST_MEMBER)
    )) {
      inList++;
    }

    const lastSent = parseDate_(
      getCell_(row, PCOL.LAST_SENT_AT)
    );

    if (lastSent && lastSent.getTime() >= start) {
      sentToday++;
    }

    const next = parseDate_(
      getCell_(row, PCOL.NEXT_SEND_AT)
    );

    if (
      next &&
      next.getTime() > now.getTime() &&
      (!nextSendAt ||
        next.getTime() < nextSendAt.getTime())
    ) {
      nextSendAt = next;
    }
  });

  const values = [
    ['Metric', 'Value'],
    ['Contacts currently in HubSpot List', inList],
    ['Total contacts synced to Sheet', data.rows.length],
    ['Ready', counts.READY],
    ['Active', counts.ACTIVE],
    ['Replied', counts.REPLIED],
    ['Completed', counts.COMPLETED],
    ['Unsubscribed', counts.UNSUBSCRIBED],
    ['Do Not Contact', counts.DO_NOT_CONTACT],
    ['Paused', counts.PAUSED],
    ['Errors', counts.ERROR],
    ['Emails sent today', sentToday],
    ['Daily send limit', config.DAILY_SEND_LIMIT],
    [
      'Emails remaining today',
      Math.max(
        0,
        config.DAILY_SEND_LIMIT - sentToday
      )
    ],
    [
      'Next scheduled send',
      nextSendAt || 'None pending'
    ],
    [
      'Dry run mode',
      config.DRY_RUN ? 'ON' : 'OFF'
    ],
    ['Sender', config.SENDER_EMAIL],
    ['Last refreshed', now]
  ];

  sheet.clearContents();
  sheet.getRange(
    1,
    1,
    values.length,
    2
  ).setValues(values);

  sheet.autoResizeColumns(1, 2);
}

// END Dashboard.gs

// ==============================================================================
// BEGIN Triggers.gs
// ==============================================================================

/**
 * Triggers.gs
 *
 * Installs:
 * - HubSpot list sync
 * - Reply/unsubscribe detection
 * - Due-email processing
 */
function setupTriggers() {
  const config = getConfig_();

  clearManagedTriggers_();

  if (config.HUBSPOT_SYNC_INTERVAL_ENABLED) {
    const minutes =
      Number(config.HUBSPOT_SYNC_INTERVAL_MINUTES) || 60;

    const builder =
      ScriptApp.newTrigger(
        'syncHubSpotContacts'
      ).timeBased();

    if (minutes >= 60 && minutes % 60 === 0) {
      builder
        .everyHours(
          Math.min(
            12,
            Math.max(1, minutes / 60)
          )
        )
        .create();
    } else {
      builder
        .everyMinutes(
          snapToAllowedMinuteInterval_(minutes)
        )
        .create();
    }
  }

  ScriptApp.newTrigger('processDueEmails')
    .timeBased()
    .everyMinutes(15)
    .create();

  ScriptApp.newTrigger('checkForReplies')
    .timeBased()
    .everyMinutes(15)
    .create();

  SpreadsheetApp.getUi().alert(
    'Triggers installed.\n\n' +
    'HubSpot sync: ' +
    (
      config.HUBSPOT_SYNC_INTERVAL_ENABLED
        ? config.HUBSPOT_SYNC_INTERVAL_MINUTES + ' min configured'
        : 'disabled'
    ) +
    '\nEmail processing: every 15 min\n' +
    'Reply detection: every 15 min'
  );
}

function clearManagedTriggers_() {
  const managed = [
    'syncHubSpotContacts',
    'processDueEmails',
    'checkForReplies'
  ];

  ScriptApp.getProjectTriggers()
    .forEach(trigger => {
      if (
        managed.indexOf(
          trigger.getHandlerFunction()
        ) !== -1
      ) {
        ScriptApp.deleteTrigger(trigger);
      }
    });
}

function snapToAllowedMinuteInterval_(minutes) {
  const n = Number(minutes) || 15;

  if (n <= 5) return 5;
  if (n <= 10) return 10;
  if (n <= 15) return 15;
  return 30;
}

// END Triggers.gs

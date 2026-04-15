/**
* GDC OneSalesforce Portal
* Bound to spreadsheet "GDCOneSF Site Data Consolidated"
* All data reads/writes use the spreadsheet this script is attached to.
*/

function getDefaultConfig() {
  return {
    HTML_FILE: 'index',
    APP_TITLE: 'GDC OneSalesforce Portal',
    SHEETS_TO_SKIP: ['Config', 'Access Control']
  };
}

var RUNTIME_CACHE_ = {};
var SERVER_CACHE_TTLS_ = {
  formSchemas: 300,
  homeHtml: 180,
  sheetRows: 60,
  clView: 20
};
var TEST_IMPERSONATION_ADMIN_ = 'abhichandra.patil@salesforce.com';
var TEST_IMPERSONATION_USER_KEY_ = 'gdc_test_impersonation_email';
var NOTIFICATION_REPLY_TO_ = 'abhichandra.patil@salesforce.com';
var NOTIFICATION_SENDER_NAME_ = 'GDC OneSalesforce Notifications';
var NOTIFICATION_TOKEN_TTL_MS_ = 7 * 24 * 60 * 60 * 1000;
var NOTIFICATION_TOKEN_VERSION_ = 'v1';

function getMemoized_(key, loader) {
  if (Object.prototype.hasOwnProperty.call(RUNTIME_CACHE_, key)) {
    return RUNTIME_CACHE_[key];
  }
  var value = loader();
  RUNTIME_CACHE_[key] = value;
  return value;
}

function getCachedJson_(cache, key) {
  try {
    if (!cache || !key) return null;
    var raw = cache.get(key);
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

function putCachedJson_(cache, key, value, ttlSeconds) {
  try {
    if (!cache || !key) return;
    cache.put(key, JSON.stringify(value), ttlSeconds);
  } catch (e) {}
}

function removeCachedKey_(cache, key) {
  try {
    if (!cache || !key) return;
    cache.remove(key);
  } catch (e) {}
}

function clearRuntimeIdentityCache_() {
  delete RUNTIME_CACHE_.safeUserEmail;
  delete RUNTIME_CACHE_.testingIdentityState;
}

function pushUniqueValue_(list, value) {
  var normalized = String(value || '').trim();
  if (!normalized) return;
  if (list.indexOf(normalized) >= 0) return;
  list.push(normalized);
}

function getSkipSheets_() {
  return getMemoized_('skipSheets', function() {
    var config = getConfig();
    var skipStr = config.SHEETS_TO_SKIP || 'Config';
    var skipSheets = Array.isArray(skipStr)
      ? skipStr.slice()
      : String(skipStr).split(',').map(function(s) { return s.trim(); }).filter(Boolean);
    if (skipSheets.length === 0) skipSheets = ['Config'];
    if (skipSheets.indexOf('Access Control') < 0) skipSheets.push('Access Control');
    return skipSheets;
  });
}

function getSheetMatrix_(sheet) {
  if (!sheet) return null;
  var lastRow = sheet.getLastRow();
  var lastColumn = sheet.getLastColumn();
  if (lastRow < 2 || lastColumn < 1) return null;
  return sheet.getRange(1, 1, lastRow, lastColumn).getValues();
}

function isBlankRow_(row) {
  if (!row || !row.length) return true;
  for (var i = 0; i < row.length; i++) {
    if (row[i] !== null && row[i] !== undefined && String(row[i]).trim() !== '') {
      return false;
    }
  }
  return true;
}

function buildSubmissionRecord_(sheetName, headers, row, rowIndex) {
  var timestampStr = 'N/A';
  var sortDate = 0;
  try {
    var dateVal = row[0];
    var dateObj = dateVal instanceof Date ? dateVal : new Date(dateVal);
    if (!isNaN(dateObj.getTime())) {
      timestampStr = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'MMM dd, yyyy HH:mm');
      sortDate = dateObj.getTime();
    }
  } catch (e) {}

  var rowData = row.slice();
  for (var d = 0; d < rowData.length; d++) {
    if (rowData[d] instanceof Date) {
      rowData[d] = Utilities.formatDate(rowData[d], Session.getScriptTimeZone(), 'MMM dd, yyyy');
    }
  }

  return {
    category: sheetName,
    timestamp: timestampStr,
    data: rowData,
    headers: headers,
    sortDate: sortDate,
    rowIndex: rowIndex
  };
}

function getConfig() {
  return getMemoized_('config', function() {
    var defaults = getDefaultConfig();
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName('Config');
      if (!sheet) return defaults;
      var data = sheet.getDataRange().getValues();
      if (!data || data.length < 2) return defaults;
      var config = {};
      for (var i = 1; i < data.length; i++) {
        var key = data[i][0];
        var val = data[i][1];
        if (key != null && String(key).trim() !== '') {
          config[String(key).trim()] = val != null ? String(val).trim() : '';
        }
      }
      for (var k in defaults) {
        if (config[k] === undefined || config[k] === '') config[k] = defaults[k];
      }
      return config;
    } catch (e) {
      return defaults;
    }
  });
}

function splitMultiValue_(value) {
  return String(value || '')
    .split(/[\n,;]+/)
    .map(function(part) { return String(part || '').trim(); })
    .filter(Boolean);
}

function normalizeCloudValue_(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/&/g, 'and')
    .replace(/[^a-z0-9]+/g, '')
    .trim();
}

function ensureAccessEntry_(map, email) {
  var normalized = String(email || '').toLowerCase().trim();
  if (!normalized || normalized.indexOf('@') <= 0) return null;
  if (!map[normalized]) {
    map[normalized] = {
      email: normalized,
      isCloudLeader: false,
      isClAssociate: false,
      isSuperUser: false,
      allowedClouds: [],
      allowedCloudMap: {}
    };
  }
  return map[normalized];
}

function addAllowedClouds_(entry, clouds) {
  if (!entry || !clouds || !clouds.length) return;
  for (var i = 0; i < clouds.length; i++) {
    var cloud = String(clouds[i] || '').trim();
    var key = normalizeCloudValue_(cloud);
    if (!key || entry.allowedCloudMap[key]) continue;
    entry.allowedCloudMap[key] = cloud;
    entry.allowedClouds.push(cloud);
  }
}

function ensureCloudRoute_(map, cloud) {
  var key = normalizeCloudValue_(cloud);
  if (!key) return null;
  if (!map[key]) {
    map[key] = {
      cloud: String(cloud || '').trim(),
      leaders: [],
      associates: [],
      slackTargets: []
    };
  }
  return map[key];
}

/**
 * Reads Access Control sheet and builds a per-user permission map.
 * Supported columns: Home Access, Cloud Leader, CL Associate, Super User, Cloud.
 */
function getAccessControlData() {
  return getMemoized_('accessControl', function() {
    var result = {
      byEmail: {},
      homeAccess: [],
      cloudLeader: [],
      clAssociate: [],
      superUser: [],
      cloudRoutes: {}
    };
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName('Access Control');
      if (!sheet) return result;
      var values = sheet.getDataRange().getValues();
      if (values.length < 2) return result;

      var headers = values[0];
      var colHome = -1, colCL = -1, colAssociate = -1, colSuper = -1, colCloud = -1, colSlack = -1;
      for (var c = 0; c < headers.length; c++) {
        var h = normalizeHeaderKey(headers[c]);
        if (h === 'homeaccess') colHome = c;
        else if (h === 'cloudleader') colCL = c;
        else if (h === 'classociate') colAssociate = c;
        else if (h === 'superuser') colSuper = c;
        else if (h === 'cloud') colCloud = c;
        else if (h === 'slacktarget' || h === 'slackchannel' || h === 'slackchannelid' || h === 'slack') colSlack = c;
      }

      for (var r = 1; r < values.length; r++) {
        var row = values[r];
        var clouds = colCloud >= 0 && colCloud < row.length ? splitMultiValue_(row[colCloud]) : [];
        var slackTargets = colSlack >= 0 && colSlack < row.length ? splitMultiValue_(row[colSlack]) : [];

        if (colHome >= 0 && colHome < row.length) {
          splitMultiValue_(row[colHome]).forEach(function(email) {
            var normalized = String(email || '').toLowerCase().trim();
            if (normalized && normalized.indexOf('@') > 0 && result.homeAccess.indexOf(normalized) < 0) {
              result.homeAccess.push(normalized);
            }
          });
        }

        if (colCL >= 0 && colCL < row.length) {
          splitMultiValue_(row[colCL]).forEach(function(email) {
            var entry = ensureAccessEntry_(result.byEmail, email);
            if (!entry) return;
            entry.isCloudLeader = true;
            addAllowedClouds_(entry, clouds);
            for (var ci = 0; ci < clouds.length; ci++) {
              var route = ensureCloudRoute_(result.cloudRoutes, clouds[ci]);
              if (!route) continue;
              pushUniqueValue_(route.leaders, entry.email);
              for (var st = 0; st < slackTargets.length; st++) pushUniqueValue_(route.slackTargets, slackTargets[st]);
            }
          });
        }

        if (colAssociate >= 0 && colAssociate < row.length) {
          splitMultiValue_(row[colAssociate]).forEach(function(email) {
            var entry = ensureAccessEntry_(result.byEmail, email);
            if (!entry) return;
            entry.isClAssociate = true;
            addAllowedClouds_(entry, clouds);
            for (var ci = 0; ci < clouds.length; ci++) {
              var route = ensureCloudRoute_(result.cloudRoutes, clouds[ci]);
              if (!route) continue;
              pushUniqueValue_(route.associates, entry.email);
              for (var st = 0; st < slackTargets.length; st++) pushUniqueValue_(route.slackTargets, slackTargets[st]);
            }
          });
        }

        if (colSuper >= 0 && colSuper < row.length) {
          splitMultiValue_(row[colSuper]).forEach(function(email) {
            var entry = ensureAccessEntry_(result.byEmail, email);
            if (!entry) return;
            entry.isSuperUser = true;
          });
        }
      }

      Object.keys(result.byEmail).forEach(function(email) {
        var entry = result.byEmail[email];
        if (entry.isCloudLeader) result.cloudLeader.push(email);
        if (entry.isClAssociate) result.clAssociate.push(email);
        if (entry.isSuperUser) result.superUser.push(email);
      });
    } catch (e) { Logger.log('getAccessControlData error: ' + e); }
    return result;
  });
}

function getUserAccessProfile_(email) {
  var normalizedEmail = String(email || '').toLowerCase().trim();
  if (!normalizedEmail || normalizedEmail === 'anonymous') {
    return {
      email: 'anonymous',
      hasHomeAccess: false,
      isCloudLeader: false,
      isClAssociate: false,
      isSuperUser: false,
      canViewCl: false,
      canApproveCl: false,
      canEditCl: false,
      allowedClouds: [],
      allowedCloudMap: {}
    };
  }

  var data = getAccessControlData();
  var entry = data.byEmail[normalizedEmail] || null;
  var isSuperUser = !!(entry && entry.isSuperUser);
  var isCloudLeader = !!(entry && entry.isCloudLeader);
  var isClAssociate = !!(entry && entry.isClAssociate);
  var allowedClouds = entry && entry.allowedClouds ? entry.allowedClouds.slice() : [];
  var allowedCloudMap = {};

  if (entry && entry.allowedCloudMap) {
    for (var key in entry.allowedCloudMap) {
      if (entry.allowedCloudMap.hasOwnProperty(key)) {
        allowedCloudMap[key] = entry.allowedCloudMap[key];
      }
    }
  }

  return {
    email: normalizedEmail,
    hasHomeAccess: true,
    isCloudLeader: isCloudLeader,
    isClAssociate: isClAssociate,
    isSuperUser: isSuperUser,
    canViewCl: isSuperUser || isCloudLeader || isClAssociate,
    canApproveCl: isSuperUser || isCloudLeader,
    canEditCl: isSuperUser || isCloudLeader || isClAssociate,
    allowedClouds: isSuperUser ? [] : allowedClouds,
    allowedCloudMap: isSuperUser ? {} : allowedCloudMap
  };
}

function hasHomeAccess() {
  var email = getSafeUserEmail();
  return email !== 'anonymous';
}

function doGet(e) {
  var config = getConfig();
  var param = (e && e.parameter) ? e.parameter : {};
  var page = (param.page && String(param.page)) ? String(param.page).toLowerCase().trim() : '';
  var notifyMode = (param.notify && String(param.notify)) ? String(param.notify).toLowerCase().trim() : '';
  var token = String(param.token || '').trim();
  if (notifyMode === 'confirm' && token) return renderNotificationConfirmPage_(token);
  if (notifyMode === 'apply' && token) return renderNotificationResultPage_(token);
  var homeAccess = hasHomeAccess();

  var htmlFile;
  if (page === 'forms' || page === 'new') {
    htmlFile = 'index';
  } else {
    htmlFile = homeAccess ? 'home' : 'index';
  }

  var template = HtmlService.createTemplateFromFile(htmlFile);
  template.config = config;
  template.homeUrl = ScriptApp.getService().getUrl();
  template.hasHomeAccess = homeAccess;
  template.requestedPage = page;
  return template.evaluate()
    .setTitle(config.APP_TITLE || 'GDC OneSalesforce Portal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Required fields per category for server-side validation
var REQUIRED_FIELDS = {
  'Product Evolution': ['customername', 'status', 'outcome'],
  'Product Gaps': ['customername', 'cloud', 'releasetype', 'status', 'outcome', 'productgaptype'],
  'DPP Program': ['customername', 'cloud', 'status', 'overalleffort', 'outcome'],
  'Alpha/Beta Testing': ['cloud', 'status', 'qualitativequantitative', 'outcome', 'productdevelopmentstage'],
  'Productised Asset': ['customername', 'cloud', 'status', 'outcome', 'requestedby'],
  'Demo&KT': ['customername', 'cloud', 'outcome', 'status']
};

// Fallback headers used only if a sheet has no header row yet.
var DEFAULT_FORM_HEADERS = {
  'Product Evolution': ['Customer Name', 'Submitted by', 'Region', 'Cloud', 'Subvertical', 'VOC Record Date', 'Status', 'Type', 'Interim Status', 'Comments', 'Outcome', 'Approved by CL'],
  'Product Gaps': ['Customer Name', 'Submitted by', 'Region', 'Cloud', 'Subvertical', 'Release Type', 'Status', 'Product Owner', 'GUS Reference', 'Product gap Type', 'Outcome', 'Comments', 'Approved by CL'],
  'DPP Program': ['Customer Name', 'Submitted by', 'Region', 'Cloud', 'Subvertical', 'Status', 'Overall Effort', 'Outcome', 'Comments', 'Approved by CL'],
  'Alpha/Beta Testing': ['Submitted by', 'Region', 'Cloud', 'Subvertical', 'Status', 'Qualitative & Quantitative', 'Outcome', 'Product Development Stage', 'Comments', 'Approved by CL'],
  'Productised Asset': ['Customer Name', 'Submitted by', 'Cloud', 'Subvertical', 'Status', 'Requested By', 'Outcome', 'Comments', 'Approved by CL'],
  'Demo&KT': ['Customer Name', 'Submitted by', 'Subvertical', 'Cloud', 'Status', 'Outcome', 'Comments', 'Approved by CL']
};

/**
* Get the current user's email. Requires:
* 1. appsscript.json oauthScopes must include "https://www.googleapis.com/auth/userinfo.email"
* 2. Web app deployment must use "Execute as: User accessing the web app"
* 3. User must complete OAuth consent when first visiting
*/
function getUserEmail() {
  var email = '';
  try {
    email = Session.getActiveUser().getEmail();
    if (email) return String(email).trim();
  } catch (e) { Logger.log('getActiveUser error: ' + e); }
  try {
    email = Session.getEffectiveUser().getEmail();
    if (email) return String(email).trim();
  } catch (e2) { Logger.log('getEffectiveUser error: ' + e2); }
  return '';
}

function getSafeUserEmail() {
  return getMemoized_('safeUserEmail', function() {
    var actualEmail = String(getUserEmail() || 'anonymous').toLowerCase().trim();
    var overrideEmail = getTestingOverrideEmail_(actualEmail);
    return overrideEmail || actualEmail;
  });
}

function manualAuthorize() {
  var email = getSafeUserEmail();
  Logger.log('Authorized for: ' + email);
  return email;
}

function getCurrentUserEmail() {
  return getSafeUserEmail();
}

function isTestingAdminEmail_(email) {
  return String(email || '').toLowerCase().trim() === TEST_IMPERSONATION_ADMIN_;
}

function getTestingOverrideEmail_(actualEmail) {
  if (!isTestingAdminEmail_(actualEmail)) return '';
  try {
    var value = PropertiesService.getUserProperties().getProperty(TEST_IMPERSONATION_USER_KEY_);
    var normalized = String(value || '').toLowerCase().trim();
    return normalized && normalized.indexOf('@') > 0 ? normalized : '';
  } catch (e) {
    Logger.log('getTestingOverrideEmail_ error: ' + e);
    return '';
  }
}

function getTestingIdentityState() {
  return getMemoized_('testingIdentityState', function() {
    var actualEmail = String(getUserEmail() || 'anonymous').toLowerCase().trim();
    var canImpersonate = isTestingAdminEmail_(actualEmail);
    var impersonationEmail = canImpersonate ? getTestingOverrideEmail_(actualEmail) : '';
    return {
      actualEmail: actualEmail,
      canImpersonate: canImpersonate,
      impersonationEmail: impersonationEmail,
      isImpersonating: !!impersonationEmail,
      effectiveEmail: impersonationEmail || actualEmail
    };
  });
}

function setTestingIdentityOverride(email) {
  var actualEmail = String(getUserEmail() || 'anonymous').toLowerCase().trim();
  if (!isTestingAdminEmail_(actualEmail)) {
    throw new Error('Only the configured test admin can switch users.');
  }
  var normalized = String(email || '').toLowerCase().trim();
  if (!normalized || normalized.indexOf('@') <= 0) {
    throw new Error('Enter a valid user email.');
  }
  PropertiesService.getUserProperties().setProperty(TEST_IMPERSONATION_USER_KEY_, normalized);
  clearRuntimeIdentityCache_();
  return getTestingIdentityState();
}

function clearTestingIdentityOverride() {
  var actualEmail = String(getUserEmail() || 'anonymous').toLowerCase().trim();
  if (!isTestingAdminEmail_(actualEmail)) {
    throw new Error('Only the configured test admin can switch users.');
  }
  PropertiesService.getUserProperties().deleteProperty(TEST_IMPERSONATION_USER_KEY_);
  clearRuntimeIdentityCache_();
  return getTestingIdentityState();
}

/** Returns headers for a category from sheet row 1 (fallbacks to defaults if missing). */
function getFormHeaders(category) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(category);
    var headers = [];

    if (sheet && sheet.getLastColumn() > 0) {
      var rawHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      for (var i = 0; i < rawHeaders.length; i++) {
        var h = String(rawHeaders[i] || '').trim();
        if (h) headers.push(h);
      }
    }

    if (headers.length === 0) {
      headers = (DEFAULT_FORM_HEADERS[category] || []).slice();
    }
    return headers;
  } catch (e) {
    Logger.log('getFormHeaders error: ' + e);
    return (DEFAULT_FORM_HEADERS[category] || []).slice();
  }
}

/** Returns dynamic form schema for a category based on current sheet headers. */
function getFormSchema(category) {
  var headers = getFormHeaders(category);
  var required = getRequiredKeysFromHeaders(headers);
  if (!required || required.length === 0) {
    required = (REQUIRED_FIELDS[category] || []).slice();
  }
  return {
    success: true,
    category: category,
    headers: headers,
    requiredFields: required
  };
}

/** Returns form schemas for all major entry categories in one call (performance optimization). */
function getAllFormSchemas() {
  var cache = CacheService.getScriptCache();
  var cacheKey = 'allFormSchemas:v1';
  var cached = getCachedJson_(cache, cacheKey);
  if (cached) return cached;
  var categories = ['Product Evolution', 'Product Gaps', 'DPP Program', 'Alpha/Beta Testing', 'Productised Asset', 'Demo&KT'];
  var result = {};
  for (var i = 0; i < categories.length; i++) {
    var cat = categories[i];
    result[cat] = getFormSchema(cat);
  }
  putCachedJson_(cache, cacheKey, result, SERVER_CACHE_TTLS_.formSchemas);
  return result;
}

function getAppUrl() {
  return ScriptApp.getService().getUrl();
}

function getHomePageContent() {
  var template = HtmlService.createTemplateFromFile('home');
  template.config = getConfig();
  template.homeUrl = ScriptApp.getService().getUrl();
  return template.evaluate().getContent();
}

function getCellDisplayValue_(value, formula) {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'MMM dd, yyyy');
  }
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
    return String(value).trim();
  }

  if (formula && /^=image\(/i.test(String(formula).trim())) {
    var match = String(formula).match(/=image\(\s*"([^"]+)"/i);
    if (match && match[1]) return String(match[1]).trim();
  }

  var urlMethods = ['getContentUrl', 'getUrl', 'getSourceUrl'];
  for (var i = 0; i < urlMethods.length; i++) {
    try {
      if (value && typeof value[urlMethods[i]] === 'function') {
        var url = value[urlMethods[i]]();
        if (url) return String(url).trim();
      }
    } catch (e) {}
  }

  try {
    var asText = String(value).trim();
    return asText === '[object Object]' ? '' : asText;
  } catch (e2) {
    return '';
  }
}

/** Generic sheet reader used by home dashboards and events. */
function getSheetRows(sheetName) {
  try {
    var target = String(sheetName || '').trim();
    if (!target) return { success: false, message: 'Sheet name is required.', headers: [], rows: [] };
    var cache = CacheService.getScriptCache();
    var cacheKey = 'sheetRows:v2:' + target;
    var cached = getCachedJson_(cache, cacheKey);
    if (cached) return cached;

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(target);
    if (!sheet) return { success: false, message: 'Sheet not found: ' + target, headers: [], rows: [] };

    var lastRow = sheet.getLastRow();
    var lastColumn = sheet.getLastColumn();
    if (lastRow < 1 || lastColumn < 1) return { success: true, headers: [], rows: [] };
    var values = sheet.getRange(1, 1, lastRow, lastColumn).getDisplayValues();
    if (!values || values.length === 0) return { success: true, headers: [], rows: [] };

    var headers = [];
    for (var c = 0; c < values[0].length; c++) {
      headers.push(String(values[0][c] || '').trim());
    }

    var rows = [];
    for (var r = 1; r < values.length; r++) {
      var row = [];
      var hasContent = false;
      for (var j = 0; j < values[r].length; j++) {
        var cellValue = String(values[r][j] || '').trim();
        row.push(cellValue);
        if (cellValue !== '') hasContent = true;
      }
      if (hasContent) rows.push(row);
    }

    var result = { success: true, headers: headers, rows: rows };
    putCachedJson_(cache, cacheKey, result, SERVER_CACHE_TTLS_.sheetRows);
    return result;
  } catch (error) {
    Logger.log('getSheetRows error: ' + error);
    return { success: false, message: 'Unable to read sheet rows: ' + error.toString(), headers: [], rows: [] };
  }
}

/** Returns the number of data rows (excluding header) in the given sheet. Used by home page for dynamic counts. */
function getSheetRecordCount(sheetName) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) return 0;
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return 0;
    var values = sheet.getRange(2, 1, lastRow, sheet.getLastColumn()).getValues();
    var count = 0;
    for (var r = 0; r < values.length; r++) {
      var hasContent = false;
      for (var c = 0; c < values[r].length; c++) {
        if (values[r][c] !== null && values[r][c] !== undefined && String(values[r][c]).trim() !== '') {
          hasContent = true;
          break;
        }
      }
      if (hasContent) count++;
    }
    return count;
  } catch (e) {
    Logger.log('getSheetRecordCount error: ' + e);
    return 0;
  }
}

/** Returns { total, backlogCount, enhancementCount } for Product Evolution sheet.
 *  backlogCount = rows where Interim Status = "Backlog".
 *  enhancementCount = rows where Type = "Product Improvement" OR "Product Enhancement". */
function getProductEvolutionStats() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Product Evolution');
    if (!sheet) return { total: 0, backlogCount: 0, enhancementCount: 0, cloudCounts: {} };
    var values = getSheetMatrix_(sheet);
    if (!values || values.length < 2) return { total: 0, backlogCount: 0, enhancementCount: 0, cloudCounts: {} };
    var headers = values[0];
    var interimStatusCol = -1, typeCol = -1, cloudCol = -1;
    for (var c = 0; c < headers.length; c++) {
      var n = normalizeHeaderKey(String(headers[c] || ''));
      if (n === 'interimstatus') interimStatusCol = c;
      else if (n === 'type') typeCol = c;
      else if (n === 'cloud') cloudCol = c;
    }
    var total = 0, backlogCount = 0, enhancementCount = 0, cloudCounts = {};
    for (var r = 1; r < values.length; r++) {
      if (isBlankRow_(values[r])) continue;
      total++;
      if (interimStatusCol >= 0 && interimStatusCol < values[r].length) {
        var val = String(values[r][interimStatusCol] || '').trim().toLowerCase();
        if (val === 'backlog') backlogCount++;
      }
      if (typeCol >= 0 && typeCol < values[r].length) {
        var typeVal = String(values[r][typeCol] || '').trim().toLowerCase();
        if (typeVal === 'product improvement' || typeVal === 'product enhancement') enhancementCount++;
      }
      if (cloudCol >= 0 && cloudCol < values[r].length) {
        var cloudVal = String(values[r][cloudCol] || '').trim();
        if (cloudVal) cloudCounts[cloudVal] = (cloudCounts[cloudVal] || 0) + 1;
      }
    }
    return { total: total, backlogCount: backlogCount, enhancementCount: enhancementCount, cloudCounts: cloudCounts };
  } catch (e) {
    Logger.log('getProductEvolutionStats error: ' + e);
    return { total: 0, backlogCount: 0, enhancementCount: 0, cloudCounts: {} };
  }
}

/** Returns the number of records in the Productised Asset sheet. Used by Engineering hub for Productized Assets & Tools count. */
function getProductisedAssetCount() {
  try {
    return getSheetRecordCount('Productised Asset');
  } catch (e) {
    Logger.log('getProductisedAssetCount error: ' + e);
    return 0;
  }
}

function getEngineeringHubStats() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Productised Asset');
    if (!sheet) return { total: 0, cloudCounts: {} };
    var values = getSheetMatrix_(sheet);
    if (!values || values.length < 2) return { total: 0, cloudCounts: {} };
    var headers = values[0];
    var cloudCol = -1;
    for (var c = 0; c < headers.length; c++) {
      if (normalizeHeaderKey(String(headers[c] || '')) === 'cloud') {
        cloudCol = c;
        break;
      }
    }
    var total = 0;
    var cloudCounts = {};
    for (var r = 1; r < values.length; r++) {
      if (isBlankRow_(values[r])) continue;
      total++;
      if (cloudCol >= 0 && cloudCol < values[r].length) {
        var cloudVal = String(values[r][cloudCol] || '').trim();
        if (cloudVal) cloudCounts[cloudVal] = (cloudCounts[cloudVal] || 0) + 1;
      }
    }
    return { total: total, cloudCounts: cloudCounts };
  } catch (e) {
    Logger.log('getEngineeringHubStats error: ' + e);
    return { total: 0, cloudCounts: {} };
  }
}

/** Returns { strategicEngagements, betaCount, dppCount } for Beta & DPP tab.
 *  strategicEngagements = Alpha/Beta Testing + DPP Program (sum of both).
 *  betaCount = Alpha/Beta Testing record count.
 *  dppCount = DPP Program record count. */
function getBetaDPPStats() {
  try {
    var sheetNames = ['Alpha/Beta Testing', 'DPP Program'];
    var betaCount = 0;
    var dppCount = 0;
    var cloudCounts = {};
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    for (var s = 0; s < sheetNames.length; s++) {
      var sheetName = sheetNames[s];
      var sheet = ss.getSheetByName(sheetName);
      if (!sheet) continue;
      var values = getSheetMatrix_(sheet);
      if (!values || values.length < 2) continue;
      var headers = values[0];
      var cloudCol = -1;
      for (var c = 0; c < headers.length; c++) {
        if (normalizeHeaderKey(String(headers[c] || '')) === 'cloud') {
          cloudCol = c;
          break;
        }
      }
      var rowCount = 0;
      for (var r = 1; r < values.length; r++) {
        if (isBlankRow_(values[r])) continue;
        rowCount++;
        if (cloudCol >= 0 && cloudCol < values[r].length) {
          var cloudVal = String(values[r][cloudCol] || '').trim();
          if (cloudVal) cloudCounts[cloudVal] = (cloudCounts[cloudVal] || 0) + 1;
        }
      }
      if (sheetName === 'Alpha/Beta Testing') betaCount = rowCount;
      if (sheetName === 'DPP Program') dppCount = rowCount;
    }
    return {
      strategicEngagements: betaCount + dppCount,
      betaCount: betaCount,
      dppCount: dppCount,
      cloudCounts: cloudCounts
    };
  } catch (e) {
    Logger.log('getBetaDPPStats error: ' + e);
    return { strategicEngagements: 0, betaCount: 0, dppCount: 0, cloudCounts: {} };
  }
}

function isCLUser() {
  return getUserAccessProfile_(getSafeUserEmail()).canViewCl;
}

function getRowCloudValues_(headers, row) {
  var values = [];
  for (var c = 0; c < headers.length; c++) {
    var key = normalizeHeaderKey(headers[c]);
    if (key !== 'cloud' && key.indexOf('cloud') < 0) continue;
    var parts = splitMultiValue_(row[c]);
    for (var i = 0; i < parts.length; i++) pushUniqueValue_(values, parts[i]);
  }
  return values;
}

function canAccessClRow_(headers, row, access) {
  if (!access || !access.canViewCl) return false;
  if (access.isSuperUser) return true;
  var rowClouds = getRowCloudValues_(headers, row);
  if (!rowClouds.length) return false;
  for (var i = 0; i < rowClouds.length; i++) {
    if (access.allowedCloudMap[normalizeCloudValue_(rowClouds[i])]) return true;
  }
  return false;
}

function clearPortalCaches_() {
  var cache = CacheService.getScriptCache();
  removeCachedKey_(cache, 'productEvolutionStats:v2');
  removeCachedKey_(cache, 'engineeringHubStats:v1');
}

/** Returns full access profile for boot and CL view controls. */
function getCLAccess() {
  var identity = getTestingIdentityState();
  var profile = getUserAccessProfile_(getSafeUserEmail());
  return {
    hasAccess: profile.canViewCl,
    hasHomeAccess: profile.hasHomeAccess,
    email: profile.email,
    actualEmail: identity.actualEmail,
    canImpersonate: identity.canImpersonate,
    impersonationEmail: identity.impersonationEmail,
    isImpersonating: identity.isImpersonating,
    isCloudLeader: profile.isCloudLeader,
    isClAssociate: profile.isClAssociate,
    isSuperUser: profile.isSuperUser,
    canViewCl: profile.canViewCl,
    canApproveCl: profile.canApproveCl,
    canEditCl: profile.canEditCl,
    allowedClouds: profile.allowedClouds
  };
}

function getBootPayload() {
  return getCLAccess();
}

function getAccessControlAdminData() {
  var access = getUserAccessProfile_(getSafeUserEmail());
  if (!access.isSuperUser) {
    return { success: false, message: 'Access denied.', headers: [], rows: [] };
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Access Control');
    if (!sheet) return { success: false, message: 'Access Control sheet not found.', headers: [], rows: [] };
    var lastRow = sheet.getLastRow();
    var lastColumn = sheet.getLastColumn();
    if (lastColumn < 1 || lastRow < 1) {
      return { success: true, headers: [], rows: [], totalCount: 0 };
    }
    var values = sheet.getRange(1, 1, lastRow, lastColumn).getDisplayValues();
    var headers = values[0] || [];
    var rows = [];
    for (var r = 1; r < values.length; r++) {
      rows.push(values[r]);
    }
    return { success: true, headers: headers, rows: rows, totalCount: rows.length };
  } catch (error) {
    Logger.log('getAccessControlAdminData error: ' + error);
    return { success: false, message: 'Unable to load Access Control data: ' + error.toString(), headers: [], rows: [] };
  }
}

function updateAccessControlCell(rowIndex, headerName, value) {
  var access = getUserAccessProfile_(getSafeUserEmail());
  if (!access.isSuperUser) {
    return { success: false, message: 'Access denied.' };
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Access Control');
    if (!sheet) return { success: false, message: 'Access Control sheet not found.' };

    var rowNum = parseInt(rowIndex, 10);
    if (!rowNum || isNaN(rowNum) || rowNum < 2 || rowNum > sheet.getLastRow()) {
      return { success: false, message: 'Invalid row index: ' + rowIndex };
    }

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var headerKey = normalizeHeaderKey(headerName);
    var colIdx = getSheetColumnIndexByKey_(headers, headerKey);
    if (colIdx < 0) return { success: false, message: 'Column not found.' };

    sheet.getRange(rowNum, colIdx + 1).setValue(value !== undefined && value !== null ? value : '');
    SpreadsheetApp.flush();
    removeCachedKey_(CacheService.getScriptCache(), 'clViewRecords:v2');
    clearPortalCaches_();
    var persisted = String(sheet.getRange(rowNum, colIdx + 1).getDisplayValue() || '');
    return { success: true, value: persisted, message: 'Updated successfully.' };
  } catch (error) {
    Logger.log('updateAccessControlCell error: ' + error);
    return { success: false, message: 'Update failed: ' + error.toString() };
  }
}

function updateAccessControlRow(rowIndex, valuesByHeader) {
  var access = getUserAccessProfile_(getSafeUserEmail());
  if (!access.isSuperUser) {
    return { success: false, message: 'Access denied.' };
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Access Control');
    if (!sheet) return { success: false, message: 'Access Control sheet not found.' };

    var rowNum = parseInt(rowIndex, 10);
    if (!rowNum || isNaN(rowNum) || rowNum < 2 || rowNum > sheet.getLastRow()) {
      return { success: false, message: 'Invalid row index: ' + rowIndex };
    }

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var currentRow = sheet.getRange(rowNum, 1, 1, headers.length).getValues()[0];
    var updatedRow = currentRow.slice();
    var input = valuesByHeader || {};

    for (var c = 0; c < headers.length; c++) {
      var headerText = headers[c];
      if (!Object.prototype.hasOwnProperty.call(input, headerText)) continue;
      updatedRow[c] = input[headerText] !== undefined && input[headerText] !== null ? input[headerText] : '';
    }

    sheet.getRange(rowNum, 1, 1, updatedRow.length).setValues([updatedRow]);
    SpreadsheetApp.flush();
    removeCachedKey_(CacheService.getScriptCache(), 'clViewRecords:v2');
    clearPortalCaches_();

    var persisted = sheet.getRange(rowNum, 1, 1, updatedRow.length).getDisplayValues()[0];
    return { success: true, row: persisted, message: 'Updated successfully.' };
  } catch (error) {
    Logger.log('updateAccessControlRow error: ' + error);
    return { success: false, message: 'Update failed: ' + error.toString() };
  }
}

function appendAccessControlRow() {
  var access = getUserAccessProfile_(getSafeUserEmail());
  if (!access.isSuperUser) {
    return { success: false, message: 'Access denied.' };
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Access Control');
    if (!sheet) return { success: false, message: 'Access Control sheet not found.' };

    var lastColumn = sheet.getLastColumn();
    if (lastColumn < 1) {
      return { success: false, message: 'Access Control sheet has no headers.' };
    }

    var blankRow = [];
    for (var c = 0; c < lastColumn; c++) blankRow.push('');
    sheet.appendRow(blankRow);
    SpreadsheetApp.flush();
    return { success: true, rowIndex: sheet.getLastRow(), message: 'Row added successfully.' };
  } catch (error) {
    Logger.log('appendAccessControlRow error: ' + error);
    return { success: false, message: 'Unable to add row: ' + error.toString() };
  }
}

function createAccessControlRow(valuesByHeader) {
  var access = getUserAccessProfile_(getSafeUserEmail());
  if (!access.isSuperUser) {
    return { success: false, message: 'Access denied.' };
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Access Control');
    if (!sheet) return { success: false, message: 'Access Control sheet not found.' };

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!headers || !headers.length) {
      return { success: false, message: 'Access Control sheet has no headers.' };
    }

    var input = valuesByHeader || {};
    var newRow = [];
    for (var c = 0; c < headers.length; c++) {
      var headerText = headers[c];
      newRow.push(Object.prototype.hasOwnProperty.call(input, headerText) ? (input[headerText] || '') : '');
    }

    sheet.appendRow(newRow);
    SpreadsheetApp.flush();
    removeCachedKey_(CacheService.getScriptCache(), 'clViewRecords:v2');
    clearPortalCaches_();

    var persisted = sheet.getRange(sheet.getLastRow(), 1, 1, newRow.length).getDisplayValues()[0];
    return {
      success: true,
      row: persisted,
      rowIndex: sheet.getLastRow(),
      message: 'Row created successfully.'
    };
  } catch (error) {
    Logger.log('createAccessControlRow error: ' + error);
    return { success: false, message: 'Unable to create row: ' + error.toString() };
  }
}

function getCloudLeaderRecipientsForClouds_(clouds) {
  var data = getAccessControlData();
  var recipients = [];
  for (var i = 0; i < clouds.length; i++) {
    var normalizedCloud = normalizeCloudValue_(clouds[i]);
    if (!normalizedCloud) continue;
    var route = data.cloudRoutes[normalizedCloud];
    if (!route || !route.leaders) continue;
    for (var j = 0; j < route.leaders.length; j++) pushUniqueValue_(recipients, route.leaders[j]);
  }
  return recipients;
}

function getSlackTargetsForClouds_(clouds) {
  var data = getAccessControlData();
  var targets = [];
  for (var i = 0; i < clouds.length; i++) {
    var route = data.cloudRoutes[normalizeCloudValue_(clouds[i])];
    if (!route || !route.slackTargets) continue;
    for (var j = 0; j < route.slackTargets.length; j++) pushUniqueValue_(targets, route.slackTargets[j]);
  }
  return targets;
}

function getNotificationSecret_() {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('GDC_NOTIFICATION_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('GDC_NOTIFICATION_SECRET', secret);
  }
  return secret;
}

function buildNotificationToken_(payload) {
  var finalPayload = {};
  for (var key in payload) {
    if (payload.hasOwnProperty(key)) finalPayload[key] = payload[key];
  }
  finalPayload.v = NOTIFICATION_TOKEN_VERSION_;
  finalPayload.iat = Date.now();
  finalPayload.exp = Date.now() + NOTIFICATION_TOKEN_TTL_MS_;
  finalPayload.nonce = Utilities.getUuid();
  var raw = Utilities.base64EncodeWebSafe(JSON.stringify(finalPayload));
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(raw, getNotificationSecret_()));
  return raw + '.' + sig;
}

function parseNotificationToken_(token) {
  if (!token || token.indexOf('.') < 0) throw new Error('Invalid action token.');
  var parts = token.split('.');
  var raw = parts[0];
  var expectedSig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(raw, getNotificationSecret_()));
  if (parts[1] !== expectedSig) throw new Error('Action token signature is invalid.');
  var payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(raw)).getDataAsString());
  if (!payload || payload.v !== NOTIFICATION_TOKEN_VERSION_) throw new Error('Action token version is invalid.');
  if (!payload.exp || payload.exp < Date.now()) throw new Error('This action link has expired.');
  return payload;
}

function getNotificationUsageKey_(nonce) {
  return 'gdc_notify_used_' + String(nonce || '');
}

function isNotificationTokenUsed_(payload) {
  return !!PropertiesService.getScriptProperties().getProperty(getNotificationUsageKey_(payload.nonce));
}

function markNotificationTokenUsed_(payload) {
  PropertiesService.getScriptProperties().setProperty(getNotificationUsageKey_(payload.nonce), String(Date.now()));
}

function getSheetColumnIndexByKey_(headers, headerKey) {
  for (var c = 0; c < headers.length; c++) {
    if (normalizeHeaderKey(headers[c]) === headerKey) return c;
  }
  return -1;
}

function getSheetColumnIndexesByKey_(headers, headerKey) {
  var matches = [];
  for (var c = 0; c < headers.length; c++) {
    if (normalizeHeaderKey(headers[c]) === headerKey) matches.push(c);
  }
  return matches;
}

function getNotificationRecordContext_(sheetName, rowIndex) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet not found.');
  var rowNum = parseInt(rowIndex, 10);
  if (!rowNum || isNaN(rowNum) || rowNum < 2 || rowNum > sheet.getLastRow()) {
    throw new Error('Record no longer exists.');
  }
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var row = sheet.getRange(rowNum, 1, 1, sheet.getLastColumn()).getValues()[0];
  var cloudValues = getRowCloudValues_(headers, row);
  var submittedIdx = -1;
  for (var i = 0; i < headers.length; i++) {
    if (isSubmittedByHeader(headers[i])) {
      submittedIdx = i;
      break;
    }
  }
  var approvedIdx = getSheetColumnIndexByKey_(headers, 'approvedbycl');
  return {
    sheet: sheet,
    sheetName: sheetName,
    rowNum: rowNum,
    headers: headers,
    row: row,
    cloudValues: cloudValues,
    submittedBy: submittedIdx >= 0 ? String(row[submittedIdx] || '').trim() : '',
    approvedValue: approvedIdx >= 0 ? String(row[approvedIdx] || '').trim() : ''
  };
}

function updateApprovedValueInternal_(sheetName, rowIndex, value) {
  var ctx = getNotificationRecordContext_(sheetName, rowIndex);
  var desiredValue = String(value || '').trim();
  var colIndexes = getSheetColumnIndexesByKey_(ctx.headers, 'approvedbycl');
  if (!colIndexes.length) return { success: false, message: 'Approved by CL column not found.' };
  for (var i = 0; i < colIndexes.length; i++) {
    ctx.sheet.getRange(ctx.rowNum, colIndexes[i] + 1).setValue(desiredValue);
  }
  SpreadsheetApp.flush();
  clearPortalCaches_();
  removeCachedKey_(CacheService.getScriptCache(), 'clViewRecords:v2');
  var persistedValues = [];
  for (var p = 0; p < colIndexes.length; p++) {
    persistedValues.push(String(ctx.sheet.getRange(ctx.rowNum, colIndexes[p] + 1).getDisplayValue() || '').trim());
  }
  var persisted = '';
  for (var j = 0; j < persistedValues.length; j++) {
    if (persistedValues[j]) {
      persisted = persistedValues[j];
      break;
    }
  }
  if (normalizeHeaderKey(persisted) !== normalizeHeaderKey(desiredValue)) {
    return {
      success: false,
      message: 'Approval status could not be verified after update.',
      value: persisted,
      persistedValues: persistedValues,
      context: ctx
    };
  }
  return { success: true, message: 'Updated successfully.', value: persisted, persistedValues: persistedValues, context: ctx };
}

function escapeHtml_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function truncateText_(value, maxLen) {
  var text = String(value == null ? '' : value).trim();
  if (!text || text.length <= maxLen) return text;
  return text.substring(0, maxLen - 1) + '…';
}

function getRecordDisplaySummary_(headers, row) {
  var preferredKeys = ['customername', 'cloud', 'status', 'interimstatus', 'region', 'subvertical', 'outcome', 'comments'];
  var chosen = {};
  var summary = [];
  function pushIfPresent(idx) {
    if (idx < 0 || idx >= headers.length || chosen[idx]) return;
    var value = row[idx];
    var text = value instanceof Date
      ? Utilities.formatDate(value, Session.getScriptTimeZone(), 'MMM dd, yyyy HH:mm')
      : String(value || '').trim();
    if (!text) return;
    chosen[idx] = true;
    summary.push({
      label: getDisplayHeaderName(headers[idx]),
      value: truncateText_(text, 180)
    });
  }
  for (var i = 0; i < preferredKeys.length; i++) {
    pushIfPresent(getSheetColumnIndexByKey_(headers, preferredKeys[i]));
  }
  for (var c = 0; c < headers.length && summary.length < 8; c++) {
    var key = normalizeHeaderKey(headers[c]);
    if (c === 0 || key === 'approvedbycl' || isSubmittedByHeader(headers[c])) continue;
    pushIfPresent(c);
  }
  return summary;
}

function getNotificationSummaryPayload_(summary) {
  return (summary || []).slice(0, 6).map(function(item) {
    return {
      label: truncateText_(item && item.label, 60) || 'Field',
      value: truncateText_(item && item.value, 160) || ''
    };
  }).filter(function(item) {
    return item.value;
  });
}

function buildNotificationActionUrl_(token, mode) {
  var base = ScriptApp.getService().getUrl();
  return base + (base.indexOf('?') >= 0 ? '&' : '?') + 'notify=' + encodeURIComponent(mode) + '&token=' + encodeURIComponent(token);
}

function buildNotificationEmailHtml_(payload) {
  var approveToken = buildNotificationToken_({
    sheetName: payload.sheetName,
    rowIndex: payload.rowIndex,
    actionValue: 'Approved',
    summary: getNotificationSummaryPayload_(payload.summary),
    cloudText: payload.cloudText || '',
    submitter: payload.submitter || ''
  });
  var rejectToken = buildNotificationToken_({
    sheetName: payload.sheetName,
    rowIndex: payload.rowIndex,
    actionValue: 'Rejected',
    summary: getNotificationSummaryPayload_(payload.summary),
    cloudText: payload.cloudText || '',
    submitter: payload.submitter || ''
  });
  var summaryRows = payload.summary.map(function(item) {
    return '<tr>' +
      '<td style="padding:10px 14px;border-bottom:1px solid #e2e8f0;font-weight:700;color:#0f172a;width:180px;">' + escapeHtml_(item.label) + '</td>' +
      '<td style="padding:10px 14px;border-bottom:1px solid #e2e8f0;color:#334155;">' + escapeHtml_(item.value) + '</td>' +
      '</tr>';
  }).join('');

  return {
    html: '<div style="font-family:Arial,sans-serif;background:#f8fafc;padding:24px;">' +
      '<div style="max-width:760px;margin:0 auto;background:#ffffff;border:1px solid #e2e8f0;border-radius:18px;overflow:hidden;">' +
      '<div style="background:#0f172a;padding:22px 28px;color:#ffffff;">' +
      '<div style="font-size:12px;font-weight:700;letter-spacing:0.16em;text-transform:uppercase;opacity:0.8;">GDC OneSalesforce</div>' +
      '<div style="margin-top:8px;font-size:24px;font-weight:700;">Submission Requires Review</div>' +
      '<div style="margin-top:6px;font-size:14px;opacity:0.88;">A new ' + escapeHtml_(payload.sheetName) + ' record was submitted for ' + escapeHtml_(payload.cloudText || 'the selected cloud') + '.</div>' +
      '</div>' +
      '<div style="padding:28px;">' +
      '<div style="display:flex;gap:12px;flex-wrap:wrap;margin-bottom:20px;">' +
      '<div style="background:#eff6ff;color:#1d4ed8;padding:10px 14px;border-radius:999px;font-size:12px;font-weight:700;">Cloud: ' + escapeHtml_(payload.cloudText || 'N/A') + '</div>' +
      '<div style="background:#ecfeff;color:#0f766e;padding:10px 14px;border-radius:999px;font-size:12px;font-weight:700;">Submitted By: ' + escapeHtml_(payload.submitter || 'Unknown') + '</div>' +
      '</div>' +
      '<table style="width:100%;border-collapse:collapse;border:1px solid #e2e8f0;border-radius:14px;overflow:hidden;">' + summaryRows + '</table>' +
      '<div style="margin-top:24px;display:flex;gap:14px;flex-wrap:wrap;">' +
      '<a href="' + escapeHtml_(buildNotificationActionUrl_(approveToken, 'confirm')) + '" style="background:#16a34a;color:#ffffff;text-decoration:none;padding:14px 24px;border-radius:12px;font-weight:700;display:inline-block;">Approve</a>' +
      '<a href="' + escapeHtml_(buildNotificationActionUrl_(rejectToken, 'confirm')) + '" style="background:#dc2626;color:#ffffff;text-decoration:none;padding:14px 24px;border-radius:12px;font-weight:700;display:inline-block;">Reject</a>' +
      '</div>' +
      '<div style="margin-top:14px;font-size:12px;color:#64748b;">These buttons open a confirmation page before any change is applied.</div>' +
      '</div></div></div>',
    text: [
      'GDC OneSalesforce submission requires review',
      '',
      'Activity: ' + payload.sheetName,
      'Cloud: ' + (payload.cloudText || 'N/A'),
      'Submitted by: ' + (payload.submitter || 'Unknown'),
      '',
      payload.summary.map(function(item) { return item.label + ': ' + item.value; }).join('\n'),
      '',
      'Approve: ' + buildNotificationActionUrl_(approveToken, 'confirm'),
      'Reject: ' + buildNotificationActionUrl_(rejectToken, 'confirm')
    ].join('\n')
  };
}

function renderNotificationHtmlPage_(title, bodyHtml) {
  return HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<title>' + escapeHtml_(title) + '</title></head><body style="margin:0;background:#f8fafc;font-family:Arial,sans-serif;color:#0f172a;">' +
    '<div style="max-width:760px;margin:48px auto;padding:0 20px;">' +
    '<div style="background:#ffffff;border:1px solid #e2e8f0;border-radius:18px;overflow:hidden;box-shadow:0 10px 35px rgba(15,23,42,0.08);">' +
    '<div style="background:#0f172a;color:#ffffff;padding:20px 28px;font-size:22px;font-weight:700;">' + escapeHtml_(title) + '</div>' +
    '<div style="padding:28px;">' + bodyHtml + '</div>' +
    '</div></div></body></html>'
  ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderNotificationConfirmPage_(token) {
  try {
    var payload = parseNotificationToken_(token);
    var summary = getNotificationSummaryPayload_(payload.summary);
    if (!summary.length) {
      var ctx = getNotificationRecordContext_(payload.sheetName, payload.rowIndex);
      summary = getRecordDisplaySummary_(ctx.headers, ctx.row);
    }
    var summaryHtml = summary.map(function(item) {
      return '<tr><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;font-weight:700;">' + escapeHtml_(item.label) +
        '</td><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;">' + escapeHtml_(item.value) + '</td></tr>';
    }).join('');
    return renderNotificationHtmlPage_(
      payload.actionValue === 'Approved' ? 'Confirm Approval' : 'Confirm Rejection',
      '<p style="margin-top:0;font-size:15px;color:#334155;">You are about to mark this submission as <strong>' + escapeHtml_(payload.actionValue) + '</strong>.</p>' +
      '<div style="display:flex;gap:12px;flex-wrap:wrap;margin:18px 0 0;">' +
      (payload.cloudText ? '<div style="background:#eff6ff;color:#1d4ed8;padding:10px 14px;border-radius:999px;font-size:12px;font-weight:700;">Cloud: ' + escapeHtml_(payload.cloudText) + '</div>' : '') +
      (payload.submitter ? '<div style="background:#ecfeff;color:#0f766e;padding:10px 14px;border-radius:999px;font-size:12px;font-weight:700;">Submitted By: ' + escapeHtml_(payload.submitter) + '</div>' : '') +
      '</div>' +
      '<table style="width:100%;border-collapse:collapse;border:1px solid #e2e8f0;border-radius:14px;overflow:hidden;margin:18px 0 22px;">' + summaryHtml + '</table>' +
      '<a href="' + escapeHtml_(buildNotificationActionUrl_(token, 'apply')) + '" style="background:' + (payload.actionValue === 'Approved' ? '#16a34a' : '#dc2626') + ';color:#fff;text-decoration:none;padding:14px 24px;border-radius:12px;font-weight:700;display:inline-block;">Confirm ' + escapeHtml_(payload.actionValue) + '</a>'
    );
  } catch (error) {
    return renderNotificationHtmlPage_('Action Unavailable', '<p style="margin:0;color:#b91c1c;">' + escapeHtml_(error.message || error) + '</p>');
  }
}

function applyNotificationAction_(token) {
  var payload = parseNotificationToken_(token);
  if (isNotificationTokenUsed_(payload)) throw new Error('This action link has already been used.');
  var result = updateApprovedValueInternal_(payload.sheetName, payload.rowIndex, payload.actionValue);
  if (!result.success) throw new Error(result.message || 'Unable to update the record.');
  markNotificationTokenUsed_(payload);
  return { payload: payload, result: result };
}

function renderNotificationResultPage_(token) {
  try {
    var applied = applyNotificationAction_(token);
    return renderNotificationHtmlPage_(
      applied.payload.actionValue === 'Approved' ? 'Approval Completed' : 'Rejection Completed',
      '<p style="margin-top:0;font-size:15px;color:#334155;">The record in <strong>' + escapeHtml_(applied.payload.sheetName) + '</strong> has been updated to <strong>' + escapeHtml_(applied.result.value || applied.payload.actionValue) + '</strong>.</p>'
    );
  } catch (error) {
    var message = String(error && error.message ? error.message : error || '');
    if (message.indexOf('SpreadsheetApp.getActiveSpreadsheet') >= 0) {
      message = 'This approval link needs an authorized web-app session. Open the portal once in your browser, complete authorization if prompted, and then retry the email action.';
    }
    return renderNotificationHtmlPage_('Action Failed', '<p style="margin:0;color:#b91c1c;">' + escapeHtml_(message) + '</p>');
  }
}

/** Fetch ALL records from all data sheets (for CL View only). */
function getAllSheetData() {
  var access = getUserAccessProfile_(getSafeUserEmail());
  if (!access.canViewCl) {
    return { success: false, message: 'Access denied.', records: [], email: access.email };
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allSheets = ss.getSheets();
    var skipSheets = getSkipSheets_();
    var allRecords = [];

    for (var s = 0; s < allSheets.length; s++) {
      var sheet = allSheets[s];
      var sheetName = sheet.getName();
      if (skipSheets.indexOf(sheetName) >= 0) continue;

      var values = getSheetMatrix_(sheet);
      if (!values || values.length < 2) continue;

      var headers = values[0];
      for (var r = 1; r < values.length; r++) {
        var row = values[r];
        if (isBlankRow_(row)) continue;
        if (!canAccessClRow_(headers, row, access)) continue;
        allRecords.push(buildSubmissionRecord_(sheetName, headers, row, r + 1));
      }
    }

    allRecords.sort(function(a, b) { return (b.sortDate || 0) - (a.sortDate || 0); });
    Logger.log('getAllSheetData: ' + allRecords.length + ' records for CL view');
    return {
      success: true,
      records: allRecords,
      email: access.email,
      totalCount: allRecords.length,
      canApproveCl: access.canApproveCl,
      canEditCl: access.canEditCl,
      allowedClouds: access.allowedClouds,
      isSuperUser: access.isSuperUser
    };
  } catch (error) {
    Logger.log('getAllSheetData error: ' + error);
    return { success: false, message: 'Retrieval Error: ' + error.toString(), records: [], email: 'unknown' };
  }
}

function updateClRecordField(sheetName, rowIndex, headerName, value) {
  var access = getUserAccessProfile_(getSafeUserEmail());
  if (!access.canEditCl) {
    return { success: false, message: 'Access denied. You do not have edit permission.' };
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) return { success: false, message: 'Sheet not found.' };

    var rowNum = parseInt(rowIndex, 10);
    if (!rowNum || isNaN(rowNum) || rowNum < 2 || rowNum > sheet.getLastRow()) {
      return { success: false, message: 'Invalid row index: ' + rowIndex };
    }

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var row = sheet.getRange(rowNum, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!canAccessClRow_(headers, row, access)) {
      return { success: false, message: 'Access denied for this record.' };
    }

    var headerKey = normalizeHeaderKey(headerName);
    var colIdx = -1;
    for (var c = 0; c < headers.length; c++) {
      if (normalizeHeaderKey(headers[c]) === headerKey) {
        colIdx = c + 1;
        break;
      }
    }

    if (colIdx <= 0) return { success: false, message: 'Column not found.' };
    if (colIdx === 1) return { success: false, message: 'Created timestamp cannot be edited.' };
    if (headerKey === 'approvedbycl' && !access.canApproveCl) {
      return { success: false, message: 'Access denied. Approval is restricted to Cloud Leaders and Super Users.' };
    }

    sheet.getRange(rowNum, colIdx).setValue(value !== undefined && value !== null ? value : '');
    SpreadsheetApp.flush();
    clearPortalCaches_();

    var persisted = String(sheet.getRange(rowNum, colIdx).getDisplayValue() || '').trim();
    return { success: true, message: 'Updated successfully.', value: persisted };
  } catch (error) {
    Logger.log('updateClRecordField error: ' + error);
    return { success: false, message: 'Update failed: ' + error.toString() };
  }
}

function updateApprovedByCL(sheetName, rowIndex, value) {
  var access = getUserAccessProfile_(getSafeUserEmail());
  if (!access.canApproveCl) {
    return { success: false, message: 'Access denied. Only Cloud Leaders and Super Users can update approval status.' };
  }
  if (value !== '' && value !== 'Approved' && value !== 'Rejected') {
    return { success: false, message: 'Invalid value. Use Approved, Rejected, or leave blank.' };
  }
  var ctx = getNotificationRecordContext_(sheetName, rowIndex);
  if (!canAccessClRow_(ctx.headers, ctx.row, access)) {
    return { success: false, message: 'Access denied for this record.' };
  }
  return updateApprovedValueInternal_(sheetName, rowIndex, value || '');
}

function exportClCategoryCsv(sheetName) {
  var access = getUserAccessProfile_(getSafeUserEmail());
  if (!access.canViewCl) {
    return { success: false, message: 'Access denied.', csv: '' };
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) return { success: false, message: 'Sheet not found.', csv: '' };

    var values = getSheetMatrix_(sheet);
    if (!values || values.length < 2) {
      return { success: false, message: 'No records available to export.', csv: '' };
    }

    var headers = values[0];
    var rows = [headers];
    for (var r = 1; r < values.length; r++) {
      var row = values[r];
      if (isBlankRow_(row)) continue;
      if (!canAccessClRow_(headers, row, access)) continue;
      rows.push(row);
    }

    if (rows.length === 1) {
      return { success: false, message: 'No records available to export.', csv: '' };
    }

    var csvRows = [];
    for (var i = 0; i < rows.length; i++) {
      var csvCells = [];
      for (var c = 0; c < rows[i].length; c++) {
        var val = rows[i][c];
        if (val instanceof Date) {
          val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
        }
        var str = val !== null && val !== undefined ? String(val) : '';
        if (str.indexOf(',') >= 0 || str.indexOf('"') >= 0 || str.indexOf('\n') >= 0) {
          str = '"' + str.replace(/"/g, '""') + '"';
        }
        csvCells.push(str);
      }
      csvRows.push(csvCells.join(','));
    }

    return {
      success: true,
      csv: csvRows.join('\n'),
      filename: String(sheetName || 'export').replace(/\s+/g, '_') + '_' +
        Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmm') + '.csv'
    };
  } catch (error) {
    Logger.log('exportClCategoryCsv error: ' + error);
    return { success: false, message: error.toString(), csv: '' };
  }
}

/** Export allowed CL View data into a single XLSX workbook with one tab per activity. */
function enrichFormData(data) {
  var enriched = {};
  for (var key in data) {
    if (data.hasOwnProperty(key)) {
      var val = data[key];
      if (val === undefined || val === null) {
        enriched[key] = '';
      } else if (typeof val === 'string') {
        enriched[key] = val.trim().replace(/\s+/g, ' ');
      } else {
        enriched[key] = val;
      }
    }
  }
  return enriched;
}

function isRequiredHeader(header) {
  return /\*/.test(String(header || ''));
}

function getDisplayHeaderName(header) {
  return String(header || '').replace(/\*/g, '').trim();
}

function getRequiredKeysFromHeaders(headers) {
  var required = [];
  if (!headers || !headers.length) return required;
  for (var i = 0; i < headers.length; i++) {
    if (!isRequiredHeader(headers[i])) continue;
    var key = normalizeHeaderKey(getDisplayHeaderName(headers[i]));
    if (key && required.indexOf(key) < 0) required.push(key);
  }
  return required;
}

function validateRequiredKeys(requiredKeys, data) {
  if (!requiredKeys || requiredKeys.length === 0) return { valid: true, missing: [] };
  var missing = [];
  for (var i = 0; i < requiredKeys.length; i++) {
    var k = requiredKeys[i];
    var val = data[k];
    if (val === undefined || val === null || String(val).trim() === '') {
      missing.push(k);
    }
  }
  return { valid: missing.length === 0, missing: missing };
}

function validateRequiredFields(category, data) {
  return validateRequiredKeys(REQUIRED_FIELDS[category], data);
}

function normalizeHeaderKey(header) {
  return String(header || '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase();
}

/** Returns true if header represents a "Submitted by" column (flexible matching). */
function isSubmittedByHeader(header) {
  var n = normalizeHeaderKey(String(header || '').trim());
  return n === 'submittedby' || n === 'submitted' || n === 'submitter' || (n.indexOf('submitted') >= 0 && n.indexOf('by') >= 0);
}

/** Get value for a sheet column by header-name match. Uses enriched data and config headers for mapping. */
function getValueForSheetHeader(sheetHeader, enriched, configHeaders, userEmail) {
  var n = normalizeHeaderKey(String(sheetHeader || '').trim());
  if (!n) return '';
  if (n === 'timestamp') return new Date();
  if (isSubmittedByHeader(sheetHeader)) return userEmail || '';
  for (var i = 0; i < configHeaders.length; i++) {
    if (normalizeHeaderKey(configHeaders[i]) === n) {
      var val = enriched[n];
      return (val !== undefined && val !== null) ? val : '';
    }
  }
  return '';
}

function getColumnUniqueValues(sheetName, headerName) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) return [];
    var values = sheet.getDataRange().getValues();
    if (values.length < 2) return [];
    var headers = values[0];
    var key = normalizeHeaderKey(headerName);
    var colIdx = -1;
    for (var c = 0; c < headers.length; c++) {
      if (normalizeHeaderKey(headers[c]) === key) {
        colIdx = c;
        break;
      }
    }
    if (colIdx === -1) return [];
    var unique = {};
    for (var r = 1; r < values.length; r++) {
      var str = String(values[r][colIdx] || '').trim();
      if (str) unique[str] = true;
    }
    return Object.keys(unique).sort();
  } catch (e) {
    Logger.log('getColumnUniqueValues error: ' + e);
    return [];
  }
}

function getSuggestionsForForm(sheetName, fieldNames) {
  var headerMap = {
    projectname: 'Project Name',
    customername: 'Customer Name',
    cloud: 'Cloud',
    subvertical: 'Subvertical',
    requestedby: 'Requested By'
  };
  var result = {};
  for (var i = 0; i < fieldNames.length; i++) {
    var field = fieldNames[i];
    var header = headerMap[field] || field;
    result[field] = getColumnUniqueValues(sheetName, header);
  }
  return result;
}

function getPreferredNotificationSender_() {
  return {
    replyTo: NOTIFICATION_REPLY_TO_,
    name: NOTIFICATION_SENDER_NAME_
  };
}

function buildSubmissionNotificationPayload_(sheetName, rowIndex) {
  var ctx = getNotificationRecordContext_(sheetName, rowIndex);
  var customerIdx = getSheetColumnIndexByKey_(ctx.headers, 'customername');
  var customerName = customerIdx >= 0 ? String(ctx.row[customerIdx] || '').trim() : '';
  return {
    sheetName: sheetName,
    rowIndex: rowIndex,
    submitter: ctx.submittedBy,
    cloudValues: ctx.cloudValues,
    cloudText: ctx.cloudValues.join(', '),
    customerName: customerName,
    summary: getRecordDisplaySummary_(ctx.headers, ctx.row),
    context: ctx
  };
}

function sendSubmissionNotificationEmail_(payload) {
  var recipients = getCloudLeaderRecipientsForClouds_(payload.cloudValues || []);
  if (!recipients.length) {
    Logger.log('sendSubmissionNotificationEmail_: no Cloud Leader recipients for ' + (payload.cloudText || '(no cloud)'));
    return { success: false, skipped: true, message: 'No Cloud Leader recipients found.' };
  }

  var subjectBits = ['GDC OneSalesforce', 'Approval Needed', payload.sheetName];
  if (payload.cloudText) subjectBits.push(payload.cloudText);
  if (payload.customerName) subjectBits.push(payload.customerName);
  var subject = subjectBits.join(' | ');
  var body = buildNotificationEmailHtml_(payload);
  var sender = getPreferredNotificationSender_();
  var mailOptions = {
    to: recipients.join(','),
    subject: subject,
    body: body.text,
    htmlBody: body.html,
    cc: payload.submitter || '',
    replyTo: sender.replyTo,
    name: sender.name
  };
  MailApp.sendEmail(mailOptions);
  return { success: true, recipients: recipients };
}

function postSlackSubmissionNotification_(payload) {
  var scriptProps = PropertiesService.getScriptProperties();
  var botToken = String(scriptProps.getProperty('SLACK_BOT_TOKEN') || '').trim();
  var targets = getSlackTargetsForClouds_(payload.cloudValues || []);
  if (!botToken || !targets.length) {
    Logger.log('postSlackSubmissionNotification_: skipped due to missing token or targets.');
    return { success: false, skipped: true, message: 'Slack is not configured.' };
  }

  var lines = [
    '*GDC OneSalesforce submission requires review*',
    '*Activity:* ' + payload.sheetName,
    '*Cloud:* ' + (payload.cloudText || 'N/A'),
    '*Submitted by:* ' + (payload.submitter || 'Unknown')
  ];
  if (payload.customerName) lines.push('*Customer:* ' + payload.customerName);
  var summary = payload.summary.slice(0, 5).map(function(item) {
    return '• *' + item.label + ':* ' + item.value;
  });
  var text = lines.concat(summary).join('\n');

  var results = [];
  for (var i = 0; i < targets.length; i++) {
    try {
      var response = UrlFetchApp.fetch('https://slack.com/api/chat.postMessage', {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + botToken },
        payload: JSON.stringify({
          channel: targets[i],
          text: text,
          unfurl_links: false,
          unfurl_media: false
        }),
        muteHttpExceptions: true
      });
      results.push({ target: targets[i], responseCode: response.getResponseCode(), body: response.getContentText() });
    } catch (error) {
      Logger.log('postSlackSubmissionNotification_ target ' + targets[i] + ' failed: ' + error);
      results.push({ target: targets[i], error: String(error) });
    }
  }
  return { success: true, results: results };
}

function saveData(category, data, headers) {
  try {
    headers = (headers && headers.length) ? headers : getFormHeaders(category);
    if (!headers || headers.length === 0) {
      return { success: false, message: 'No headers found for category: ' + category };
    }

    var enriched = enrichFormData(data);
    var requiredFromHeader = getRequiredKeysFromHeaders(headers);
    var validation = (requiredFromHeader && requiredFromHeader.length > 0)
      ? validateRequiredKeys(requiredFromHeader, enriched)
      : validateRequiredFields(category, enriched);
    if (!validation.valid) {
      var labels = [];
      for (var m = 0; m < validation.missing.length; m++) {
        var k = validation.missing[m];
        for (var h = 0; h < headers.length; h++) {
          if (normalizeHeaderKey(headers[h]) === k) {
            labels.push(getDisplayHeaderName(headers[h]));
            break;
          }
        }
        if (labels.length <= m) labels.push(k);
      }
      return { success: false, message: 'Missing required fields: ' + labels.join(', ') };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(category);
    var userEmail = getSafeUserEmail();
    enriched.submittedby = userEmail;

    if (!sheet) {
      sheet = ss.insertSheet(category);
      var otherHeaders = [];
      for (var hi = 0; hi < headers.length; hi++) {
        if (!isSubmittedByHeader(headers[hi])) otherHeaders.push(headers[hi]);
      }
      var fullHeaders = ['Timestamp', 'Submitted by'].concat(otherHeaders);
      sheet.appendRow(fullHeaders);
      sheet.getRange(1, 1, 1, fullHeaders.length).setFontWeight('bold').setBackground('#f1f5f9').setVerticalAlignment('middle');
      sheet.setFrozenRows(1);
      Logger.log('Created sheet: ' + category);
    } else {
      var existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      var hasSubmittedBy = false;
      for (var h = 0; h < existingHeaders.length; h++) {
        if (isSubmittedByHeader(existingHeaders[h])) { hasSubmittedBy = true; break; }
      }
      if (!hasSubmittedBy) {
        sheet.insertColumnAfter(1);
        sheet.getRange(1, 2).setValue('Submitted by').setFontWeight('bold').setBackground('#f1f5f9');
        existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        Logger.log('Added Submitted by column to ' + category);
      }
    }

    var sheetHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var row = [];
    for (var c = 0; c < sheetHeaders.length; c++) {
      row.push(getValueForSheetHeader(sheetHeaders[c], enriched, headers, userEmail));
    }
    sheet.appendRow(row);
    SpreadsheetApp.flush();
    var savedRowIndex = sheet.getLastRow();
    removeCachedKey_(CacheService.getScriptCache(), 'clViewRecords:v2');
    removeCachedKey_(CacheService.getScriptCache(), 'productEvolutionStats:v2');
    removeCachedKey_(CacheService.getScriptCache(), 'engineeringHubStats:v1');
    try {
      var notificationPayload = buildSubmissionNotificationPayload_(category, savedRowIndex);
      sendSubmissionNotificationEmail_(notificationPayload);
      postSlackSubmissionNotification_(notificationPayload);
    } catch (notificationError) {
      Logger.log('submission notification error: ' + notificationError);
    }
    Logger.log('Saved record to ' + category + ' for ' + userEmail);
    return { success: true, message: 'Record successfully saved.', email: userEmail };
  } catch (error) {
    Logger.log('saveData error: ' + error);
    return { success: false, message: 'Save Error: ' + error.toString() };
  }
}

function getUserSubmissions() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allSheets = ss.getSheets();
    var loggedInEmail = getSafeUserEmail();

    if (loggedInEmail === 'anonymous') {
      return { success: false, message: 'Unable to identify user.', records: [], email: loggedInEmail };
    }

    var skipSheets = getSkipSheets_();
    var allRecords = [];

    for (var s = 0; s < allSheets.length; s++) {
      var sheet = allSheets[s];
      var sheetName = sheet.getName();
      if (skipSheets.indexOf(sheetName) >= 0) continue;

      var values = getSheetMatrix_(sheet);
      if (!values || values.length < 2) continue;

      var headers = values[0];
      var emailIdx = -1;
      for (var c = 0; c < headers.length; c++) {
        if (isSubmittedByHeader(headers[c])) {
          emailIdx = c;
          break;
        }
      }
      if (emailIdx === -1) continue;

      for (var r = 1; r < values.length; r++) {
        var rowEmail = String(values[r][emailIdx] || '').toLowerCase().trim();
        if (rowEmail !== loggedInEmail) continue;
        allRecords.push(buildSubmissionRecord_(sheetName, headers, values[r], r + 1));
      }
    }

    allRecords.sort(function(a, b) { return (b.sortDate || 0) - (a.sortDate || 0); });
    Logger.log('getUserSubmissions: ' + allRecords.length + ' records for ' + loggedInEmail);
    return { success: true, records: allRecords, email: loggedInEmail, totalCount: allRecords.length };
  } catch (error) {
    Logger.log('getUserSubmissions error: ' + error);
    return { success: false, message: 'Retrieval Error: ' + error.toString(), records: [], email: 'unknown' };
  }
}
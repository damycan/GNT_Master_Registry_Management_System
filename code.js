const SCRIPT_SALT = 'gnt_saas_attendance_salt_v2';
const DEFAULT_DEV_CODE = 'admin123';
const DEFAULT_CONSULTATION_URL =
  'https://wa.me/256746803012?text=Hello%20Genesis%20Net%20Technologies%2C%20I%20would%20like%20a%20system%20consultation.';

const DEFAULT_ADMIN_CONFIG = Object.freeze({
  ORG_NAME: 'HARVAN INTERNATIONAL INSTITUTE',
  LATE_HOUR: 8,
  LATE_MINUTE: 30,
  SHOW_AUTH_METHOD: true,
  CAMERA_ENABLED: true,
  VOICE_ENABLED: true,
  VOICE_LOGIN_MSG: 'Thank you {firstName}',
  VOICE_LOGOUT_MSG: 'Goodbye {firstName}',
  WORD_OF_DAY: 'Welcome to work. Please sign in on time.',
  BG_IMAGE_URL: '',
  LAN_ONLY_MODE: false,
  LAN_NETWORK_NAME: 'Office LAN / Wi-Fi',
  ALLOWED_LAN_SUBNETS: '',
  KIOSK_DEVICE_KEY: ''
});

function doGet(e) {
  const view = e && e.parameter && String(e.parameter.view || '').toLowerCase();
  if (view === 'developer') {
    return HtmlService.createHtmlOutputFromFile('developer')
      .setTitle('Genesis Net Technologies — Developer Licensing Portal')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Genesis Net Technologies — Staff Attendance & Payroll')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  let req = {};
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    req = JSON.parse(raw);
  } catch (_) {
    return jsonResponse_({ ok: false, error: 'Invalid JSON payload.' });
  }
  return jsonResponse_(handleClientRequest(req));
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function hashSecret_(raw) {
  const clean = String(raw || '').trim();
  if (!clean) return '';
  if (clean.indexOf('sha256:') === 0) return clean;
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    SCRIPT_SALT + '::' + clean,
    Utilities.Charset.UTF_8
  );
  return 'sha256:' + bytes.map((b) => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

function verifySecret_(plainOrHashed, storedValue) {
  const input = String(plainOrHashed || '').trim();
  const stored = String(storedValue || '').trim();
  if (!input || !stored) return false;
  if (stored.indexOf('sha256:') === 0) return hashSecret_(input) === stored;
  return input === stored;
}

function issueSessionToken_(scope, subjectId, role) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put(
    'GNT_SESS_' + token,
    JSON.stringify({ scope: scope, subjectId: subjectId, role: role || scope, issuedAt: Date.now() }),
    21600
  );
  return token;
}

function validateSessionToken_(token, expectedScope, requiredRole) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('GNT_SESS_' + String(token).trim());
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw);
    if (expectedScope && parsed.scope !== expectedScope) return null;
    if (requiredRole && String(parsed.role || '').toUpperCase() !== String(requiredRole).toUpperCase()) {
      return null;
    }
    return parsed;
  } catch (_) {
    return null;
  }
}

function getWebAppBaseUrl_() {
  try {
    const url = ScriptApp.getService().getUrl();
    if (url) return url;
  } catch (_) {}
  return '';
}

function buildClientPortalLink_(licenseKey, baseUrlOverride) {
  const key = encodeURIComponent(String(licenseKey || '').trim());
  const base = String(baseUrlOverride || getWebAppBaseUrl_() || '').trim();
  if (!base) return '?license=' + key;
  return base + (base.indexOf('?') >= 0 ? '&' : '?') + 'license=' + key;
}

function ensureMasterRegistry_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let devSheet = ss.getSheetByName('DevSettings') || ss.insertSheet('DevSettings');
  if (devSheet.getLastRow() === 0) {
    devSheet.getRange(1, 1, 5, 2).setValues([
      ['Setting', 'Value'],
      ['DEV_ACCESS_CODE', hashSecret_(DEFAULT_DEV_CODE)],
      ['LICENSE_PREFIX', 'GNT'],
      ['DEFAULT_SHEET_MODE', 'AUTO_GENERATED_SHEET'],
      ['CONSULTATION_URL', DEFAULT_CONSULTATION_URL]
    ]);
  }

  let regSheet = ss.getSheetByName('ClientsRegistry') || ss.insertSheet('ClientsRegistry');
  if (regSheet.getLastRow() === 0) {
    regSheet.appendRow([
      'Client ID',
      'Client Name',
      'Client Email',
      'License Key',
      'Client Sheet ID',
      'Storage Mode',
      'Status',
      'Expiry Date',
      'Created At',
      'Expiry Alert Active',
      'Expiry Alert Message'
    ]);
  }
  return { ss: ss, devSheet: devSheet, regSheet: regSheet };
}

function getDevSettingsMap_() {
  const { devSheet } = ensureMasterRegistry_();
  const map = {
    DEV_ACCESS_CODE: hashSecret_(DEFAULT_DEV_CODE),
    LICENSE_PREFIX: 'GNT',
    DEFAULT_SHEET_MODE: 'AUTO_GENERATED_SHEET',
    CONSULTATION_URL: DEFAULT_CONSULTATION_URL
  };
  if (devSheet.getLastRow() >= 2) {
    devSheet.getRange(2, 1, devSheet.getLastRow() - 1, 2).getValues().forEach((r) => {
      const k = String(r[0] || '').trim();
      if (k) map[k] = String(r[1] ?? '').trim();
    });
  }
  return map;
}

function saveDevSettingsMap_(updates) {
  const { devSheet } = ensureMasterRegistry_();
  const current = getDevSettingsMap_();
  const nextPrefix =
    String(updates.licensePrefix || current.LICENSE_PREFIX || 'GNT')
      .replace(/[^A-Za-z0-9]/g, '')
      .toUpperCase() || 'GNT';
  const nextConsult = String(updates.consultationUrl || current.CONSULTATION_URL || DEFAULT_CONSULTATION_URL).trim();
  const nextCode =
    updates.newDevCode && String(updates.newDevCode).trim().length >= 4
      ? hashSecret_(String(updates.newDevCode).trim())
      : current.DEV_ACCESS_CODE;

  const rows = [
    ['Setting', 'Value'],
    ['DEV_ACCESS_CODE', nextCode],
    ['LICENSE_PREFIX', nextPrefix],
    ['DEFAULT_SHEET_MODE', current.DEFAULT_SHEET_MODE || 'AUTO_GENERATED_SHEET'],
    ['CONSULTATION_URL', nextConsult]
  ];
  devSheet.clearContents();
  devSheet.getRange(1, 1, rows.length, 2).setValues(rows);
  return { licensePrefix: nextPrefix, consultationUrl: nextConsult };
}

function findClientByLicense_(licenseKey) {
  const target = String(licenseKey || '').trim();
  if (!target) return null;
  const { regSheet } = ensureMasterRegistry_();
  if (regSheet.getLastRow() < 2) return null;
  const rows = regSheet.getRange(2, 1, regSheet.getLastRow() - 1, 11).getValues();
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[3] || '').trim() === target) {
      return {
        rowIndex: i + 2,
        clientId: String(r[0] || '').trim(),
        clientName: String(r[1] || '').trim(),
        clientEmail: String(r[2] || '').trim(),
        licenseKey: String(r[3] || '').trim(),
        clientSheetId: String(r[4] || '').trim(),
        storageMode: String(r[5] || '').trim(),
        status: String(r[6] || 'Active').trim(),
        expiryDate:
          r[7] instanceof Date
            ? Utilities.formatDate(r[7], Session.getScriptTimeZone(), 'yyyy-MM-dd')
            : String(r[7] || '').trim(),
        createdAt: String(r[8] || '').trim(),
        expiryAlertActive: String(r[9] || '').toLowerCase() === 'true',
        expiryAlertMessage: String(r[10] || '').trim()
      };
    }
  }
  return null;
}

function evaluateLicense_(licenseKey) {
  const client = findClientByLicense_(licenseKey);
  if (!client) {
    return {
      valid: false,
      status: 'Unregistered',
      message: 'License key not found in registry.',
      expiryAlertActive: false,
      expiryAlertMessage: ''
    };
  }
  if (client.status.toUpperCase() !== 'ACTIVE') {
    return {
      valid: false,
      status: client.status || 'Suspended',
      message: 'Client license status is ' + client.status + '.',
      expiryAlertActive: client.expiryAlertActive,
      expiryAlertMessage: client.expiryAlertMessage,
      client: client
    };
  }
  if (client.expiryDate) {
    const exp = new Date(client.expiryDate + 'T23:59:59');
    if (!isNaN(exp.getTime()) && exp.getTime() < Date.now()) {
      return {
        valid: false,
        status: 'Expired',
        message: 'Client license expired on ' + client.expiryDate + '.',
        expiryAlertActive: true,
        expiryAlertMessage: client.expiryAlertMessage || 'License expired on ' + client.expiryDate + '.',
        client: client
      };
    }
  }
  return {
    valid: true,
    status: 'Active',
    message: 'License active.',
    expiryAlertActive: client.expiryAlertActive,
    expiryAlertMessage: client.expiryAlertMessage,
    client: client
  };
}

function ensureClientSpreadsheet_(clientName, existingSheetId) {
  let ss = null;
  if (existingSheetId) {
    try {
      ss = SpreadsheetApp.openById(existingSheetId);
    } catch (_) {
      ss = null;
    }
  }
  if (!ss) {
    ss = SpreadsheetApp.create((clientName || 'Client') + ' — Attendance & Payroll');
  }

  const staffSheet = ss.getSheetByName('Staff') || ss.insertSheet('Staff');
  if (staffSheet.getLastRow() === 0) {
    staffSheet.getRange(1, 1, 2, 9).setValues([
      ['Staff ID', 'Name', 'Department', 'PIN', 'Status', 'Hourly Rate', 'Card UID', 'Fingerprint ID', 'Must Change PIN'],
      ['STF-001', 'Ssekaliga Dominic', 'IT', hashSecret_('1234'), 'Active', 5000, '', 'FP-SAMPLE01', false]
    ]);
  }

  const attSheet = ss.getSheetByName('AttendanceLog') || ss.insertSheet('AttendanceLog');
  if (attSheet.getLastRow() === 0) {
    attSheet.appendRow(['Timestamp', 'Date', 'Staff ID', 'Name', 'Department', 'Action', 'Method', 'Notes', 'Snapshot URL']);
  }

  const salSheet = ss.getSheetByName('SalaryRecords') || ss.insertSheet('SalaryRecords');
  if (salSheet.getLastRow() === 0) {
    salSheet.appendRow([
      'Saved At',
      'Range',
      'Staff ID',
      'Name',
      'Days',
      'Late',
      'Hours',
      'Rate (UGX)',
      'Gross (UGX)',
      'Deduction (UGX)',
      'Net Pay (UGX)'
    ]);
  }

  const usersSheet = ss.getSheetByName('DashboardUsers') || ss.insertSheet('DashboardUsers');
  if (usersSheet.getLastRow() === 0) {
    usersSheet.getRange(1, 1, 3, 7).setValues([
      ['User ID', 'Full Name', 'Role', 'Password', 'Permissions', 'Status', 'Must Change Pass'],
      ['admin', 'Main Administrator', 'ADMIN', hashSecret_('admin123'), 'ALL', 'Active', false],
      ['it_admin', 'IT System Admin', 'IT', hashSecret_('1234'), 'ALL', 'Active', true]
    ]);
  }

  const cfgSheet = ss.getSheetByName('AdminConfig') || ss.insertSheet('AdminConfig');
  if (cfgSheet.getLastRow() === 0) {
    cfgSheet.getRange(1, 1, 15, 2).setValues([
      ['Setting', 'Value'],
      ['ORG_NAME', DEFAULT_ADMIN_CONFIG.ORG_NAME],
      ['LATE_HOUR', DEFAULT_ADMIN_CONFIG.LATE_HOUR],
      ['LATE_MINUTE', DEFAULT_ADMIN_CONFIG.LATE_MINUTE],
      ['SHOW_AUTH_METHOD', DEFAULT_ADMIN_CONFIG.SHOW_AUTH_METHOD],
      ['CAMERA_ENABLED', DEFAULT_ADMIN_CONFIG.CAMERA_ENABLED],
      ['VOICE_ENABLED', DEFAULT_ADMIN_CONFIG.VOICE_ENABLED],
      ['VOICE_LOGIN_MSG', DEFAULT_ADMIN_CONFIG.VOICE_LOGIN_MSG],
      ['VOICE_LOGOUT_MSG', DEFAULT_ADMIN_CONFIG.VOICE_LOGOUT_MSG],
      ['WORD_OF_DAY', DEFAULT_ADMIN_CONFIG.WORD_OF_DAY],
      ['BG_IMAGE_URL', DEFAULT_ADMIN_CONFIG.BG_IMAGE_URL],
      ['LAN_ONLY_MODE', DEFAULT_ADMIN_CONFIG.LAN_ONLY_MODE],
      ['LAN_NETWORK_NAME', DEFAULT_ADMIN_CONFIG.LAN_NETWORK_NAME],
      ['ALLOWED_LAN_SUBNETS', DEFAULT_ADMIN_CONFIG.ALLOWED_LAN_SUBNETS],
      ['KIOSK_DEVICE_KEY', DEFAULT_ADMIN_CONFIG.KIOSK_DEVICE_KEY]
    ]);
  }

  const sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1) ss.deleteSheet(sheet1);
  return ss;
}

function getAdminConfigMap_(ss) {
  const cfgSheet = ss.getSheetByName('AdminConfig');
  const out = Object.assign({}, DEFAULT_ADMIN_CONFIG);
  if (!cfgSheet || cfgSheet.getLastRow() < 2) return out;
  cfgSheet.getRange(2, 1, cfgSheet.getLastRow() - 1, 2).getValues().forEach((r) => {
    const k = String(r[0] || '').trim();
    if (k) out[k] = r[1];
  });
  const lh = Number(out.LATE_HOUR);
  const lm = Number(out.LATE_MINUTE);
  out.ORG_NAME = String(out.ORG_NAME || DEFAULT_ADMIN_CONFIG.ORG_NAME).trim() || DEFAULT_ADMIN_CONFIG.ORG_NAME;
  out.LATE_HOUR = Number.isFinite(lh) ? Math.min(23, Math.max(0, Math.round(lh))) : 8;
  out.LATE_MINUTE = Number.isFinite(lm) ? Math.min(59, Math.max(0, Math.round(lm))) : 30;
  out.SHOW_AUTH_METHOD = String(out.SHOW_AUTH_METHOD).toLowerCase() !== 'false';
  out.CAMERA_ENABLED = String(out.CAMERA_ENABLED).toLowerCase() !== 'false';
  out.VOICE_ENABLED = String(out.VOICE_ENABLED).toLowerCase() !== 'false';
  out.VOICE_LOGIN_MSG = String(out.VOICE_LOGIN_MSG || DEFAULT_ADMIN_CONFIG.VOICE_LOGIN_MSG);
  out.VOICE_LOGOUT_MSG = String(out.VOICE_LOGOUT_MSG || DEFAULT_ADMIN_CONFIG.VOICE_LOGOUT_MSG);
  out.WORD_OF_DAY = String(out.WORD_OF_DAY || DEFAULT_ADMIN_CONFIG.WORD_OF_DAY);
  out.BG_IMAGE_URL = String(out.BG_IMAGE_URL || '').trim();
  out.LAN_ONLY_MODE = String(out.LAN_ONLY_MODE).toLowerCase() === 'true';
  out.LAN_NETWORK_NAME = String(out.LAN_NETWORK_NAME || DEFAULT_ADMIN_CONFIG.LAN_NETWORK_NAME).trim();
  out.ALLOWED_LAN_SUBNETS = String(out.ALLOWED_LAN_SUBNETS || '').trim();
  out.KIOSK_DEVICE_KEY = String(out.KIOSK_DEVICE_KEY || '').trim();
  return out;
}

function writeAdminConfigMap_(ss, cfgObj) {
  const cfgSheet = ss.getSheetByName('AdminConfig') || ss.insertSheet('AdminConfig');
  const lh = Math.min(23, Math.max(0, Math.round(Number(cfgObj.LATE_HOUR) || 8)));
  const lm = Math.min(59, Math.max(0, Math.round(Number(cfgObj.LATE_MINUTE) || 30)));
  const clean = {
    ORG_NAME: String(cfgObj.ORG_NAME || DEFAULT_ADMIN_CONFIG.ORG_NAME).trim() || DEFAULT_ADMIN_CONFIG.ORG_NAME,
    LATE_HOUR: lh,
    LATE_MINUTE: lm,
    SHOW_AUTH_METHOD: cfgObj.SHOW_AUTH_METHOD !== undefined ? Boolean(cfgObj.SHOW_AUTH_METHOD) : true,
    CAMERA_ENABLED: cfgObj.CAMERA_ENABLED !== undefined ? Boolean(cfgObj.CAMERA_ENABLED) : true,
    VOICE_ENABLED: cfgObj.VOICE_ENABLED !== undefined ? Boolean(cfgObj.VOICE_ENABLED) : true,
    VOICE_LOGIN_MSG: String(cfgObj.VOICE_LOGIN_MSG || DEFAULT_ADMIN_CONFIG.VOICE_LOGIN_MSG),
    VOICE_LOGOUT_MSG: String(cfgObj.VOICE_LOGOUT_MSG || DEFAULT_ADMIN_CONFIG.VOICE_LOGOUT_MSG),
    WORD_OF_DAY: String(cfgObj.WORD_OF_DAY || DEFAULT_ADMIN_CONFIG.WORD_OF_DAY),
    BG_IMAGE_URL: String(cfgObj.BG_IMAGE_URL || '').trim(),
    LAN_ONLY_MODE: Boolean(cfgObj.LAN_ONLY_MODE),
    LAN_NETWORK_NAME: String(cfgObj.LAN_NETWORK_NAME || DEFAULT_ADMIN_CONFIG.LAN_NETWORK_NAME).trim(),
    ALLOWED_LAN_SUBNETS: String(cfgObj.ALLOWED_LAN_SUBNETS || '').trim(),
    KIOSK_DEVICE_KEY: String(cfgObj.KIOSK_DEVICE_KEY || '').trim()
  };
  const rows = [
    ['Setting', 'Value'],
    ['ORG_NAME', clean.ORG_NAME],
    ['LATE_HOUR', clean.LATE_HOUR],
    ['LATE_MINUTE', clean.LATE_MINUTE],
    ['SHOW_AUTH_METHOD', clean.SHOW_AUTH_METHOD],
    ['CAMERA_ENABLED', clean.CAMERA_ENABLED],
    ['VOICE_ENABLED', clean.VOICE_ENABLED],
    ['VOICE_LOGIN_MSG', clean.VOICE_LOGIN_MSG],
    ['VOICE_LOGOUT_MSG', clean.VOICE_LOGOUT_MSG],
    ['WORD_OF_DAY', clean.WORD_OF_DAY],
    ['BG_IMAGE_URL', clean.BG_IMAGE_URL],
    ['LAN_ONLY_MODE', clean.LAN_ONLY_MODE],
    ['LAN_NETWORK_NAME', clean.LAN_NETWORK_NAME],
    ['ALLOWED_LAN_SUBNETS', clean.ALLOWED_LAN_SUBNETS],
    ['KIOSK_DEVICE_KEY', clean.KIOSK_DEVICE_KEY]
  ];
  cfgSheet.clearContents();
  cfgSheet.getRange(1, 1, rows.length, 2).setValues(rows);
  return clean;
}

function isIpAllowedByLanPolicy_(clientIp, subnetsCsv) {
  const allowed = String(subnetsCsv || '')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
  if (!allowed.length) return true;
  const ip = String(clientIp || '').trim();
  if (!ip) return false;
  return allowed.some((rule) => ip === rule || ip.indexOf(rule) === 0);
}

function getOrCreateClientFolder_(clientName) {
  const rootIter = DriveApp.getFoldersByName('GNT_Attendance_Snapshots');
  const rootFolder = rootIter.hasNext() ? rootIter.next() : DriveApp.createFolder('GNT_Attendance_Snapshots');
  const safeClient = String(clientName || 'DefaultClient').replace(/[\\/:*?"<>|]/g, '_');
  const subIter = rootFolder.getFoldersByName(safeClient);
  return subIter.hasNext() ? subIter.next() : rootFolder.createFolder(safeClient);
}

function saveSnapshotToDrive_(clientName, staffId, action, base64DataUrl) {
  if (!base64DataUrl || String(base64DataUrl).indexOf('data:image/') !== 0) {
    return { url: '', thumbnailUrl: '' };
  }
  const parts = String(base64DataUrl).split(',');
  if (parts.length < 2) return { url: '', thumbnailUrl: '' };
  const mimeMatch = parts[0].match(/data:(image\/[a-zA-Z0-9+.-]+);base64/);
  const mimeType = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  const bytes = Utilities.base64Decode(parts[1]);

  const subFolder = getOrCreateClientFolder_(clientName);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const file = subFolder.createFile(Utilities.newBlob(bytes, mimeType, staffId + '_' + action + '_' + stamp + '.jpg'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const id = file.getId();
  return {
    url: 'https://drive.google.com/file/d/' + id + '/view?usp=sharing',
    thumbnailUrl: 'https://drive.google.com/thumbnail?id=' + id + '&sz=w400'
  };
}

function saveBackgroundToDrive_(clientName, base64DataUrl) {
  if (!base64DataUrl || String(base64DataUrl).indexOf('data:image/') !== 0) {
    return '';
  }
  const parts = String(base64DataUrl).split(',');
  if (parts.length < 2) return '';
  const mimeMatch = parts[0].match(/data:(image\/[a-zA-Z0-9+.-]+);base64/);
  const mimeType = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  const bytes = Utilities.base64Decode(parts[1]);

  const subFolder = getOrCreateClientFolder_(clientName);
  const file = subFolder.createFile(Utilities.newBlob(bytes, mimeType, 'background_' + Date.now() + '.jpg'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1600';
}

function readStaffList_(staffSheet) {
  if (!staffSheet || staffSheet.getLastRow() < 2) return [];
  return staffSheet
    .getRange(2, 1, staffSheet.getLastRow() - 1, 9)
    .getValues()
    .map((r, idx) => ({
      rowIndex: idx + 2,
      staffId: String(r[0] || '').trim(),
      name: String(r[1] || '').trim(),
      department: String(r[2] || '').trim(),
      pin: String(r[3] || '').trim(),
      status: String(r[4] || 'Active').trim(),
      hourlyRate: Math.max(0, Number(r[5]) || 0),
      cardUid: String(r[6] || '').trim(),
      fingerprintId: String(r[7] || '').trim(),
      mustChangePin: String(r[8] || '').toLowerCase() === 'true'
    }))
    .filter((s) => s.staffId);
}

function readAttendanceRows_(attSheet) {
  if (!attSheet || attSheet.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  return attSheet.getRange(2, 1, attSheet.getLastRow() - 1, 9).getValues().map((r) => {
    const rawDate = r[1];
    const dateStr = rawDate instanceof Date ? Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd') : String(rawDate || '').trim();
    return {
      timestamp: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd HH:mm:ss') : String(r[0] || '').trim(),
      date: dateStr,
      staffId: String(r[2] || '').trim(),
      name: String(r[3] || '').trim(),
      department: String(r[4] || '').trim(),
      action: String(r[5] || '').trim().toUpperCase(),
      method: String(r[6] || '').trim(),
      notes: String(r[7] || '').trim(),
      snapshotUrl: String(r[8] || '').trim()
    };
  });
}

function handleClientRequest(req) {
  const action = req && req.action ? String(req.action).trim() : '';
  const payload = (req && req.payload) || {};

  try {
    switch (action) {
      case 'devLogin': {
        const devMap = getDevSettingsMap_();
        if (!verifySecret_(payload.devCode, devMap.DEV_ACCESS_CODE)) {
          return { ok: false, error: 'Invalid developer access code.' };
        }
        return {
          ok: true,
          data: {
            token: issueSessionToken_('DEV', 'developer', 'DEV'),
            licensePrefix: devMap.LICENSE_PREFIX || 'GNT',
            consultationUrl: devMap.CONSULTATION_URL || DEFAULT_CONSULTATION_URL
          }
        };
      }

      case 'saveDevSettings': {
        if (!validateSessionToken_(payload.sessionToken, 'DEV')) {
          return { ok: false, error: 'Developer session expired.' };
        }
        const saved = saveDevSettingsMap_(payload);
        return { ok: true, data: saved };
      }

      case 'listClients': {
        if (!validateSessionToken_(payload.sessionToken, 'DEV')) {
          return { ok: false, error: 'Developer session expired.' };
        }
        const { regSheet } = ensureMasterRegistry_();
        const baseUrl = getWebAppBaseUrl_();
        const clients = [];
        if (regSheet.getLastRow() >= 2) {
          regSheet.getRange(2, 1, regSheet.getLastRow() - 1, 11).getValues().forEach((r) => {
            const key = String(r[3] || '').trim();
            clients.push({
              clientId: r[0],
              clientName: r[1],
              clientEmail: r[2],
              licenseKey: key,
              clientPortalUrl: buildClientPortalLink_(key, baseUrl),
              clientSheetId: r[4],
              storageMode: r[5],
              status: r[6],
              expiryDate:
                r[7] instanceof Date
                  ? Utilities.formatDate(r[7], Session.getScriptTimeZone(), 'yyyy-MM-dd')
                  : String(r[7] || ''),
              createdAt: String(r[8] || ''),
              expiryAlertActive: String(r[9] || '').toLowerCase() === 'true',
              expiryAlertMessage: String(r[10] || '')
            });
          });
        }
        return { ok: true, data: { clients: clients } };
      }

      case 'registerClient': {
        if (!validateSessionToken_(payload.sessionToken, 'DEV')) {
          return { ok: false, error: 'Developer session expired.' };
        }
        const clientName = String(payload.clientName || '').trim();
        const clientEmail = String(payload.clientEmail || '').trim();
        const expiryDate = String(payload.expiryDate || '').trim();
        if (!clientName || !clientEmail) {
          return { ok: false, error: 'Client Name and Client Email are required.' };
        }
        const devMap = getDevSettingsMap_();
        const prefix = (devMap.LICENSE_PREFIX || 'GNT').replace(/[^A-Za-z0-9]/g, '').toUpperCase() || 'GNT';
        const suffix = Utilities.getUuid().slice(0, 6).toUpperCase();
        const clientId = 'CLT-' + suffix;
        const licenseKey = prefix + '-' + new Date().getFullYear() + '-' + suffix;
        const ss = ensureClientSpreadsheet_(clientName, '');
        const { regSheet } = ensureMasterRegistry_();
        regSheet.appendRow([
          clientId,
          clientName,
          clientEmail,
          licenseKey,
          ss.getId(),
          devMap.DEFAULT_SHEET_MODE || 'AUTO_GENERATED_SHEET',
          'Active',
          expiryDate,
          new Date().toISOString(),
          false,
          ''
        ]);
        return {
          ok: true,
          data: {
            clientId: clientId,
            clientName: clientName,
            licenseKey: licenseKey,
            clientPortalUrl: buildClientPortalLink_(licenseKey),
            clientSheetId: ss.getId()
          }
        };
      }

      case 'updateClientLicense': {
        if (!validateSessionToken_(payload.sessionToken, 'DEV')) {
          return { ok: false, error: 'Developer session expired.' };
        }
        const client = findClientByLicense_(payload.licenseKey);
        if (!client) return { ok: false, error: 'Client license not found.' };
        const { regSheet } = ensureMasterRegistry_();
        const validStatuses = ['Active', 'Suspended', 'Expired'];
        const nextStatus = validStatuses.indexOf(payload.status) >= 0 ? payload.status : client.status;
        regSheet.getRange(client.rowIndex, 7).setValue(nextStatus);
        regSheet.getRange(client.rowIndex, 8).setValue(
          payload.expiryDate !== undefined ? String(payload.expiryDate).trim() : client.expiryDate
        );
        regSheet.getRange(client.rowIndex, 10).setValue(Boolean(payload.expiryAlertActive));
        regSheet.getRange(client.rowIndex, 11).setValue(String(payload.expiryAlertMessage || '').trim());
        return { ok: true, data: { licenseKey: client.licenseKey, status: nextStatus } };
      }

      case 'loadRegister': {
        const lic = evaluateLicense_(payload.licenseKey);
        if (!lic.valid || !lic.client) {
          return { ok: false, error: lic.message, data: { license: lic } };
        }
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const cfg = getAdminConfigMap_(ss);
        const publicCfg = Object.assign({}, cfg, { KIOSK_DEVICE_KEY: cfg.KIOSK_DEVICE_KEY ? '__CONFIGURED__' : '' });
        const staffList = readStaffList_(ss.getSheetByName('Staff')).filter((s) => s.status.toLowerCase() === 'active');
        const attRows = readAttendanceRows_(ss.getSheetByName('AttendanceLog'));

        const latestByStaff = {};
        attRows.forEach((r) => {
          latestByStaff[r.staffId.toLowerCase()] = r;
        });

        const publicStaff = staffList.map((s) => {
          const last = latestByStaff[s.staffId.toLowerCase()];
          return {
            staffId: s.staffId,
            name: s.name,
            department: s.department,
            hasPin: Boolean(s.pin),
            hasCard: Boolean(s.cardUid),
            hasFingerprint: Boolean(s.fingerprintId),
            mustChangePin: s.mustChangePin,
            signedIn: Boolean(last && last.action === 'CLOCK_IN'),
            lastAction: last ? last.action : '',
            lastTimestamp: last ? last.timestamp : ''
          };
        });

        return {
          ok: true,
          data: {
            config: publicCfg,
            license: {
              valid: lic.valid,
              status: lic.status,
              expiryAlertActive: lic.expiryAlertActive,
              expiryAlertMessage: lic.expiryAlertMessage
            },
            staff: publicStaff
          }
        };
      }

      case 'logAttendance': {
        const lic = evaluateLicense_(payload.licenseKey);
        if (!lic.valid || !lic.client) return { ok: false, error: lic.message };

        const actionType = String(payload.action || '').toUpperCase();
        if (actionType !== 'CLOCK_IN' && actionType !== 'CLOCK_OUT') {
          return { ok: false, error: 'Invalid attendance action.' };
        }

        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const cfg = getAdminConfigMap_(ss);

        const requiredKioskKey = String(cfg.KIOSK_DEVICE_KEY || '').trim();
        if (requiredKioskKey && String(payload.kioskKey || '').trim() !== requiredKioskKey) {
          return {
            ok: false,
            error: 'Unregistered kiosk device. Ask IT to provision this browser with the Kiosk Device Key.'
          };
        }

        if (cfg.LAN_ONLY_MODE && !isIpAllowedByLanPolicy_(payload.clientIp, cfg.ALLOWED_LAN_SUBNETS)) {
          return {
            ok: false,
            error: 'Sign-in/out blocked by LAN policy (' + (cfg.LAN_NETWORK_NAME || 'Office LAN') + ').'
          };
        }

        const staffList = readStaffList_(ss.getSheetByName('Staff'));
        const q = String(payload.staffQuery || '').trim().toLowerCase();
        const staff = staffList.find(
          (s) => s.staffId.toLowerCase() === q || (s.cardUid && s.cardUid.toLowerCase() === q)
        );
        if (!staff) return { ok: false, error: 'Staff record not found.' };
        if (staff.status.toLowerCase() !== 'active') return { ok: false, error: 'Staff account is inactive.' };

        const method = String(payload.method || 'PIN').toUpperCase();
        if (method === 'CARD' || method === 'RFID') {
          if (!staff.cardUid || String(payload.credential || '').trim().toLowerCase() !== staff.cardUid.toLowerCase()) {
            return { ok: false, error: 'Invalid RFID/Card UID.' };
          }
        } else if (method === 'FINGERPRINT') {
          if (!staff.fingerprintId) {
            return { ok: false, error: 'Fingerprint authentication is disabled for this staff member.' };
          }
          if (String(payload.credential || '').trim() !== staff.fingerprintId) {
            return { ok: false, error: 'Fingerprint template does not match.' };
          }
        } else {
          if (!staff.pin) {
            return { ok: false, error: 'PIN authentication is disabled for this staff member.' };
          }
          if (!verifySecret_(payload.credential, staff.pin)) {
            return { ok: false, error: 'Invalid staff PIN.' };
          }
          if (staff.mustChangePin) {
            return { ok: false, mustChangePin: true, error: 'PIN update required before logging attendance.' };
          }
        }

        const attSheet = ss.getSheetByName('AttendanceLog');
        const attRows = readAttendanceRows_(attSheet);
        let latest = null;
        for (let i = attRows.length - 1; i >= 0; i--) {
          if (attRows[i].staffId.toLowerCase() === staff.staffId.toLowerCase()) {
            latest = attRows[i];
            break;
          }
        }
        const isSignedIn = Boolean(latest && latest.action === 'CLOCK_IN');
        if (actionType === 'CLOCK_OUT' && !isSignedIn) {
          return { ok: false, error: 'Cannot sign out: ' + staff.name + ' is not signed in.' };
        }
        if (actionType === 'CLOCK_IN' && isSignedIn) {
          return { ok: false, error: 'Already signed in: ' + staff.name + '.' };
        }

        const now = new Date();
        const tz = Session.getScriptTimeZone();
        const tsStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
        const dateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');

        const notes = [];
        if (actionType === 'CLOCK_IN') {
          const lateCutoff = cfg.LATE_HOUR * 60 + cfg.LATE_MINUTE;
          const curMin = now.getHours() * 60 + now.getMinutes();
          notes.push(curMin > lateCutoff ? 'Late' : 'On Time');
        } else {
          notes.push('Signed Out');
        }
        if (payload.clientIp) notes.push('IP:' + String(payload.clientIp).trim());

        let snapUrl = '';
        if (cfg.CAMERA_ENABLED && payload.snapshotBase64) {
          try {
            const uploaded = saveSnapshotToDrive_(lic.client.clientName, staff.staffId, actionType, payload.snapshotBase64);
            snapUrl = uploaded.url;
            notes.push('Snapshot saved');
          } catch (_) {
            notes.push('Snapshot fallback');
          }
        } else if (payload.cameraNote) {
          notes.push(String(payload.cameraNote));
        }

        attSheet.appendRow([tsStr, dateStr, staff.staffId, staff.name, staff.department, actionType, method, notes.join(' | '), snapUrl]);
        return {
          ok: true,
          message: staff.name + ' ' + (actionType === 'CLOCK_IN' ? 'signed in' : 'signed out') + ' at ' + tsStr + '.',
          data: { staffId: staff.staffId, name: staff.name, action: actionType, timestamp: tsStr, snapshotUrl: snapUrl }
        };
      }

      case 'updateStaffPin': {
        const lic = evaluateLicense_(payload.licenseKey);
        if (!lic.valid || !lic.client) return { ok: false, error: lic.message };
        const newPin = String(payload.newPin || '').trim();
        if (!/^[A-Za-z0-9]{4,10}$/.test(newPin)) {
          return { ok: false, error: 'New PIN must be 4 to 10 letters/digits.' };
        }
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const staffSheet = ss.getSheetByName('Staff');
        const staffList = readStaffList_(staffSheet);
        const q = String(payload.staffQuery || '').trim().toLowerCase();
        const staff = staffList.find((s) => s.staffId.toLowerCase() === q);
        if (!staff || !staff.pin || !verifySecret_(payload.oldPin, staff.pin)) {
          return { ok: false, error: 'Current PIN is incorrect or PIN is disabled.' };
        }
        staffSheet.getRange(staff.rowIndex, 4).setValue(hashSecret_(newPin));
        staffSheet.getRange(staff.rowIndex, 9).setValue(false);
        return { ok: true, data: { staffId: staff.staffId } };
      }

      case 'registerOrUpdateStaff': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'Unauthorized.' };

        const staffId = String(payload.staffId || '').trim();
        const name = String(payload.name || '').trim();
        const department = String(payload.department || '').trim();
        const pin = String(payload.pin || '').trim();
        const hourlyRate = Math.max(0, Number(payload.hourlyRate) || 0);
        const cardUid = String(payload.cardUid || '').trim();
        const fingerprintId = String(payload.fingerprintId || '').trim();
        const status = String(payload.status || 'Active').trim();

        if (!staffId || !name || !department) {
          return { ok: false, error: 'Staff ID, Full Name, and Department are required.' };
        }
        if (pin && !/^[A-Za-z0-9]{4,10}$/.test(pin)) {
          return { ok: false, error: 'Staff PIN must be 4 to 10 characters.' };
        }

        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const staffSheet = ss.getSheetByName('Staff');
        const existing = readStaffList_(staffSheet).find((s) => s.staffId.toLowerCase() === staffId.toLowerCase());

        if (existing) {
          staffSheet.getRange(existing.rowIndex, 2).setValue(name);
          staffSheet.getRange(existing.rowIndex, 3).setValue(department);
          if (pin) {
            staffSheet.getRange(existing.rowIndex, 4).setValue(hashSecret_(pin));
            staffSheet.getRange(existing.rowIndex, 9).setValue(Boolean(payload.forceChangePin));
          }
          staffSheet.getRange(existing.rowIndex, 5).setValue(status);
          staffSheet.getRange(existing.rowIndex, 6).setValue(hourlyRate);
          staffSheet.getRange(existing.rowIndex, 7).setValue(cardUid);
          staffSheet.getRange(existing.rowIndex, 8).setValue(fingerprintId);
        } else {
          if (!pin) return { ok: false, error: 'Initial PIN (4-10 chars) is required for new staff.' };
          staffSheet.appendRow([
            staffId,
            name,
            department,
            hashSecret_(pin),
            status,
            hourlyRate,
            cardUid,
            fingerprintId,
            Boolean(payload.forceChangePin)
          ]);
        }
        return { ok: true, data: { staffId: staffId } };
      }

      case 'itStaffAuthControl': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN', 'IT');
        if (!lic.valid || !lic.client || !sess) {
          return { ok: false, error: 'IT System Admin authorization required.' };
        }

        const mode = String(payload.mode || '').toUpperCase();
        const targetId = String(payload.staffId || '').trim().toLowerCase();
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const staffSheet = ss.getSheetByName('Staff');
        const staff = readStaffList_(staffSheet).find((s) => s.staffId.toLowerCase() === targetId);
        if (!staff) return { ok: false, error: 'Staff member not found.' };

        if (mode === 'RESET_PIN') {
          const newPin = String(payload.newPin || '').trim();
          if (!/^[A-Za-z0-9]{4,10}$/.test(newPin)) {
            return { ok: false, error: 'New PIN must be 4 to 10 characters.' };
          }
          staffSheet.getRange(staff.rowIndex, 4).setValue(hashSecret_(newPin));
          staffSheet.getRange(staff.rowIndex, 9).setValue(Boolean(payload.forceChangePin));
          return { ok: true, data: { staffId: staff.staffId, mode: mode } };
        }
        if (mode === 'DISABLE_PIN') {
          staffSheet.getRange(staff.rowIndex, 4).setValue('');
          staffSheet.getRange(staff.rowIndex, 9).setValue(false);
          return { ok: true, data: { staffId: staff.staffId, mode: mode } };
        }
        if (mode === 'DISABLE_FINGERPRINT') {
          staffSheet.getRange(staff.rowIndex, 8).setValue('');
          return { ok: true, data: { staffId: staff.staffId, mode: mode } };
        }
        if (mode === 'FORCE_UPDATE_PIN') {
          if (!staff.pin) return { ok: false, error: 'Staff PIN is disabled; reset PIN first.' };
          staffSheet.getRange(staff.rowIndex, 9).setValue(true);
          return { ok: true, data: { staffId: staff.staffId, mode: mode } };
        }
        return { ok: false, error: 'Unsupported IT auth action.' };
      }

      case 'loginDashboardUser': {
        const lic = evaluateLicense_(payload.licenseKey);
        if (!lic.valid || !lic.client) return { ok: false, error: lic.message };
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const usersSheet = ss.getSheetByName('DashboardUsers');
        if (!usersSheet || usersSheet.getLastRow() < 2) return { ok: false, error: 'No dashboard users found.' };
        const target = String(payload.userId || '').trim().toLowerCase();
        const rows = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 7).getValues();
        for (let i = 0; i < rows.length; i++) {
          const r = rows[i];
          if (String(r[0] || '').trim().toLowerCase() === target) {
            if (String(r[5] || 'Active').toLowerCase() !== 'active') return { ok: false, error: 'Account inactive.' };
            if (!verifySecret_(payload.password, r[3])) return { ok: false, error: 'Invalid credentials.' };
            const role = String(r[2] || 'ADMIN').trim().toUpperCase();
            return {
              ok: true,
              data: {
                token: issueSessionToken_('CLIENT_ADMIN', lic.client.clientId + ':' + String(r[0]).trim(), role),
                userId: String(r[0] || '').trim(),
                fullName: String(r[1] || '').trim(),
                role: role,
                mustChangePass: String(r[6] || '').toLowerCase() === 'true'
              }
            };
          }
        }
        return { ok: false, error: 'Invalid credentials.' };
      }

      case 'updateDashboardPassword': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'Unauthorized.' };
        const newPass = String(payload.newPassword || '');
        if (newPass.length < 4 || newPass.length > 10) {
          return { ok: false, error: 'New password must be 4 to 10 characters.' };
        }
        const userId = String(sess.subjectId || '').split(':')[1].toLowerCase();
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const usersSheet = ss.getSheetByName('DashboardUsers');
        const rows = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 7).getValues();
        for (let i = 0; i < rows.length; i++) {
          if (String(rows[i][0] || '').trim().toLowerCase() === userId) {
            if (!verifySecret_(payload.oldPassword, rows[i][3])) {
              return { ok: false, error: 'Current password is incorrect.' };
            }
            usersSheet.getRange(i + 2, 4).setValue(hashSecret_(newPass));
            usersSheet.getRange(i + 2, 7).setValue(false);
            return { ok: true, data: { updated: true } };
          }
        }
        return { ok: false, error: 'User not found.' };
      }

      case 'getAdminConsoleData': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'Unauthorized or session expired.' };

        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const tz = Session.getScriptTimeZone();
        const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
        const staffAll = readStaffList_(ss.getSheetByName('Staff'));
        const staffActive = staffAll.filter((s) => s.status.toLowerCase() === 'active');
        const attRows = readAttendanceRows_(ss.getSheetByName('AttendanceLog'));

        const todayMap = {};
        const signedInIdsToday = {};
        attRows
          .filter((r) => r.date === todayStr)
          .forEach((r) => {
            if (!todayMap[r.staffId]) {
              todayMap[r.staffId] = {
                staffId: r.staffId,
                name: r.name,
                department: r.department,
                signIn: '',
                signOut: '',
                status: ''
              };
            }
            if (r.action === 'CLOCK_IN') {
              todayMap[r.staffId].signIn = r.timestamp;
              todayMap[r.staffId].status = r.notes.indexOf('Late') >= 0 ? 'Late' : 'Present';
              signedInIdsToday[r.staffId.toLowerCase()] = true;
            } else if (r.action === 'CLOCK_OUT') {
              todayMap[r.staffId].signOut = r.timestamp;
            }
          });

        const absentees = staffActive
          .filter((s) => !signedInIdsToday[s.staffId.toLowerCase()])
          .map((s) => ({ staffId: s.staffId, name: s.name, department: s.department }));

        const staffSummary = staffAll.map((s) => ({
          staffId: s.staffId,
          name: s.name,
          department: s.department,
          status: s.status,
          hourlyRate: s.hourlyRate,
          cardUid: s.cardUid,
          hasPin: Boolean(s.pin),
          fingerprintId: s.fingerprintId,
          mustChangePin: s.mustChangePin
        }));

        const usersSheet = ss.getSheetByName('DashboardUsers');
        const dashboardUsers = [];
        if (usersSheet && usersSheet.getLastRow() >= 2) {
          usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 7).getValues().forEach((r) => {
            dashboardUsers.push({
              userId: String(r[0] || '').trim(),
              fullName: String(r[1] || '').trim(),
              role: String(r[2] || '').trim(),
              status: String(r[5] || 'Active').trim()
            });
          });
        }

        const snapshots = attRows
          .filter((r) => r.snapshotUrl || r.notes.indexOf('Snapshot') >= 0)
          .reverse()
          .slice(0, 30)
          .map((r) => {
            const match = r.snapshotUrl.match(/\/d\/([a-zA-Z0-9_-]+)/);
            return {
              staffId: r.staffId,
              name: r.name,
              action: r.action,
              timestamp: r.timestamp,
              snapshotUrl: r.snapshotUrl,
              thumbnailUrl: match && match[1] ? 'https://drive.google.com/thumbnail?id=' + match[1] + '&sz=w400' : '',
              notes: r.notes
            };
          });

        return {
          ok: true,
          data: {
            todayDate: todayStr,
            todayAttendance: Object.keys(todayMap).map((k) => todayMap[k]),
            absentees: absentees,
            staffList: staffSummary,
            dashboardUsers: dashboardUsers,
            snapshots: snapshots
          }
        };
      }

      case 'calculatePayrollRange': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'Unauthorized.' };

        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const staffList = readStaffList_(ss.getSheetByName('Staff'));
        const attRows = readAttendanceRows_(ss.getSheetByName('AttendanceLog'));
        const fromDate = String(payload.fromDate || '1900-01-01');
        const toDate = String(payload.toDate || '2999-12-31');
        const filterStaffId = String(payload.staffId || '').trim();

        const byStaff = {};
        staffList.forEach((s) => {
          byStaff[s.staffId] = {
            staffId: s.staffId,
            name: s.name,
            daysSet: {},
            late: 0,
            openShifts: 0,
            hours: 0,
            rate: s.hourlyRate,
            deduction: 0
          };
        });

        const shifts = [];
        const openByStaff = {};
        attRows
          .filter((r) => r.date >= fromDate && r.date <= toDate && byStaff[r.staffId])
          .forEach((r) => {
            const item = byStaff[r.staffId];
            const dt = new Date(r.timestamp.replace(' ', 'T'));
            if (r.action === 'CLOCK_IN') {
              item.daysSet[r.date] = true;
              if (r.notes.indexOf('Late') >= 0) item.late += 1;
              openByStaff[r.staffId] = {
                date: r.date,
                staffId: r.staffId,
                name: r.name,
                signIn: r.timestamp,
                inTime: !isNaN(dt.getTime()) ? dt : null
              };
            } else if (r.action === 'CLOCK_OUT') {
              const open = openByStaff[r.staffId];
              let hrs = 0;
              if (open && open.inTime && !isNaN(dt.getTime())) {
                hrs = Math.max(0, (dt.getTime() - open.inTime.getTime()) / 3600000);
                item.hours += hrs;
                shifts.push({
                  date: open.date,
                  staffId: r.staffId,
                  name: r.name,
                  signIn: open.signIn,
                  signOut: r.timestamp,
                  hours: Number(hrs.toFixed(2))
                });
                delete openByStaff[r.staffId];
              }
            }
          });

        const rows = Object.keys(byStaff).map((k) => {
          const item = byStaff[k];
          if (openByStaff[k]) item.openShifts += 1;
          return {
            staffId: item.staffId,
            name: item.name,
            days: Object.keys(item.daysSet).length,
            late: item.late,
            openShifts: item.openShifts,
            hours: Number(item.hours.toFixed(2)),
            rate: item.rate,
            deduction: 0
          };
        });

        const filteredShifts = filterStaffId ? shifts.filter((sh) => sh.staffId === filterStaffId) : shifts;
        return { ok: true, data: { rows: rows, shifts: filteredShifts } };
      }

      case 'saveSalaryBatch': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'Unauthorized.' };
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const salSheet = ss.getSheetByName('SalaryRecords');
        const savedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
        const rangeLabel = String(payload.rangeLabel || '');
        (payload.rows || []).forEach((p) => {
          const hours = Math.max(0, Number(p.hours) || 0);
          const rate = Math.max(0, Number(p.rate) || 0);
          const ded = Math.max(0, Number(p.deduction) || 0);
          const gross = Math.round(hours * rate);
          const net = Math.max(0, gross - ded);
          salSheet.appendRow([
            savedAt,
            rangeLabel,
            String(p.staffId || ''),
            String(p.name || ''),
            Math.max(0, Number(p.days) || 0),
            Math.max(0, Number(p.late) || 0),
            hours,
            rate,
            gross,
            ded,
            net
          ]);
        });
        return { ok: true, data: { count: (payload.rows || []).length } };
      }

      case 'saveAttendanceOverride': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'Unauthorized.' };
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const staff = readStaffList_(ss.getSheetByName('Staff')).find((s) => s.staffId === String(payload.staffId || '').trim());
        if (!staff) return { ok: false, error: 'Staff member not found.' };
        const dateStr = String(payload.date || '').trim();
        const timeStr = String(payload.time || '08:00').trim();
        const act = String(payload.action || 'CLOCK_IN').toUpperCase();
        const reason = String(payload.reason || '').trim();
        if (!dateStr || !reason) return { ok: false, error: 'Date and reason are required.' };
        ss.getSheetByName('AttendanceLog').appendRow([
          dateStr + ' ' + timeStr + ':00',
          dateStr,
          staff.staffId,
          staff.name,
          staff.department,
          act,
          'ADMIN_OVERRIDE',
          'Override: ' + reason,
          ''
        ]);
        return { ok: true, data: { saved: true } };
      }

      case 'publishWordOfDay': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'Unauthorized.' };
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const current = getAdminConfigMap_(ss);
        current.WORD_OF_DAY = String(payload.wordOfDay || '').trim();
        const saved = writeAdminConfigMap_(ss, current);
        return { ok: true, data: { config: saved } };
      }

      case 'createDashboardUser': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'Unauthorized.' };
        const uid = String(payload.userId || '').trim();
        const fullName = String(payload.fullName || '').trim();
        const role = String(payload.role || 'IT').toUpperCase();
        const pass = String(payload.password || '');
        if (!uid || !fullName || pass.length < 4 || pass.length > 10) {
          return { ok: false, error: 'User ID, Full Name, and Password (4-10 chars) are required.' };
        }
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        ss.getSheetByName('DashboardUsers').appendRow([
          uid,
          fullName,
          role === 'ADMIN' ? 'ADMIN' : 'IT',
          hashSecret_(pass),
          'ALL',
          'Active',
          true
        ]);
        return { ok: true, data: { userId: uid } };
      }

      case 'toggleDashboardUser': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'Unauthorized.' };
        const target = String(payload.userId || '').trim().toLowerCase();
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const usersSheet = ss.getSheetByName('DashboardUsers');
        const rows = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 7).getValues();
        for (let i = 0; i < rows.length; i++) {
          if (String(rows[i][0] || '').trim().toLowerCase() === target) {
            const cur = String(rows[i][5] || 'Active').toLowerCase();
            usersSheet.getRange(i + 2, 6).setValue(cur === 'active' ? 'Inactive' : 'Active');
            return { ok: true, data: { toggled: true } };
          }
        }
        return { ok: false, error: 'User not found.' };
      }

      case 'saveAdminConfig': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN', 'IT');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'IT System Admin authorization required.' };
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const incoming = payload.config || {};
        if (incoming.KIOSK_DEVICE_KEY === '__CONFIGURED__') {
          incoming.KIOSK_DEVICE_KEY = getAdminConfigMap_(ss).KIOSK_DEVICE_KEY;
        }
        const saved = writeAdminConfigMap_(ss, incoming);
        return { ok: true, data: { config: saved } };
      }

      case 'uploadBackgroundImage': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN', 'IT');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'IT System Admin authorization required.' };
        const bgUrl = saveBackgroundToDrive_(lic.client.clientName, payload.imageBase64);
        if (!bgUrl) return { ok: false, error: 'Invalid image data.' };
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const current = getAdminConfigMap_(ss);
        current.BG_IMAGE_URL = bgUrl;
        const saved = writeAdminConfigMap_(ss, current);
        return { ok: true, data: { config: saved, bgUrl: bgUrl } };
      }

      case 'cleanupDemoData': {
        const lic = evaluateLicense_(payload.licenseKey);
        const sess = validateSessionToken_(payload.sessionToken, 'CLIENT_ADMIN', 'IT');
        if (!lic.valid || !lic.client || !sess) return { ok: false, error: 'IT System Admin authorization required.' };
        const mode = String(payload.mode || 'LOGS_ONLY').toUpperCase();
        const ss = ensureClientSpreadsheet_(lic.client.clientName, lic.client.clientSheetId);
        const attSheet = ss.getSheetByName('AttendanceLog');
        if (attSheet && attSheet.getLastRow() > 1) attSheet.deleteRows(2, attSheet.getLastRow() - 1);
        const salSheet = ss.getSheetByName('SalaryRecords');
        if (salSheet && salSheet.getLastRow() > 1) salSheet.deleteRows(2, salSheet.getLastRow() - 1);
        if (mode === 'LOGS_AND_DEMO_STAFF') {
          const staffSheet = ss.getSheetByName('Staff');
          if (staffSheet && staffSheet.getLastRow() > 1) staffSheet.deleteRows(2, staffSheet.getLastRow() - 1);
        }
        return { ok: true, data: { mode: mode } };
      }

      default:
        return { ok: false, error: 'Unknown action: ' + action };
    }
  } catch (err) {
    return { ok: false, error: err && err.message ? err.message : 'Unexpected server error.' };
  }
}

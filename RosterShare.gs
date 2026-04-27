/* Roster-based spreadsheet sharing */

const PTO_ROSTER_SHARE_TARGET_FILE_ID_ = '1PsGQ9p0vCYrpToYwf8xLPATJrh-RuiPqNJ-uVO8hQA4';
const PTO_ROSTER_SHARE_TARGET_URL_ = 'https://docs.google.com/spreadsheets/d/1PsGQ9p0vCYrpToYwf8xLPATJrh-RuiPqNJ-uVO8hQA4/edit?gid=520228981#gid=520228981';
const PTO_ROSTER_SHARE_TRIGGER_HANDLER_ = 'syncRosterSpreadsheetEditorsScheduled';
const PTO_ROSTER_SHARE_TIMEZONE_ = 'America/New_York';

function shareRosterSpreadsheetEditorsNow() {
  if (typeof ptoRequireRole_ === 'function') ptoRequireRole_(['ADMIN']);
  const result = ptoSyncRosterSpreadsheetEditors_({ source: 'manual' });
  Logger.log(JSON.stringify(result, null, 2));
  if (!result.ok) {
    throw new Error('Roster spreadsheet sharing failed for ' + result.failedCount + ' email(s). Check execution logs for details.');
  }
  return result;
}

function syncRosterSpreadsheetEditorsScheduled() {
  const result = ptoSyncRosterSpreadsheetEditors_({ source: 'scheduled' });
  Logger.log(JSON.stringify(result, null, 2));
  if (!result.ok) {
    throw new Error('Roster spreadsheet sharing failed for ' + result.failedCount + ' email(s). Check execution logs for details.');
  }
  return result;
}

function setupWeeklyRosterSpreadsheetShareTrigger() {
  if (typeof ptoRequireRole_ === 'function') ptoRequireRole_(['ADMIN']);
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    const tr = triggers[i];
    if (String(tr.getHandlerFunction() || '') !== PTO_ROSTER_SHARE_TRIGGER_HANDLER_) continue;
    ScriptApp.deleteTrigger(tr);
  }

  ScriptApp.newTrigger(PTO_ROSTER_SHARE_TRIGGER_HANDLER_)
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(5)
    .nearMinute(30)
    .inTimezone(PTO_ROSTER_SHARE_TIMEZONE_)
    .create();

  return {
    ok: true,
    handler: PTO_ROSTER_SHARE_TRIGGER_HANDLER_,
    targetFileId: PTO_ROSTER_SHARE_TARGET_FILE_ID_,
    targetUrl: PTO_ROSTER_SHARE_TARGET_URL_,
    timezone: PTO_ROSTER_SHARE_TIMEZONE_,
    schedule: 'Monday 5:30 AM ET'
  };
}

function ptoSyncRosterSpreadsheetEditors_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const ss = getConfiguredSpreadsheet_();
  const targetFileId = PTO_ROSTER_SHARE_TARGET_FILE_ID_;
  const desiredEmails = ptoCollectRosterShareEmails_(ss);
  const uniqueEmails = Array.from(new Set(desiredEmails)).sort();
  const permissionState = ptoListDrivePermissionState_(targetFileId);
  const existingEditors = permissionState.editors;
  const toGrant = uniqueEmails.filter(function(email) {
    return !existingEditors.has(email);
  });

  const granted = [];
  const skipped = uniqueEmails.filter(function(email) {
    return existingEditors.has(email);
  });
  const failed = [];

  for (let i = 0; i < toGrant.length; i++) {
    const email = toGrant[i];
    try {
      const result = ptoGrantDriveEditNoEmail_(targetFileId, email, permissionState.byEmail);
      granted.push({
        email: email,
        method: String((result && result.method) || 'unknown')
      });
    } catch (e) {
      failed.push({
        email: email,
        error: (e && e.message) ? e.message : String(e)
      });
    }
  }

  return {
    ok: failed.length === 0,
    source: String(opts.source || ''),
    targetFileId: targetFileId,
    targetUrl: PTO_ROSTER_SHARE_TARGET_URL_,
    totalRosterEmails: uniqueEmails.length,
    grantedCount: granted.length,
    skippedCount: skipped.length,
    failedCount: failed.length,
    granted: granted,
    skipped: skipped,
    failed: failed,
    completedAtIso: new Date().toISOString()
  };
}

function previewRosterSpreadsheetEditorsToShare() {
  if (typeof ptoRequireRole_ === 'function') ptoRequireRole_(['ADMIN']);
  const ss = getConfiguredSpreadsheet_();
  const emails = Array.from(new Set(ptoCollectRosterShareEmails_(ss))).sort();
  const result = {
    ok: true,
    targetFileId: PTO_ROSTER_SHARE_TARGET_FILE_ID_,
    targetUrl: PTO_ROSTER_SHARE_TARGET_URL_,
    totalRosterEmails: emails.length,
    emails: emails
  };
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function ptoCollectRosterShareEmails_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const specs = [
    { sheetNames: ['Adjusters'], emailHeaders: ['Work Email', 'Email'], fallbackIndex: 2, skipInactive: true },
    { sheetNames: ['Managers'], emailHeaders: ['Email', 'Work Email'], fallbackIndex: 4, skipInactive: true },
    { sheetNames: ['WFM', 'Workforce Management', 'Workforce'], emailHeaders: ['Email', 'Work Email'], fallbackIndex: 1, skipInactive: true },
    { sheetNames: ['HR', 'Human Resources'], emailHeaders: ['Email', 'Work Email'], fallbackIndex: 1, skipInactive: true },
    { sheetNames: ['Admin', 'Admins'], emailHeaders: ['Email', 'Work Email'], fallbackIndex: 1, skipInactive: true }
  ];
  const out = [];
  specs.forEach(function(spec) {
    out.push.apply(out, ptoCollectSheetEmailsForSharing_(workbook, spec));
  });
  return out;
}

function ptoCollectSheetEmailsForSharing_(ss, spec) {
  const cfg = (spec && typeof spec === 'object') ? spec : {};
  const sheet = getFirstExistingSheet_(ss, cfg.sheetNames || []);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = (typeof ptoGetSheetValuesCached_ === 'function')
    ? ptoGetSheetValuesCached_(ss, sheet.getName())
    : sheet.getDataRange().getValues();
  if (!values || values.length < 2) return [];

  const headers = (values[0] || []).map(function(header) {
    return String(header || '').trim();
  });
  const emailIdx = ptoFindHeaderIndex_(headers, cfg.emailHeaders || ['Email'], cfg.fallbackIndex);
  if (emailIdx < 0) return [];
  const statusIdx = ptoFindHeaderIndex_(headers, ['Status', 'Employment Status', 'Roster Status', 'Active'], -1);
  const out = [];

  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    if (cfg.skipInactive !== false && ptoRosterRowIsInactive_(row, statusIdx, headers[statusIdx] || '')) continue;
    const email = String(row[emailIdx] || '').toLowerCase().trim();
    if (!email || email.indexOf('@') < 1) continue;
    out.push(email);
  }
  return out;
}

function ptoListDrivePermissionState_(fileId) {
  if (typeof Drive === 'undefined' || !Drive || !Drive.Permissions || typeof Drive.Permissions.list !== 'function') {
    throw new Error('Advanced Drive service must be enabled before syncing roster spreadsheet sharing.');
  }
  const editors = new Set();
  const byEmail = Object.create(null);
  const response = Drive.Permissions.list(fileId, { supportsAllDrives: true });
  const items = (response && response.items) ? response.items : ((response && response.permissions) ? response.permissions : []);
  for (let i = 0; i < items.length; i++) {
    const item = items[i] || {};
    const role = String(item.role || '').toLowerCase();
    const type = String(item.type || '').toLowerCase();
    const email = String(item.emailAddress || item.value || '').toLowerCase().trim();
    if (!email) continue;
    if (type !== 'user' && type !== 'group') continue;
    byEmail[email] = item;
    if (role === 'owner' || role === 'writer') editors.add(email);
  }
  return { editors: editors, byEmail: byEmail };
}

function ptoGrantDriveEditNoEmail_(fileId, email, existingPermissions) {
  if (typeof Drive === 'undefined' || !Drive || !Drive.Permissions) {
    throw new Error('Advanced Drive service must be enabled before syncing roster spreadsheet sharing.');
  }
  const cleanEmail = String(email || '').toLowerCase().trim();
  const permission = existingPermissions && existingPermissions[cleanEmail];

  if (permission) {
    const role = String(permission.role || '').toLowerCase();
    const type = String(permission.type || '').toLowerCase();
    if (type !== 'user' && type !== 'group') {
      throw new Error('Existing permission type is not user/group for ' + cleanEmail + '.');
    }
    if (role === 'owner' || role === 'writer') return { ok: true, method: 'existing_permission' };
    if (typeof Drive.Permissions.update === 'function') {
      Drive.Permissions.update(
        { role: 'writer' },
        fileId,
        permission.id,
        { supportsAllDrives: true, supportsTeamDrives: true }
      );
      return { ok: true, method: 'Drive.Permissions.update' };
    }
    throw new Error('Advanced Drive service is missing a supported permission update method.');
  }

  const resource = { role: 'writer', type: 'user', value: cleanEmail, emailAddress: cleanEmail };
  const options = { sendNotificationEmails: false, supportsAllDrives: true, supportsTeamDrives: true };

  if (typeof Drive.Permissions.insert === 'function') {
    Drive.Permissions.insert(resource, fileId, options);
    return { ok: true, method: 'Drive.Permissions.insert' };
  }
  if (typeof Drive.Permissions.create === 'function') {
    Drive.Permissions.create(resource, fileId, options);
    return { ok: true, method: 'Drive.Permissions.create' };
  }
  throw new Error('Advanced Drive service is missing a supported permission create method.');
}

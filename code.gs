/* NEW CODE.GS - The Router */

function ptoConfiguredSpreadsheetId_() {
  const scriptProps = PropertiesService.getScriptProperties();
  const configuredId = String(scriptProps.getProperty('SPREADSHEET_ID') || '').trim();
  if (configuredId) return configuredId;
  throw new Error('Script property SPREADSHEET_ID is required.');
}

function ptoCacheVersionProp_() {
  return 'PTO_CACHE_DATA_VERSION';
}

function ptoSiteRestartStateProp_() {
  return 'PTO_SITE_RESTART_STATE';
}

function ptoManualMaintenanceProp_() {
  return 'PTO_MANUAL_MAINTENANCE_ENABLED';
}

function ptoSiteRestartTriggerHandler_() {
  return 'ptoHandlePendingSiteRestart_';
}

function ptoSiteRestartMaintenanceMs_() {
  return 10 * 60 * 1000;
}

function ptoSiteRestartDelayMs_() {
  return 8 * 60 * 1000;
}

function ptoSiteMaintenanceMessage_() {
  return 'Site undergoing maintenance.';
}

function ptoSiteMaintenanceBypassEmails_() {
  return ['scott.berry@joinroot.com'];
}

function ptoManualMaintenanceBypassEmails_() {
  return ['brandon.scherer@joinroot.com'];
}

function ptoCanBypassSiteMaintenance_(email, roleResult, options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (cleanEmail && ptoSiteMaintenanceBypassEmails_().indexOf(cleanEmail) >= 0) {
    return true;
  }
  if (!opts.allowAdmin) return false;
  const resolvedRoleResult = (roleResult && typeof roleResult === 'object') ? roleResult : getUserRole(cleanEmail);
  if (String((resolvedRoleResult && resolvedRoleResult.role) || '').trim().toUpperCase() === 'ADMIN') return true;
  if (typeof ptoHasRoleMembership_ === 'function' && ptoHasRoleMembership_(resolvedRoleResult, 'ADMIN')) return true;
  return false;
}

function ptoCanBypassManualMaintenance_(email) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  return !!cleanEmail && ptoManualMaintenanceBypassEmails_().indexOf(cleanEmail) >= 0;
}

function ptoGetManualMaintenanceStatus_() {
  const props = PropertiesService.getScriptProperties();
  const raw = String(props.getProperty(ptoManualMaintenanceProp_()) || '').trim().toLowerCase();
  const active = raw === 'true';
  return {
    active: active,
    manual: true,
    phase: active ? 'manual_maintenance' : 'idle',
    message: ptoSiteMaintenanceMessage_(),
    bypassEmails: ptoManualMaintenanceBypassEmails_().slice()
  };
}

function ptoSetMaintenanceMode(enabled) {
  const active = String(enabled).trim().toLowerCase() === 'true' || enabled === true;
  const props = PropertiesService.getScriptProperties();
  props.setProperty(ptoManualMaintenanceProp_(), active ? 'true' : 'false');
  if (typeof ptoInvalidateAllCaches_ === 'function') {
    try { ptoInvalidateAllCaches_({ source: 'manual_maintenance_toggle' }); } catch (_) {}
  }
  return ptoGetManualMaintenanceStatus_();
}

function setMaintenanceMode(enabled) {
  return ptoSetMaintenanceMode(enabled);
}

function ptoExecMemo_() {
  const dataVersion = ptoGetDataVersion_();
  const store = ptoExecMemo_._store;
  if (!store || store.dataVersion !== dataVersion) {
    const spreadsheetById = (store && store.spreadsheetById) ? store.spreadsheetById : Object.create(null);
    const supportSheetsByWorkbook = (store && store.fastRequestSupport && store.fastRequestSupport.supportSheetsByWorkbook)
      ? store.fastRequestSupport.supportSheetsByWorkbook
      : Object.create(null);
    ptoExecMemo_._store = {
      dataVersion: dataVersion,
      spreadsheetById: Object.create(null),
      valuesBySheet: Object.create(null),
      userRoleByEmail: Object.create(null),
      incomingRowIndexByVersion: Object.create(null),
      availabilityRulesByVersion: Object.create(null),
      adjusterLeaveRulesByVersion: Object.create(null),
      callOffTypeSetByVersion: Object.create(null),
      fastRequestSupport: {
        sheetStateByKey: Object.create(null),
        derivedByKey: Object.create(null),
        supportSheetsByWorkbook: supportSheetsByWorkbook
      }
    };
    ptoExecMemo_._store.spreadsheetById = spreadsheetById;
  }
  return ptoExecMemo_._store;
}

function ptoMemoKey_(parts) {
  return (parts || []).map(v => String(v || '')).join('|');
}

function include(filename) {
  const name = String(filename || '').trim();
  if (!name) return '';
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function getConfiguredSpreadsheet_() {
  const spreadsheetId = ptoConfiguredSpreadsheetId_();
  const memo = ptoExecMemo_();
  if (memo.spreadsheetById[spreadsheetId]) return memo.spreadsheetById[spreadsheetId];
  let ss;
  try {
    ss = SpreadsheetApp.openById(spreadsheetId);
  } catch (e) {
    const msg = (e && e.message) ? e.message : String(e);
    throw new Error(`Unable to open configured spreadsheet (${spreadsheetId}): ${msg}`);
  }
  memo.spreadsheetById[spreadsheetId] = ss;
  return ss;
}

function ptoGetDataVersion_() {
  const props = PropertiesService.getScriptProperties();
  const raw = String(props.getProperty(ptoCacheVersionProp_()) || '').trim();
  if (raw) return raw;
  const seed = String(Date.now());
  props.setProperty(ptoCacheVersionProp_(), seed);
  return seed;
}

function ptoBuildVersionedCacheKey_(baseKey) {
  return String(baseKey || '') + ':' + ptoGetDataVersion_();
}

function ptoClearSiteRestartTrigger_() {
  if (typeof ScriptApp === 'undefined' || typeof ScriptApp.getProjectTriggers !== 'function') return { ok: true, removed: 0 };
  const handler = ptoSiteRestartTriggerHandler_();
  const triggers = ScriptApp.getProjectTriggers() || [];
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    if (String((triggers[i] && triggers[i].getHandlerFunction && triggers[i].getHandlerFunction()) || '').trim() !== handler) continue;
    try {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    } catch (_) {}
  }
  return { ok: true, removed: removed };
}

function ptoEnsureSiteRestartTrigger_() {
  ptoClearSiteRestartTrigger_();
  if (typeof ScriptApp === 'undefined' || typeof ScriptApp.newTrigger !== 'function') {
    return { ok: false, created: false, handler: ptoSiteRestartTriggerHandler_() };
  }
  const trigger = ScriptApp.newTrigger(ptoSiteRestartTriggerHandler_()).timeBased().everyMinutes(1).create();
  return {
    ok: true,
    created: true,
    handler: ptoSiteRestartTriggerHandler_(),
    triggerId: (trigger && typeof trigger.getUniqueId === 'function') ? String(trigger.getUniqueId() || '') : ''
  };
}

function ptoWriteSiteRestartState_(state) {
  const props = PropertiesService.getScriptProperties();
  const payload = (state && typeof state === 'object') ? state : {};
  props.setProperty(ptoSiteRestartStateProp_(), JSON.stringify(payload));
  return payload;
}

function ptoClearSiteRestartState_() {
  try {
    PropertiesService.getScriptProperties().deleteProperty(ptoSiteRestartStateProp_());
  } catch (_) {}
  const triggerInfo = ptoClearSiteRestartTrigger_();
  return { ok: true, cleared: true, triggerInfo: triggerInfo };
}

function ptoNormalizeSiteRestartState_(rawState, nowMs) {
  const raw = (rawState && typeof rawState === 'object') ? rawState : {};
  const now = Math.max(0, Number(nowMs || Date.now()));
  const requestedAtMs = Math.max(0, Number(raw.requestedAtMs || 0));
  const restartAtMs = Math.max(0, Number(raw.restartAtMs || 0));
  const maintenanceUntilMs = Math.max(0, Number(raw.maintenanceUntilMs || 0));
  const restartExecutedAtMs = Math.max(0, Number(raw.restartExecutedAtMs || 0));
  const active = maintenanceUntilMs > now;
  const restartDue = active && restartAtMs > 0 && restartAtMs <= now;
  const restartExecuted = restartExecutedAtMs > 0;
  const phase = !active
    ? 'idle'
    : (restartExecuted ? 'maintenance_after_restart' : (restartDue ? 'restart_due' : 'maintenance_pending_restart'));
  return {
    active: active,
    phase: phase,
    message: String(raw.message || ptoSiteMaintenanceMessage_()),
    requestedByEmail: String(raw.requestedByEmail || '').trim().toLowerCase(),
    requestedAtMs: requestedAtMs,
    requestedAtIso: requestedAtMs ? new Date(requestedAtMs).toISOString() : '',
    restartAtMs: restartAtMs,
    restartAtIso: restartAtMs ? new Date(restartAtMs).toISOString() : '',
    maintenanceUntilMs: maintenanceUntilMs,
    maintenanceUntilIso: maintenanceUntilMs ? new Date(maintenanceUntilMs).toISOString() : '',
    restartExecuted: restartExecuted,
    restartExecutedAtMs: restartExecutedAtMs,
    restartExecutedAtIso: restartExecutedAtMs ? new Date(restartExecutedAtMs).toISOString() : '',
    secondsUntilRestart: restartAtMs > now ? Math.ceil((restartAtMs - now) / 1000) : 0,
    secondsUntilAvailable: maintenanceUntilMs > now ? Math.ceil((maintenanceUntilMs - now) / 1000) : 0,
    restartDelayMinutes: Math.round(ptoSiteRestartDelayMs_() / 60000),
    maintenanceMinutes: Math.round(ptoSiteRestartMaintenanceMs_() / 60000),
    raw: raw
  };
}

function ptoGetSiteRestartStatus_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const now = Math.max(0, Number(opts.nowMs || Date.now()));
  const props = PropertiesService.getScriptProperties();
  const rawText = String(props.getProperty(ptoSiteRestartStateProp_()) || '').trim();
  if (!rawText) return ptoNormalizeSiteRestartState_(null, now);
  let raw = null;
  try {
    raw = JSON.parse(rawText);
  } catch (_) {
    raw = null;
  }
  const state = ptoNormalizeSiteRestartState_(raw, now);
  if (!state.active && !opts.preserveExpired) {
    ptoClearSiteRestartState_();
  }
  return state;
}

function ptoBeginSiteRestart_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const existing = ptoGetSiteRestartStatus_({ preserveExpired: false });
  if (existing.active) return existing;
  const now = Date.now();
  const state = {
    requestedByEmail: String(opts.requestedByEmail || '').trim().toLowerCase(),
    requestedAtMs: now,
    restartAtMs: now + ptoSiteRestartDelayMs_(),
    maintenanceUntilMs: now + ptoSiteRestartMaintenanceMs_(),
    restartExecutedAtMs: 0,
    message: ptoSiteMaintenanceMessage_(),
    restartNonce: (typeof Utilities !== 'undefined' && typeof Utilities.getUuid === 'function')
      ? Utilities.getUuid()
      : String(now)
  };
  ptoWriteSiteRestartState_(state);
  const triggerInfo = ptoEnsureSiteRestartTrigger_();
  const normalized = ptoGetSiteRestartStatus_({ preserveExpired: true, nowMs: now });
  normalized.triggerInfo = triggerInfo;
  return normalized;
}

function ptoMakeSiteMaintenanceError_(state) {
  const status = (state && typeof state === 'object') ? state : ptoGetSiteRestartStatus_({ preserveExpired: true });
  const err = new Error(String(status.message || ptoSiteMaintenanceMessage_()));
  err.code = 'SITE_MAINTENANCE';
  err.siteMaintenance = true;
  err.maintenanceUntilIso = String(status.maintenanceUntilIso || '');
  err.restartAtIso = String(status.restartAtIso || '');
  return err;
}

function ptoAssertSiteAvailable_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  if (opts.allowSystem) return null;
  const email = String(opts.email || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const manualState = ptoGetManualMaintenanceStatus_();
  if (manualState.active && !ptoCanBypassManualMaintenance_(email)) {
    throw ptoMakeSiteMaintenanceError_(manualState);
  }
  const state = ptoGetSiteRestartStatus_({ preserveExpired: false });
  if (!state.active) return state;
  const roleResult = (opts.roleResult && typeof opts.roleResult === 'object') ? opts.roleResult : getUserRole(email);
  if (ptoCanBypassSiteMaintenance_(email, roleResult, { allowAdmin: !!opts.allowAdmin })) return state;
  throw ptoMakeSiteMaintenanceError_(state);
}

function ptoShouldAbortForSiteRestart_() {
  const state = ptoGetSiteRestartStatus_({ preserveExpired: false });
  return !!(state.active && (state.restartExecuted || state.phase === 'restart_due'));
}

function ptoHandlePendingSiteRestart_() {
  const state = ptoGetSiteRestartStatus_({ preserveExpired: false });
  if (!state.active) {
    return { ok: true, skipped: true, reason: 'inactive' };
  }
  if (state.restartExecuted) {
    ptoClearSiteRestartTrigger_();
    return { ok: true, skipped: true, reason: 'already_restarted', state: state };
  }
  if (state.secondsUntilRestart > 0) {
    return { ok: true, skipped: true, reason: 'not_due', state: state };
  }

  const now = Date.now();
  const errors = [];
  let invalidated = false;
  let supportInfraEnsured = false;

  try {
    ptoInvalidateAllCaches_({ markRequestIndexesDirty: true, source: 'site_restart' });
    invalidated = true;
  } catch (e) {
    errors.push((e && e.message) ? e.message : String(e));
  }

  try {
    const ss = getConfiguredSpreadsheet_();
    if (typeof ptoFastRequestEnsureSupportInfra_ === 'function') {
      ptoFastRequestEnsureSupportInfra_(ss);
      supportInfraEnsured = true;
    }
  } catch (e) {
    errors.push((e && e.message) ? e.message : String(e));
  }

  const nextRaw = Object.assign({}, state.raw || {}, {
    restartExecutedAtMs: now
  });
  ptoWriteSiteRestartState_(nextRaw);
  ptoClearSiteRestartTrigger_();

  return {
    ok: true,
    restarted: true,
    invalidated: invalidated,
    supportInfraEnsured: supportInfraEnsured,
    errors: errors,
    state: ptoGetSiteRestartStatus_({ preserveExpired: true, nowMs: now })
  };
}

function ptoNormalizePersonKey_(value) {
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/[^a-z0-9]+/g, '')
    .trim();
}

function ptoGetIncomingRequestWriteLock_() {
  if (typeof LockService === 'undefined') return null;
  try {
    if (typeof LockService.getDocumentLock === 'function') {
      const documentLock = LockService.getDocumentLock();
      if (documentLock) return documentLock;
    }
  } catch (_) {}
  try {
    if (typeof LockService.getScriptLock === 'function') {
      const scriptLock = LockService.getScriptLock();
      if (scriptLock) return scriptLock;
    }
  } catch (_) {}
  return null;
}

function ptoCacheGetLarge_(cache, baseKey) {
  const c = cache || CacheService.getScriptCache();
  const key = String(baseKey || '').trim();
  if (!key) return '';
  try {
    const partCountRaw = c.get(key + ':parts');
    if (!partCountRaw) return '';
    const partCount = Number(partCountRaw);
    if (!Number.isFinite(partCount) || partCount < 1) return '';
    const keys = [];
    for (let i = 0; i < partCount; i++) keys.push(key + ':part:' + i);
    const map = c.getAll(keys) || {};
    let out = '';
    for (let i = 0; i < keys.length; i++) {
      const part = map[keys[i]];
      if (typeof part !== 'string') return '';
      out += part;
    }
    return out;
  } catch (_) {
    return '';
  }
}

function ptoCachePutLarge_(cache, baseKey, rawValue, ttlSeconds) {
  const c = cache || CacheService.getScriptCache();
  const key = String(baseKey || '').trim();
  if (!key) return false;
  const text = String(rawValue == null ? '' : rawValue);
  const ttl = Math.max(30, Number(ttlSeconds || 60));
  const chunkSize = 90000;
  const partCount = Math.max(1, Math.ceil(text.length / chunkSize));
  const payload = {};
  for (let i = 0; i < partCount; i++) {
    payload[key + ':part:' + i] = text.slice(i * chunkSize, (i + 1) * chunkSize);
  }
  try {
    c.putAll(payload, ttl);
    c.put(key + ':parts', String(partCount), ttl);
    return true;
  } catch (_) {
    return false;
  }
}

function ptoHashText_(value) {
  try {
    const digest = Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      String(value == null ? '' : value),
      Utilities.Charset.UTF_8
    );
    let hex = '';
    for (let i = 0; i < digest.length; i++) {
      const v = digest[i];
      const b = (v < 0 ? v + 256 : v);
      hex += ('0' + b.toString(16)).slice(-2);
    }
    return hex.slice(0, 32);
  } catch (_) {
    return String(value == null ? '' : value).slice(0, 32);
  }
}

function ptoInvalidateAllCaches_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  try {
    const props = PropertiesService.getScriptProperties();
    const currentRaw = String(props.getProperty(ptoCacheVersionProp_()) || '').trim();
    const current = Number(currentRaw);
    const next = Math.max(Date.now(), Number.isFinite(current) ? (current + 1) : 0);
    props.setProperty(ptoCacheVersionProp_(), String(next));
  } catch (_) {}
  try {
    if (opts.markRequestIndexesDirty && typeof ptoHandleDataInvalidation_ === 'function') {
      ptoHandleDataInvalidation_({ source: String(opts.source || 'ptoInvalidateAllCaches_') });
    }
  } catch (_) {}
  try {
    if (typeof wfmInvalidateDataCaches_ === 'function') wfmInvalidateDataCaches_();
  } catch (_) {}
}

function ptoInvalidateCachesAndRequestIndexes_(source) {
  return ptoInvalidateAllCaches_({
    markRequestIndexesDirty: true,
    source: String(source || 'ptoInvalidateCachesAndRequestIndexes_')
  });
}

function ptoConfigNumber_(value, fallback) {
  const n = Number(value);
  return Number.isFinite(n) ? n : Number(fallback || 0);
}

function ptoConfigDateIso_(value, fallbackIso) {
  const fallback = String(fallbackIso || '').trim();
  if (value == null || value === '') return fallback;
  if (value instanceof Date && !isNaN(value)) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  if (typeof value === 'number' && Number.isFinite(value)) {
    const excelEpoch = new Date(Date.UTC(1899, 11, 30));
    const parsedNum = new Date(excelEpoch.getTime() + Math.round(value * 86400000));
    if (!isNaN(parsedNum)) {
      return Utilities.formatDate(parsedNum, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
  }
  const s = String(value || '').trim();
  if (!s) return fallback;
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const mdy = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
  if (mdy) {
    const m = Number(mdy[1]);
    const d = Number(mdy[2]);
    const y = (mdy[3].length === 2) ? (2000 + Number(mdy[3])) : Number(mdy[3]);
    const parsedMdy = new Date(y, m - 1, d);
    if (!isNaN(parsedMdy)) return Utilities.formatDate(parsedMdy, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const parsed = new Date(s);
  if (!isNaN(parsed)) return Utilities.formatDate(parsed, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return fallback;
}

function ptoConfigBoolean_(value, fallback) {
  if (typeof value === 'boolean') return value;
  const s = String(value == null ? '' : value).trim().toLowerCase();
  if (!s) return !!fallback;
  if (s === 'true' || s === 'yes' || s === 'y' || s === '1' || s === 'on' || s === 'enabled') return true;
  if (s === 'false' || s === 'no' || s === 'n' || s === '0' || s === 'off' || s === 'disabled') return false;
  return !!fallback;
}

function ptoBuildResponseMeta_(opts) {
  const options = (opts && typeof opts === 'object') ? opts : {};
  const partial = options.partial === true;
  const generatedAtIso = String(options.generatedAtIso || new Date().toISOString());
  const dataVersion = String(options.dataVersion || ptoGetDataVersion_());
  const out = {
    generatedAtIso: generatedAtIso,
    dataVersion: dataVersion,
    partial: partial
  };
  if (options.source) out.source = String(options.source || '');
  if (options.path) out.path = String(options.path || '');
  if (options.serverMs != null && Number.isFinite(Number(options.serverMs))) {
    out.serverMs = Number(options.serverMs);
  }
  if (options.cacheHit != null) out.cacheHit = !!options.cacheHit;
  if (options.featureFlags && typeof options.featureFlags === 'object') out.featureFlags = options.featureFlags;
  return out;
}

function ptoExtractClientTxnId_(source, fallback) {
  const fallbackId = String(fallback || '').trim();
  if (!source || typeof source !== 'object') return fallbackId;
  const direct = String(
    source.clientTxnId ||
    source.clientTransactionId ||
    source.txnId ||
    ''
  ).trim();
  if (direct) return direct;
  const options = (source.options && typeof source.options === 'object') ? source.options : null;
  if (options) {
    const nested = String(
      options.clientTxnId ||
      options.clientTransactionId ||
      options.txnId ||
      ''
    ).trim();
    if (nested) return nested;
  }
  return fallbackId;
}

function ptoBuildWriteResponse_(payload, requestContext) {
  const base = (payload && typeof payload === 'object') ? Object.assign({}, payload) : { ok: true };
  if (typeof base.ok !== 'boolean') base.ok = base.ok !== false;
  const invalidateKeys = Array.isArray(base.invalidateKeys) ? base.invalidateKeys : [];
  base.invalidateKeys = Array.from(new Set(invalidateKeys.map(function(k) {
    return String(k || '').trim();
  }).filter(Boolean)));
  if (!base.newDataVersion) base.newDataVersion = ptoGetDataVersion_();
  const clientTxnId = ptoExtractClientTxnId_(base, ptoExtractClientTxnId_(requestContext, ''));
  if (clientTxnId) base.clientTxnId = clientTxnId;
  if (!base.completedAtIso) base.completedAtIso = new Date().toISOString();
  return base;
}

function ptoNormalizeSliceKey_(value) {
  return String(value || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function ptoResolveWfmSlice_(sliceKey) {
  const key = ptoNormalizeSliceKey_(sliceKey);
  if (!key) return null;
  if (key === 'approvals_fast' || key === 'pending_approvals_fast' || key === 'pending_fast') return getPendingApprovalsFast();
  if (key === 'approvals' || key === 'pending_approvals' || key === 'incoming_requests' || key === 'pending') return getPendingApprovals();
  if (key === 'calloffs_fast' || key === 'calloffs_preview') return getCallOffsDataFast();
  if (key === 'calloffs') return getCallOffsData();
  if (key === 'summary_fast') return wfmGetSummaryDataFast();
  if (key === 'calendar' || key === 'wfm_calendar') return wfmGetPtoCalendarData();
  if (key === 'holiday_bid' || key === 'holidaybid') {
    return (typeof wfmGetHolidayBidBoardData === 'function')
      ? wfmGetHolidayBidBoardData()
      : { periods: [], requestsByPeriod: [] };
  }
  if (key === 'roster_adjusters') return getAdjusterRoster();
  if (key === 'roster_managers') return getManagerRoster();
  return null;
}

function ptoResolveManagerSlice_(sliceKey) {
  const key = ptoNormalizeSliceKey_(sliceKey);
  if (!key) return null;
  if (key === 'bootstrap') {
    if (typeof managerGetBootstrapData === 'function') return managerGetBootstrapData();
    return (typeof ptoManagerGetBootstrapData === 'function') ? ptoManagerGetBootstrapData() : {};
  }
  if (key === 'calendar' || key === 'manager_calendar') {
    if (typeof managerGetCalendarData === 'function') return managerGetCalendarData();
    return (typeof ptoManagerGetAppData === 'function') ? ptoManagerGetAppData() : {};
  }
  if (key === 'summary') {
    if (typeof managerGetSummaryUniverseData === 'function') return managerGetSummaryUniverseData();
    return {};
  }
  if (key === 'calloffs') {
    if (typeof managerGetCallOffsData === 'function') return managerGetCallOffsData();
    return { headers: [], rows: [], rowIndices: [], overrideColIndex: -1, options: [] };
  }
  return null;
}

function ptoGetPortalBootstrapV2(params) {
  const p = (params && typeof params === 'object') ? params : {};
  const portal = String(p.portal || 'wfm').trim().toLowerCase();
  const initialView = String(p.initialView || 'approvals').trim().toLowerCase();
  const critical = {};
  const deferredHints = [];

  if (portal === 'wfm') {
    if (initialView === 'calendar' || initialView === 'summaries') {
      critical.summaryFast = wfmGetSummaryDataFast();
      deferredHints.push('calendar', 'approvals', 'calloffs', 'holidayBid');
    } else if (initialView === 'calloffs') {
      critical.calloffsFast = getCallOffsDataFast();
      deferredHints.push('approvals', 'summaryFast', 'calendar', 'holidayBid');
    } else {
      critical.approvalsFast = getPendingApprovalsFast();
      deferredHints.push('approvals', 'summaryFast', 'calendar', 'calloffs', 'holidayBid');
    }
    return {
      portal: portal,
      initialView: initialView,
      critical: critical,
      deferredHints: deferredHints,
      meta: ptoBuildResponseMeta_({ partial: true, source: 'bootstrap_v2:wfm' })
    };
  }

  if (portal === 'manager') {
    critical.bootstrap = (typeof managerGetBootstrapData === 'function')
      ? managerGetBootstrapData()
      : ptoManagerGetBootstrapData();
    deferredHints.push('calendar', 'summary', 'calloffs');
    return {
      portal: portal,
      initialView: initialView,
      critical: critical,
      deferredHints: deferredHints,
      meta: ptoBuildResponseMeta_({ partial: true, source: 'bootstrap_v2:manager' })
    };
  }

  if (portal === 'adjuster') {
    critical.bootstrap = (typeof getAdjusterAppData === 'function') ? getAdjusterAppData() : {};
    deferredHints.push('calendar', 'requests');
    return {
      portal: portal,
      initialView: initialView,
      critical: critical,
      deferredHints: deferredHints,
      meta: ptoBuildResponseMeta_({ partial: true, source: 'bootstrap_v2:adjuster' })
    };
  }

  return {
    portal: portal,
    initialView: initialView,
    critical: critical,
    deferredHints: deferredHints,
    meta: ptoBuildResponseMeta_({ partial: true, source: 'bootstrap_v2' })
  };
}

function ptoRevalidateSlices(params) {
  const p = (params && typeof params === 'object') ? params : {};
  const portal = String(p.portal || 'wfm').trim().toLowerCase();
  const rawKeys = Array.isArray(p.keys) ? p.keys : [];
  const sinceVersion = String(p.sinceVersion || '').trim();
  const force = p.force === true;
  const currentVersion = ptoGetDataVersion_();
  if (!force && sinceVersion && sinceVersion === currentVersion) {
    return {
      ok: true,
      portal: portal,
      keys: [],
      slices: {},
      unchanged: true,
      sinceVersion: sinceVersion,
      newDataVersion: currentVersion,
      meta: ptoBuildResponseMeta_({ partial: false, source: 'revalidate_slices_unchanged', dataVersion: currentVersion })
    };
  }
  const keys = rawKeys.map(ptoNormalizeSliceKey_).filter(Boolean);
  const uniqueKeys = Array.from(new Set(keys));
  const resolvedKeys = uniqueKeys.length ? uniqueKeys : (portal === 'wfm' ? ['approvals_fast'] : ['bootstrap']);
  const out = {};

  for (let i = 0; i < resolvedKeys.length; i++) {
    const key = resolvedKeys[i];
    let payload = null;
    if (portal === 'wfm') payload = ptoResolveWfmSlice_(key);
    else if (portal === 'manager') payload = ptoResolveManagerSlice_(key);
    if (payload == null) continue;
    out[key] = payload;
  }

  return {
    ok: true,
    portal: portal,
    keys: Object.keys(out),
    slices: out,
    unchanged: false,
    sinceVersion: sinceVersion,
    newDataVersion: currentVersion,
    meta: ptoBuildResponseMeta_({ partial: false, source: 'revalidate_slices', dataVersion: currentVersion })
  };
}

function ptoWarmCriticalCaches() {
  const startedAt = Date.now();
  const warmed = [];
  const errors = [];
  const safeWarm = function(label, fn) {
    try {
      fn();
      warmed.push(label);
    } catch (e) {
      errors.push({ label: label, message: e && e.message ? e.message : String(e) });
    }
  };

  safeWarm('wfm.approvals_fast', function() { getPendingApprovalsFast(); });
  safeWarm('wfm.summary_fast', function() { wfmGetSummaryDataFast(); });
  safeWarm('wfm.calloffs_fast', function() { getCallOffsDataFast(); });
  safeWarm('manager.bootstrap', function() {
    if (typeof managerGetBootstrapData === 'function') managerGetBootstrapData();
    else if (typeof ptoManagerGetBootstrapData === 'function') ptoManagerGetBootstrapData();
  });

  return {
    ok: true,
    warmed: warmed,
    errors: errors,
    tookMs: Date.now() - startedAt,
    meta: ptoBuildResponseMeta_({ partial: false, source: 'warm_critical_caches' })
  };
}

function ptoConfigureWarmCriticalCachesTrigger(options) {
  if (typeof ptoRequireRole_ === 'function') {
    ptoRequireRole_(['ADMIN', 'WFM']);
  }
  const opts = (options && typeof options === 'object') ? options : {};
  const everyMinutes = Math.max(5, Math.min(60, Math.round(Number(opts.everyMinutes || 5))));
  const handler = 'ptoWarmCriticalCaches';
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    if (String(triggers[i].getHandlerFunction() || '') !== handler) continue;
    ScriptApp.deleteTrigger(triggers[i]);
    removed++;
  }
  const trigger = ScriptApp.newTrigger(handler).timeBased().everyMinutes(everyMinutes).create();
  return {
    ok: true,
    handler: handler,
    everyMinutes: everyMinutes,
    removed: removed,
    createdAtIso: new Date().toISOString(),
    triggerId: (trigger && typeof trigger.getUniqueId === 'function') ? String(trigger.getUniqueId() || '') : ''
  };
}

function ptoClearWarmCriticalCachesTrigger() {
  if (typeof ptoRequireRole_ === 'function') {
    ptoRequireRole_(['ADMIN', 'WFM']);
  }
  const handler = 'ptoWarmCriticalCaches';
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    if (String(triggers[i].getHandlerFunction() || '') !== handler) continue;
    ScriptApp.deleteTrigger(triggers[i]);
    removed++;
  }
  return {
    ok: true,
    handler: handler,
    removed: removed,
    clearedAtIso: new Date().toISOString()
  };
}

function ptoGetFeatureFlags_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const defaults = {
    EnableCommandPalette: true,
    EnableSmartWorkbench: true,
    EnableWorkspaceMemory: true
  };
  try {
    const sh = getFirstExistingSheet_(workbook, ['Configuration', 'Days']);
    if (!sh || sh.getLastRow() < 1) return defaults;
    const values = (typeof ptoGetSheetValuesCached_ === 'function')
      ? ptoGetSheetValuesCached_(workbook, sh.getName())
      : sh.getRange(1, 1, sh.getLastRow(), Math.max(sh.getLastColumn(), 1)).getValues();
    for (let r = 0; r < values.length; r++) {
      const keyRaw = String((values[r] && values[r][0]) || '').trim();
      if (!keyRaw) continue;
      const key = keyRaw.toLowerCase().replace(/[^a-z0-9]/g, '');
      const val = values[r] && values[r][1];
      if (key === 'enablecommandpalette') {
        defaults.EnableCommandPalette = ptoConfigBoolean_(val, defaults.EnableCommandPalette);
        continue;
      }
      if (key === 'enablesmartworkbench') {
        defaults.EnableSmartWorkbench = ptoConfigBoolean_(val, defaults.EnableSmartWorkbench);
        continue;
      }
      if (key === 'enableworkspacememory') {
        defaults.EnableWorkspaceMemory = ptoConfigBoolean_(val, defaults.EnableWorkspaceMemory);
        continue;
      }
    }
  } catch (_) {}
  return defaults;
}

function ptoGetIncomingRowIndexMap_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const memo = ptoExecMemo_();
  const cacheKey = ptoMemoKey_([
    'incoming_row_index_v2',
    workbook.getId(),
    ptoGetDataVersion_()
  ]);
  if (memo.incomingRowIndexByVersion[cacheKey]) return memo.incomingRowIndexByVersion[cacheKey];
  const values = (typeof ptoGetSheetValuesCached_ === 'function')
    ? ptoGetSheetValuesCached_(workbook, 'Incoming Requests')
    : [];
  const out = {
    exact: Object.create(null),
    normalized: Object.create(null),
    generatedAtIso: new Date().toISOString()
  };
  for (let r = 0; r < values.length; r++) {
    const adjuster = String((values[r] && values[r][0]) || '').trim();
    if (!adjuster) continue;
    if (!Object.prototype.hasOwnProperty.call(out.exact, adjuster)) out.exact[adjuster] = r + 1;
    const norm = ptoNormalizePersonKey_(adjuster);
    if (norm && !Object.prototype.hasOwnProperty.call(out.normalized, norm)) out.normalized[norm] = r + 1;
  }
  memo.incomingRowIndexByVersion[cacheKey] = out;
  return out;
}

function ptoFindIncomingRowIndex_(ss, adjusterName) {
  const name = ptoIncomingRequestExpectedAdjusterName_(adjusterName);
  if (!name) return -1;
  const map = ptoGetIncomingRowIndexMap_(ss);
  if (!map || typeof map !== 'object') return -1;
  const exact = Number((map.exact || {})[name] || 0);
  if (exact > 0) return exact;
  const norm = ptoNormalizePersonKey_(name);
  const normalized = Number((map.normalized || {})[norm] || 0);
  return normalized > 0 ? normalized : -1;
}

function ptoIncomingRequestExpectedAdjusterName_(value) {
  const raw = String(value || '').trim();
  if (!raw) return '';
  const firstChunk = String(raw.split('|')[0] || '').trim();
  const datePattern = '(?:\\d{1,2}\\/\\d{1,2}\\/\\d{4}|\\d{4}-\\d{1,2}-\\d{1,2})';
  const requestPrefix = firstChunk.match(new RegExp('^(.+?)\\.(?=' + datePattern + '\\.)'));
  return String((requestPrefix && requestPrefix[1]) || raw).trim();
}

function ptoDoesIncomingRowMatchAdjuster_(sheetOrValues, rowNum, adjusterName) {
  const targetName = ptoIncomingRequestExpectedAdjusterName_(adjusterName);
  if (!targetName) return { ok: false, expectedName: '', actualName: '', matches: false, rowNum: Number(rowNum || 0) };
  const targetNorm = ptoNormalizePersonKey_(targetName);
  const row = Number(rowNum || 0);
  let actualName = '';
  if (Array.isArray(sheetOrValues)) {
    const values = sheetOrValues;
    const rowValues = row > 0 ? (values[row - 1] || []) : [];
    actualName = String((rowValues && rowValues[0]) || '').trim();
  } else if (sheetOrValues && typeof sheetOrValues.getRange === 'function' && row > 0) {
    actualName = String(sheetOrValues.getRange(row, 1).getValue() || '').trim();
  }
  const actualNorm = ptoNormalizePersonKey_(actualName);
  return {
    ok: true,
    expectedName: targetName,
    expectedNorm: targetNorm,
    actualName: actualName,
    actualNorm: actualNorm,
    matches: !!actualName && (actualName === targetName || (targetNorm && actualNorm === targetNorm)),
    rowNum: row
  };
}

function ptoAssertIncomingRowMatchesAdjuster_(sheetOrValues, rowNum, adjusterName) {
  const match = ptoDoesIncomingRowMatchAdjuster_(sheetOrValues, rowNum, adjusterName);
  if (match.matches) return match;
  const rowLabel = Number(rowNum || 0) > 0 ? String(Number(rowNum || 0)) : 'unknown';
  const actual = String(match.actualName || '').trim() || 'blank';
  const expected = String(match.expectedName || adjusterName || '').trim() || 'unknown';
  throw new Error(
    'Incoming Requests row ' + rowLabel +
    ' belongs to ' + actual +
    ', not ' + expected +
    '. Write blocked.'
  );
}

function ptoFindIncomingAppendColumn_(rowValues) {
  const row = Array.isArray(rowValues) ? rowValues : [];
  let lastDataCol = 1;
  for (let c = 1; c < row.length; c++) {
    const value = row[c];
    if (value == null) continue;
    if (String(value).trim() === '') continue;
    lastDataCol = c + 1;
  }
  return Math.max(2, lastDataCol + 1);
}

function ptoEnsureIncomingRequestColumns_(sheet, requiredLastCol) {
  const sh = sheet || null;
  const needed = Number(requiredLastCol || 0);
  if (!sh || !(needed > 0)) return;
  const maxCols = Math.max(Number(sh.getMaxColumns() || 0), Number(sh.getLastColumn() || 0), 1);
  if (needed > maxCols && typeof sh.insertColumnsAfter === 'function') {
    sh.insertColumnsAfter(maxCols, needed - maxCols);
  }
}

function ptoVerifyIncomingCells_(sheet, rowNum, startCol, expectedCells) {
  const sh = sheet || null;
  const expected = Array.isArray(expectedCells) ? expectedCells.slice() : [];
  if (!sh || !(Number(rowNum || 0) > 0) || !(Number(startCol || 0) > 0) || !expected.length) return true;
  try {
    if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.flush === 'function') {
      SpreadsheetApp.flush();
    }
  } catch (_) {}
  const actual = sh.getRange(Number(rowNum), Number(startCol), 1, expected.length).getValues()[0] || [];
  for (let i = 0; i < expected.length; i++) {
    const expectedValue = String(expected[i] == null ? '' : expected[i]);
    const actualValue = String(actual[i] == null ? '' : actual[i]);
    if (actualValue !== expectedValue) {
      throw new Error(
        'Incoming Requests write verification failed at row ' +
        Number(rowNum) +
        ', col ' +
        (Number(startCol) + i) +
        '.'
      );
    }
  }
  return true;
}

function ptoResolveVerifiedIncomingRowIndex_(ss, adjusterName, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const opts = (options && typeof options === 'object') ? options : {};
  const reqSheet = opts.reqSheet || workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const targetName = ptoIncomingRequestExpectedAdjusterName_(adjusterName);
  if (!targetName) return -1;

  const rowCandidates = [];
  const pushCandidate = function(value) {
    const rowNum = Number(value || 0);
    if (rowNum > 0 && rowCandidates.indexOf(rowNum) < 0) rowCandidates.push(rowNum);
  };

  pushCandidate(opts.rowNum);
  if (!opts.skipIndexLookup && typeof ptoFindIncomingRowIndex_ === 'function') {
    pushCandidate(ptoFindIncomingRowIndex_(workbook, targetName));
  }

  for (let i = 0; i < rowCandidates.length; i++) {
    const candidate = rowCandidates[i];
    const match = ptoDoesIncomingRowMatchAdjuster_(reqSheet, candidate, targetName);
    if (match.matches) return candidate;
  }

  if (!opts.skipSync && typeof ptoSyncIncomingRequestsNames_ === 'function') {
    try {
      ptoSyncIncomingRequestsNames_(workbook, {
        skipInvalidate: true,
        lockAlreadyHeld: !!opts.lockAlreadyHeld
      });
    } catch (_) {}
    if (typeof ptoFindIncomingRowIndex_ === 'function') {
      const syncedRow = Number(ptoFindIncomingRowIndex_(workbook, targetName) || 0);
      const syncedMatch = ptoDoesIncomingRowMatchAdjuster_(reqSheet, syncedRow, targetName);
      if (syncedMatch.matches) return syncedRow;
    }
  }

  if (!opts.skipDirectScan) {
    const values = reqSheet.getDataRange().getValues();
    for (let r = 0; r < values.length; r++) {
      const match = ptoDoesIncomingRowMatchAdjuster_(values, r + 1, targetName);
      if (match.matches) return r + 1;
    }
  }

  const attempted = rowCandidates.length ? rowCandidates[0] : 0;
  if (attempted > 0) {
    const mismatch = ptoDoesIncomingRowMatchAdjuster_(reqSheet, attempted, targetName);
    if (mismatch.actualName) {
      throw new Error(
        'Resolved Incoming Requests row belongs to ' +
        mismatch.actualName +
        ', not ' +
        targetName +
        '. Write blocked.'
      );
    }
  }
  return -1;
}

function logUiEvent(action, context) {
  try {
    const eventAction = String(action || '').trim() || 'ui_event';
    const ctx = (context && typeof context === 'object') ? context : {};
    ptoWriteAuditEvent_({
      action: eventAction,
      source: 'ui.client',
      context: ctx
    });
    return { ok: true };
  } catch (e) {
    return { ok: false, message: (e && e.message) ? e.message : String(e) };
  }
}

function ptoGetSheetValuesCached_(ss, sheetName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const name = String(sheetName || '');
  if (!name) return [];
  const sh = workbook.getSheetByName(name);
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  const lastCol = Math.max(sh.getLastColumn(), 1);
  if (lastRow < 1) return [];
  const key = ptoBuildVersionedCacheKey_(
    'sheet_values_v2:' + workbook.getId() + ':' + name + ':' + String(lastRow) + ':' + String(lastCol)
  );
  const memo = ptoExecMemo_();
  if (Object.prototype.hasOwnProperty.call(memo.valuesBySheet, key)) {
    return memo.valuesBySheet[key];
  }
  const cache = CacheService.getScriptCache();
  try {
    const direct = cache.get(key);
    const chunked = direct || ptoCacheGetLarge_(cache, key);
    if (chunked) {
      const parsed = JSON.parse(String(chunked || ''));
      if (Array.isArray(parsed)) {
        memo.valuesBySheet[key] = parsed;
        return parsed;
      }
    }
  } catch (_) {}

  const values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  memo.valuesBySheet[key] = values;
  try {
    const ttl = ptoSheetValuesCacheTtlSeconds_(name);
    const raw = JSON.stringify(values);
    const wroteLarge = ptoCachePutLarge_(cache, key, raw, ttl);
    if (!wroteLarge) cache.put(key, raw, ttl);
  } catch (_) {}
  return values;
}

function ptoSheetValuesCacheTtlSeconds_(sheetName) {
  const key = String(sheetName || '').trim().toLowerCase();
  if (key === 'incoming requests') return 30;
  if (
    key === 'adjusters' ||
    key === 'managers' ||
    key === 'holidays' ||
    key === 'time off types' ||
    key === 'occurrences' ||
    key === 'configuration' ||
    key === 'call off types' ||
    key === 'availability counting rules'
  ) {
    return 300;
  }
  return 120;
}

function ptoGetClientHeartbeat(portal) {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const manualMaintenanceState = ptoGetManualMaintenanceStatus_();
  if (manualMaintenanceState.active && !ptoCanBypassManualMaintenance_(email)) {
    return {
      ok: false,
      maintenance: true,
      portal: String(portal || '').trim(),
      message: String(manualMaintenanceState.message || ptoSiteMaintenanceMessage_()),
      maintenanceState: manualMaintenanceState,
      meta: {
        generatedAtIso: new Date().toISOString(),
        dataVersion: (typeof ptoGetDataVersion_ === 'function') ? ptoGetDataVersion_() : '',
        partial: true,
        source: 'manual_maintenance'
      }
    };
  }
  const maintenanceState = ptoGetSiteRestartStatus_({ preserveExpired: false });
  if (maintenanceState.active && !ptoCanBypassSiteMaintenance_(email)) {
    return {
      ok: false,
      maintenance: true,
      portal: String(portal || '').trim(),
      message: String(maintenanceState.message || ptoSiteMaintenanceMessage_()),
      maintenanceState: maintenanceState,
      meta: {
        generatedAtIso: new Date().toISOString(),
        dataVersion: (typeof ptoGetDataVersion_ === 'function') ? ptoGetDataVersion_() : '',
        partial: true,
        source: 'heartbeat_maintenance'
      }
    };
  }
  const ss = getConfiguredSpreadsheet_();
  const featureFlags = (typeof ptoGetFeatureFlags_ === 'function')
    ? ptoGetFeatureFlags_(ss)
    : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true };
  const out = {
    ok: true,
    meta: (typeof ptoBuildResponseMeta_ === 'function')
      ? ptoBuildResponseMeta_({ partial: true, source: 'heartbeat', featureFlags: featureFlags })
      : {
          generatedAtIso: new Date().toISOString(),
          dataVersion: (typeof ptoGetDataVersion_ === 'function') ? ptoGetDataVersion_() : '',
          partial: true,
          featureFlags: featureFlags
        }
  };
  const portalName = String(portal || '').trim();
  if (portalName) out.portal = portalName;
  return out;
}

function ptoFindHeaderIndex_(headers, candidates, fallback) {
  const norm = function(v) { return String(v || '').toLowerCase().replace(/[^a-z0-9]/g, ''); };
  const normalized = (headers || []).map(norm);
  for (let i = 0; i < (candidates || []).length; i++) {
    const token = norm(candidates[i]);
    const idx = normalized.indexOf(token);
    if (idx >= 0) return idx;
  }
  return typeof fallback === 'number' ? fallback : -1;
}

function ptoSyncIncomingRequestsNames_(ss, opts) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const options = (opts && typeof opts === 'object') ? opts : {};
  const adjustersSh = workbook.getSheetByName('Adjusters');
  const incomingSh = workbook.getSheetByName('Incoming Requests');
  if (!adjustersSh || !incomingSh) return { ok: false, message: 'Required sheets missing.' };

  const lock = options.lockAlreadyHeld
    ? null
    : ((typeof ptoGetIncomingRequestWriteLock_ === 'function')
        ? ptoGetIncomingRequestWriteLock_()
        : ((typeof LockService !== 'undefined' && typeof LockService.getScriptLock === 'function')
            ? LockService.getScriptLock()
            : null));
  let lockAcquired = false;

  try {
    if (lock) {
      for (let attempt = 0; attempt < 12; attempt++) {
        if (typeof lock.tryLock === 'function') {
          lockAcquired = lock.tryLock(5000);
        } else if (typeof lock.waitLock === 'function') {
          lock.waitLock(5000);
          lockAcquired = true;
        } else {
          lockAcquired = true;
        }
        if (lockAcquired) break;
        if (typeof Utilities !== 'undefined' && typeof Utilities.sleep === 'function') {
          Utilities.sleep(150);
        }
      }
      if (!lockAcquired && typeof lock.waitLock === 'function') {
        try {
          lock.waitLock(30000);
          lockAcquired = true;
        } catch (_) {}
      }
      if (!lockAcquired) {
        return { ok: false, message: 'Another PTO update is still in progress. Please retry in a moment.' };
      }
    }

    const adjValues = adjustersSh.getDataRange().getValues();
    const incomingValues = incomingSh.getDataRange().getValues();

    const adjHeaders = (adjValues[0] || []).map(function(h) { return String(h || '').trim(); });
    const iAdj = ptoFindHeaderIndex_(adjHeaders, ['Adjuster', 'Employee', 'Name'], 0);
    const rosterNames = [];
    const seenRoster = new Set();
    for (let r = 1; r < adjValues.length; r++) {
      const name = String((adjValues[r] && adjValues[r][iAdj]) || '').trim();
      if (!name) continue;
      const key = ptoNormalizePersonKey_(name);
      if (!key || seenRoster.has(key)) continue;
      seenRoster.add(key);
      rosterNames.push(name);
    }

    const existing = Array.isArray(incomingValues) ? incomingValues : [];
    const existingHeader = (existing[0] || []).slice();
    const width = Math.max(
      Number(incomingSh.getLastColumn() || 0),
      existingHeader.length,
      2
    );
    const header = new Array(width).fill('');
    for (let c = 0; c < existingHeader.length; c++) header[c] = existingHeader[c];
    if (!String(header[0] || '').trim()) header[0] = 'Adjuster';

    const existingByNorm = Object.create(null);
    for (let i = 1; i < existing.length; i++) {
      const row = existing[i] || [];
      const name = String(row[0] || '').trim();
      if (!name) continue;
      const key = ptoNormalizePersonKey_(name);
      if (!key) continue;
      if (!existingByNorm[key]) existingByNorm[key] = i + 1;
    }

    if (Number(incomingSh.getLastRow() || 0) < 1) {
      incomingSh.getRange(1, 1, 1, width).setValues([header]);
    } else {
      const headerNeedsWrite = String(existingHeader[0] || '').trim() !== String(header[0] || '').trim();
      if (headerNeedsWrite) incomingSh.getRange(1, 1, 1, width).setValues([header]);
    }

    const rowsToAppend = [];
    rosterNames.forEach(function(name) {
      const key = ptoNormalizePersonKey_(name);
      if (!key || existingByNorm[key]) return;
      const row = new Array(width).fill('');
      row[0] = name;
      rowsToAppend.push(row);
      existingByNorm[key] = Number(incomingSh.getLastRow() || 1) + rowsToAppend.length;
    });

    if (rowsToAppend.length > 0) {
      const startRow = Math.max(Number(incomingSh.getLastRow() || 0), 1) + 1;
      incomingSh.getRange(startRow, 1, rowsToAppend.length, width).setValues(rowsToAppend);
    }

    if (!options.skipInvalidate && typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    return {
      ok: true,
      rows: Math.max(Number(incomingSh.getLastRow() || 0) - 1, 0),
      addedRows: rowsToAppend.length,
      width: width,
      appendOnly: true
    };
  } finally {
    if (lockAcquired && lock && typeof lock.releaseLock === 'function') {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function ensureIncomingRequestsRowsFromAdjusters() {
  const ss = getConfiguredSpreadsheet_();
  const result = ptoSyncIncomingRequestsNames_(ss);
  Logger.log('[ensureIncomingRequestsRowsFromAdjusters] ' + JSON.stringify(result || {}));
  return Object.assign({
    ok: true,
    message: 'Missing Incoming Requests adjuster rows have been appended from the Adjusters roster.'
  }, result || {});
}

function ptoPerfNow_() {
  return Date.now();
}

function ptoLogPerf_(label, meta) {
  try {
    const payload = meta && typeof meta === 'object' ? meta : {};
    Logger.log('[PERF] ' + String(label || 'event') + ' ' + JSON.stringify(payload));
    const tookMs = Number(payload.tookMs || 0);
    if (tookMs > 0) {
      const targets = {
        'adjuster.getAppData': 1500,
        'manager.getManagerAppData': 2000,
        'wfm.getPendingApprovals': 2000,
        'hr.hrGetAuditData': 1500
      };
      const target = Number(targets[String(label || '')] || 0);
      if (target > 0 && tookMs > target) {
        Logger.log('[SLO_BREACH] ' + String(label || '') + ' took ' + tookMs + 'ms (target ' + target + 'ms)');
      }
    }
  } catch (_) {}
}

function ptoNormalizeIncomingStatus_(status) {
  const v = String(status || '').trim().toLowerCase();
  if (v === 'approved' || v === 'approve') return 'Approved';
  if (v === 'pending') return 'Pending';
  if (v === 'denied' || v === 'deny') return 'Denied';
  if (v === 'cancelled' || v === 'canceled') return 'Cancelled';
  if (v === 'waitlist' || v === 'waitlisted' || /^waitlist(?:ed)?\d*$/.test(v)) return 'Waitlisted';
  return String(status || '').trim();
}

function ptoIsValidMdy_(value) {
  const text = String(value || '').trim();
  if (!/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(text)) return false;
  const dateObj = new Date(text);
  return !isNaN(dateObj);
}

function ptoIsValidIncomingRequestStatus_(status) {
  const text = String(status || '').trim();
  return /^(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)$/i.test(text);
}

function ptoIsValidIncomingRequestEntry_(entry, options) {
  const row = (entry && typeof entry === 'object') ? entry : {};
  const opts = (options && typeof options === 'object') ? options : {};
  const adjuster = String(row.adjuster || opts.defaultAdjuster || '').trim();
  const dateMdy = String(row.dateMdy || '').trim();
  const type = String(row.type || '').trim();
  const submittedMdy = String(row.submittedMdy || '').trim();
  const status = String(row.rawStatus || row.status || '').trim();
  if (!adjuster) return false;
  if (!ptoIsValidMdy_(dateMdy)) return false;
  if (!type) return false;
  if (!ptoIsValidMdy_(submittedMdy)) return false;
  if (!ptoIsValidIncomingRequestStatus_(status)) return false;
  return true;
}

function ptoIncomingRequestsOutageMessage_() {
  return 'Due to a Google outage, the site is currently not working. Please try again later.';
}

function ptoIsMalformedIncomingRequestWriteError_(error) {
  const message = String((error && error.message) || error || '').trim();
  if (!message) return false;
  return /malformed Incoming Requests entry/i.test(message)
    || /Refusing to write malformed Incoming Requests entry/i.test(message)
    || /Refusing to write empty Incoming Requests entry/i.test(message);
}

function ptoNormalizeIncomingRequestWriteErrorMessage_(error) {
  if (ptoIsMalformedIncomingRequestWriteError_(error)) {
    return ptoIncomingRequestsOutageMessage_();
  }
  return String((error && error.message) || error || '').trim();
}

function ptoAssertValidIncomingRequestEntry_(entry, options) {
  if (!ptoIsValidIncomingRequestEntry_(entry, options)) {
    throw new Error(ptoIncomingRequestsOutageMessage_());
  }
  return true;
}

function ptoAssertValidIncomingRequestCell_(rawCell, defaultAdjuster) {
  const raw = String(rawCell || '').trim();
  if (!raw) throw new Error(ptoIncomingRequestsOutageMessage_());
  const parsed = ptoParseIncomingRequestEntries_(raw, ptoIncomingRequestExpectedAdjusterName_(defaultAdjuster));
  if (parsed.length !== 1) {
    throw new Error(ptoIncomingRequestsOutageMessage_());
  }
  ptoAssertValidIncomingRequestEntry_(parsed[0], { defaultAdjuster: defaultAdjuster });
  return parsed[0];
}

function ptoFormatIncomingRequestEntryForWrite_(entry, adjusterName) {
  const rec = (entry && typeof entry === 'object') ? entry : {};
  const name = ptoIncomingRequestExpectedAdjusterName_(adjusterName || rec.adjuster);
  const status = String(rec.rawStatus || rec.status || '').trim();
  ptoAssertValidIncomingRequestEntry_(Object.assign({}, rec, {
    adjuster: name,
    status: status,
    rawStatus: status
  }), { defaultAdjuster: name });
  const srDirectorName = ptoSanitizeIncomingRequestCellForWrite_(rec.srDirectorName || '');
  const srSuffix = srDirectorName ? ('.' + srDirectorName) : '';
  return [
    name,
    String(rec.dateMdy || '').trim(),
    ptoSanitizeIncomingRequestCellForWrite_(rec.type || 'PTO') || 'PTO',
    String(rec.submittedMdy || '').trim(),
    status
  ].join('.') + srSuffix;
}

function ptoStripIncomingRequestAdjusterPrefix_(rawCell) {
  return String(rawCell || '').trim().replace(/^.*?\.(?=(?:\d{1,2}\/\d{1,2}\/\d{4}|\d{4}-\d{1,2}-\d{1,2})\.)/, '');
}

function ptoCanonicalizeIncomingRequestCellAdjuster_(rawCell, adjusterName) {
  const raw = String(rawCell || '').trim();
  const target = ptoIncomingRequestExpectedAdjusterName_(adjusterName);
  if (!raw || !target) return raw;
  const withoutPrefix = ptoStripIncomingRequestAdjusterPrefix_(raw);
  if (withoutPrefix !== raw) return target + '.' + withoutPrefix;
  if (/^\d{1,2}\/\d{1,2}\/\d{4}\./.test(raw)) return target + '.' + raw;
  return raw;
}

function ptoSanitizeIncomingRequestCellForWrite_(rawCell) {
  return String(rawCell || '')
    .replace(/\|/g, '/')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function ptoAssertIncomingCellMatchesAdjuster_(rawCell, adjusterName, parser) {
  const raw = String(rawCell || '').trim();
  const target = ptoIncomingRequestExpectedAdjusterName_(adjusterName);
  if (!raw || !target) return true;
  const parseFn = (typeof parser === 'function')
    ? parser
    : ((typeof ptoParseIncomingRequestEntries_ === 'function') ? ptoParseIncomingRequestEntries_ : null);
  if (!parseFn) return true;
  const parsed = parseFn(raw, target) || [];
  const targetNorm = ptoNormalizePersonKey_(target);
  for (let i = 0; i < parsed.length; i++) {
    const entryName = ptoIncomingRequestExpectedAdjusterName_((parsed[i] && parsed[i].adjuster) || target);
    const entryNorm = ptoNormalizePersonKey_(entryName);
    if (entryName && targetNorm && entryNorm !== targetNorm) {
      throw new Error(
        'Incoming Requests cell belongs to ' +
        entryName +
        ', not ' +
        target +
        '. Write blocked.'
      );
    }
  }
  return true;
}

function ptoAssertIncomingRowCellsMatchAdjuster_(rowValues, adjusterName, parser) {
  const row = Array.isArray(rowValues) ? rowValues : [];
  const target = String(adjusterName || (row && row[0]) || '').trim();
  if (!target) return true;
  for (let c = 1; c < row.length; c++) {
    const raw = String(row[c] == null ? '' : row[c]).trim();
    if (!raw) continue;
    ptoAssertIncomingCellMatchesAdjuster_(raw, target, parser);
  }
  return true;
}

function ptoAssertIncomingRowChangedCellsMatchAdjuster_(beforeRowValues, afterRowValues, adjusterName, parser) {
  const before = Array.isArray(beforeRowValues) ? beforeRowValues : [];
  const after = Array.isArray(afterRowValues) ? afterRowValues : [];
  const target = String(adjusterName || after[0] || before[0] || '').trim();
  if (!target) return true;
  const width = Math.max(before.length, after.length, 1);
  for (let c = 1; c < width; c++) {
    const previous = String(before[c] == null ? '' : before[c]).trim();
    const next = String(after[c] == null ? '' : after[c]).trim();
    if (!next || next === previous) continue;
    ptoAssertIncomingCellMatchesAdjuster_(next, target, parser);
  }
  return true;
}

function ptoRequestWeight_(rawType) {
  return /half|partial|0\.5/i.test(String(rawType || '')) ? 0.5 : 1;
}


function ptoParseIsoDateLocal_(value) {
  const s = String(value || '').trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return isNaN(d) ? null : d;
}

function ptoDateToIsoLocal_(dateObj) {
  const d = (dateObj instanceof Date) ? dateObj : new Date(dateObj);
  if (isNaN(d)) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function ptoDateIsoToMdy_(iso) {
  const d = ptoParseIsoDateLocal_(iso);
  if (!d) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'M/d/yyyy');
}

function ptoEnsureSheetWithHeaders_(sheetName, headers) {
  const ss = getConfiguredSpreadsheet_();
  let sh = ss.getSheetByName(sheetName);
  if (!sh) sh = ss.insertSheet(sheetName);
  const want = headers || [];
  const width = Math.max(1, want.length);
  const existing = sh.getLastRow() >= 1
    ? sh.getRange(1, 1, 1, Math.max(width, sh.getLastColumn())).getValues()[0]
    : [];
  let mismatch = sh.getLastRow() < 1;
  if (!mismatch) {
    for (let i = 0; i < want.length; i++) {
      if (String(existing[i] || '').trim() !== String(want[i] || '')) {
        mismatch = true;
        break;
      }
    }
  }
  if (mismatch) sh.getRange(1, 1, 1, width).setValues([want]);
  return sh;
}

function ptoBuildHeaderMapByName_(headers) {
  const out = Object.create(null);
  (headers || []).forEach(function(h, idx) {
    out[String(h || '').trim().toLowerCase()] = idx;
  });
  return out;
}


function ptoIsPtoUsageType_(rawType) {
  const norm = String(rawType || '').toLowerCase();
  if (norm.includes('call')) return false;
  if (norm.includes('protected')) return false;
  if (norm.includes('leave') || norm.includes('fmla') || norm.includes('ada')) return false;
  return true;
}

function ptoNormalizeCallOffTypeToken_(value) {
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/[^a-z0-9]+/g, '');
}

function ptoGetCallOffTypeSet_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const memo = ptoExecMemo_();
  const cacheKey = ptoMemoKey_([
    'calloff_type_set_v1',
    workbook.getId(),
    ptoGetDataVersion_()
  ]);
  if (memo.callOffTypeSetByVersion[cacheKey]) return memo.callOffTypeSetByVersion[cacheKey];

  const set = new Set();
  const sh = workbook.getSheetByName('Call Off Types');
  if (sh && sh.getLastRow() >= 1) {
    const values = (typeof ptoGetSheetValuesCached_ === 'function')
      ? ptoGetSheetValuesCached_(workbook, sh.getName())
      : sh.getDataRange().getValues();
    for (let r = 0; r < values.length; r++) {
      const row = values[r] || [];
      for (let c = 0; c < row.length; c++) {
        const token = ptoNormalizeCallOffTypeToken_(row[c]);
        if (token) set.add(token);
      }
    }
  }
  memo.callOffTypeSetByVersion[cacheKey] = set;
  return set;
}

function ptoTypeLooksLikeCallOff_(rawType, callOffTypeSet) {
  const text = String(rawType || '').trim();
  if (!text) return false;
  if (/\bcall\s*offs?\b/i.test(text)) return true;
  const hay = ptoNormalizeCallOffTypeToken_(text);
  if (!hay) return false;
  const tokens = Array.from(callOffTypeSet || []);
  for (let i = 0; i < tokens.length; i++) {
    const token = String(tokens[i] || '').trim();
    if (!token) continue;
    if (hay.indexOf(token) >= 0) return true;
  }
  return false;
}

function ptoCoerceAvailabilityType_(rawType, options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const text = String(rawType || '').trim();
  if (!text) return '';
  if (/\bcall\s*offs?\b/i.test(text)) return text;
  const fallbackKind = String(opts.fallbackKind || opts.kind || '').trim().toLowerCase();
  if (
    fallbackKind === 'call off' ||
    fallbackKind === 'call offs' ||
    fallbackKind === 'calloff' ||
    fallbackKind === 'calloffs'
  ) {
    return 'Call Offs - ' + text;
  }
  const callOffTypeSet = (opts.callOffTypeSet instanceof Set) ? opts.callOffTypeSet : null;
  if (callOffTypeSet && ptoTypeLooksLikeCallOff_(text, callOffTypeSet)) {
    return 'Call Offs - ' + text;
  }
  return text;
}

function ptoAvailabilityRulesSheetCandidates_() {
  return ['Availability Counting Rules', 'AvailabilityCountingRules'];
}

function ptoAvailabilityRulesDefaultHeaders_() {
  return ['Scope', 'Scope Value', 'Type', 'Subtype', 'Count Against Availability', 'Count Against PTO'];
}

function ptoAdjusterLeaveRulesSheetCandidates_() {
  return ['Adjuster Leave Rules', 'AdjusterLeaveRules'];
}

function ptoAdjusterLeaveRulesDefaultHeaders_() {
  return ['Scope', 'Scope Value', 'Leave Type', 'Auto Approve'];
}

function ptoAvailabilityNormalizeToken_(value) {
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/\s+/g, ' ')
    .trim();
}

function ptoAvailabilityCompactToken_(value) {
  return ptoAvailabilityNormalizeToken_(value).replace(/\s+/g, '');
}

function ptoAvailabilityNormalizeScope_(rawScope) {
  const compact = ptoAvailabilityCompactToken_(rawScope);
  if (!compact) return 'ALL';
  if (
    compact === 'all' ||
    compact === 'global' ||
    compact === '_global' ||
    compact === 'allbuckets' ||
    compact === 'default'
  ) {
    return 'ALL';
  }
  if (compact === 'bucket' || compact === 'buckets' || compact === 'team' || compact === 'bucketteam') {
    return 'BUCKET';
  }
  if (compact === 'department' || compact === 'departments' || compact === 'dept') {
    return 'DEPARTMENT';
  }
  return 'ALL';
}

function ptoAvailabilityParseBool_(value, fallback) {
  if (value == null) return !!fallback;
  const text = String(value).trim();
  if (!text) return !!fallback;
  if (typeof ptoConfigBoolean_ === 'function') return ptoConfigBoolean_(value, fallback);
  const low = text.toLowerCase();
  if (low === 'true' || low === 'yes' || low === 'y' || low === '1' || low === 'on' || low === 'enabled') return true;
  if (low === 'false' || low === 'no' || low === 'n' || low === '0' || low === 'off' || low === 'disabled') return false;
  return !!fallback;
}

function ptoSplitTypeSubtype_(rawType, explicitSubtype) {
  const typeText = String(rawType || '').trim();
  const subtypeText = String(explicitSubtype || '').trim();
  if (subtypeText) return { type: typeText, subtype: subtypeText };
  if (!typeText) return { type: '', subtype: '' };
  const parts = typeText.split(/\s+-\s+/);
  if (parts.length < 2) return { type: typeText, subtype: '' };
  return {
    type: String(parts.shift() || '').trim(),
    subtype: String(parts.join(' - ') || '').trim()
  };
}

function ptoStripRequestPartialDaySuffix_(rawType) {
  const text = String(rawType || '').trim();
  if (!text) return '';
  return text
    .replace(/\s+-\s+half\s+day(?:\s+(?:am|pm))?$/i, '')
    .replace(/\s+-\s+partial\s+day(?:\s*\((?:am|pm)\))?$/i, '')
    .trim();
}

function ptoCompileAvailabilityCountingRules_(rules) {
  const src = Array.isArray(rules) ? rules : [];
  const out = [];
  src.forEach(function(item, idx) {
    const row = (item && typeof item === 'object') ? item : {};
    const scope = ptoAvailabilityNormalizeScope_(row.scope);
    const scopeValue = String(row.scopeValue || '').trim();
    const split = ptoSplitTypeSubtype_(row.type, row.subtype);
    const type = String(split.type || '').trim();
    const subtype = String(split.subtype || '').trim();
    const rawTypeToken = ptoAvailabilityNormalizeToken_(type);
    const rawSubtypeToken = ptoAvailabilityNormalizeToken_(subtype);
    const typeAny = rawTypeToken === '' || rawTypeToken === '*' || rawTypeToken === 'any' || rawTypeToken === 'all';
    const subtypeAny = rawSubtypeToken === '' || rawSubtypeToken === '*' || rawSubtypeToken === 'any' || rawSubtypeToken === 'all';
    out.push({
      rowIndex: Number(row.rowIndex || idx + 2),
      scope: scope,
      scopeValue: scopeValue,
      scopeValueNorm: ptoAvailabilityNormalizeToken_(scopeValue),
      type: type,
      subtype: subtype,
      typeNorm: typeAny ? '' : rawTypeToken,
      typeCompact: typeAny ? '' : ptoAvailabilityCompactToken_(type),
      subtypeNorm: subtypeAny ? '' : rawSubtypeToken,
      subtypeCompact: subtypeAny ? '' : ptoAvailabilityCompactToken_(subtype),
      typeAny: typeAny,
      subtypeAny: subtypeAny,
      specificity: (typeAny ? 0 : 2) + (subtypeAny ? 0 : 1),
      scopeRank: scope === 'BUCKET' ? 3 : (scope === 'DEPARTMENT' ? 2 : 1),
      countAgainstAvailability: ptoAvailabilityParseBool_(row.countAgainstAvailability, true),
      countAgainstPto: ptoAvailabilityParseBool_(row.countAgainstPto, ptoAvailabilityParseBool_(row.countAgainstAvailability, true))
    });
  });
  return out;
}

function ptoCompileAdjusterLeaveRules_(rules) {
  const src = Array.isArray(rules) ? rules : [];
  const out = [];
  src.forEach(function(item, idx) {
    const row = (item && typeof item === 'object') ? item : {};
    const scope = ptoAvailabilityNormalizeScope_(row.scope);
    const scopeValue = String(row.scopeValue || '').trim();
    const leaveType = String(row.leaveType || row.type || '').trim();
    if (!leaveType) return;
    const split = ptoSplitTypeSubtype_(leaveType, '');
    const baseType = String(split.type || '').trim();
    const subtype = String(split.subtype || '').trim();
    if (/^pto$/i.test(leaveType) || /^pto$/i.test(baseType)) return;
    const aliasValue = subtype && /^leave$/i.test(baseType) ? subtype : leaveType;
    out.push({
      rowIndex: Number(row.rowIndex || idx + 2),
      scope: scope,
      scopeValue: scopeValue,
      scopeValueNorm: ptoAvailabilityNormalizeToken_(scopeValue),
      leaveType: leaveType,
      leaveTypeNorm: ptoAvailabilityNormalizeToken_(leaveType),
      leaveTypeCompact: ptoAvailabilityCompactToken_(leaveType),
      leaveTypeAlias: aliasValue,
      leaveTypeAliasNorm: ptoAvailabilityNormalizeToken_(aliasValue),
      leaveTypeAliasCompact: ptoAvailabilityCompactToken_(aliasValue),
      scopeRank: scope === 'BUCKET' ? 3 : (scope === 'DEPARTMENT' ? 2 : 1),
      autoApprove: ptoAvailabilityParseBool_(row.autoApprove, false)
    });
  });
  return out;
}

function ptoGetAvailabilityCountingRules_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const memo = ptoExecMemo_();
  const cacheKey = ptoMemoKey_([
    'availability_rules_v1',
    workbook.getId(),
    ptoGetDataVersion_()
  ]);
  if (memo.availabilityRulesByVersion[cacheKey]) return memo.availabilityRulesByVersion[cacheKey];

  const out = {
    sheetName: '',
    hasRules: false,
    rules: [],
    compiled: [],
    generatedAtIso: new Date().toISOString()
  };
  const sh = getFirstExistingSheet_(workbook, ptoAvailabilityRulesSheetCandidates_());
  if (!sh || sh.getLastRow() < 2) {
    memo.availabilityRulesByVersion[cacheKey] = out;
    return out;
  }

  const values = (typeof ptoGetSheetValuesCached_ === 'function')
    ? ptoGetSheetValuesCached_(workbook, sh.getName())
    : sh.getDataRange().getValues();
  if (!values || values.length < 2) {
    out.sheetName = sh.getName();
    memo.availabilityRulesByVersion[cacheKey] = out;
    return out;
  }

  const headers = (values[0] || []).map(function(v) { return String(v || '').trim(); });
  const iScope = ptoFindHeaderIndex_(headers, ['Scope', 'Rule Scope', 'Applies To'], 0);
  const iScopeValue = ptoFindHeaderIndex_(headers, ['Scope Value', 'ScopeValue', 'Value', 'Target'], 1);
  const iType = ptoFindHeaderIndex_(headers, ['Type', 'Time Off Type', 'Request Type'], 2);
  const iSubtype = ptoFindHeaderIndex_(headers, ['Subtype', 'Sub Type'], 3);
  const iCount = ptoFindHeaderIndex_(headers, ['Count Against Availability', 'CountAgainstAvailability', 'Count Against', 'Include in Availability'], 4);
  const iCountPto = ptoFindHeaderIndex_(headers, ['Count Against PTO', 'CountAgainstPTO', 'Counts Against PTO', 'Include in PTO'], 5);

  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const scopeRaw = String((iScope >= 0 ? row[iScope] : '') || '').trim();
    const scopeValueRaw = String((iScopeValue >= 0 ? row[iScopeValue] : '') || '').trim();
    const typeRaw = String((iType >= 0 ? row[iType] : '') || '').trim();
    const subtypeRaw = String((iSubtype >= 0 ? row[iSubtype] : '') || '').trim();
    const countRaw = (iCount >= 0) ? row[iCount] : '';
    const countPtoRaw = (iCountPto >= 0) ? row[iCountPto] : '';
    const hasData =
      scopeRaw !== '' ||
      scopeValueRaw !== '' ||
      typeRaw !== '' ||
      subtypeRaw !== '' ||
      !(countRaw == null || String(countRaw).trim() === '') ||
      !(countPtoRaw == null || String(countPtoRaw).trim() === '');
    if (!hasData) continue;
    out.rules.push({
      rowIndex: r + 1,
      scope: ptoAvailabilityNormalizeScope_(scopeRaw),
      scopeValue: scopeValueRaw,
      type: typeRaw,
      subtype: subtypeRaw,
      countAgainstAvailability: ptoAvailabilityParseBool_(countRaw, true),
      countAgainstPto: ptoAvailabilityParseBool_(countPtoRaw, ptoAvailabilityParseBool_(countRaw, true))
    });
  }

  out.sheetName = sh.getName();
  out.hasRules = out.rules.length > 0;
  out.compiled = ptoCompileAvailabilityCountingRules_(out.rules);
  memo.availabilityRulesByVersion[cacheKey] = out;
  return out;
}

function ptoGetAdjusterLeaveRules_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const memo = ptoExecMemo_();
  const cacheKey = ptoMemoKey_([
    'adjuster_leave_rules_v1',
    workbook.getId(),
    ptoGetDataVersion_()
  ]);
  if (memo.adjusterLeaveRulesByVersion[cacheKey]) return memo.adjusterLeaveRulesByVersion[cacheKey];

  const out = {
    sheetName: '',
    hasRules: false,
    rules: [],
    compiled: [],
    generatedAtIso: new Date().toISOString()
  };
  const sh = getFirstExistingSheet_(workbook, ptoAdjusterLeaveRulesSheetCandidates_());
  if (!sh || sh.getLastRow() < 2) {
    memo.adjusterLeaveRulesByVersion[cacheKey] = out;
    return out;
  }

  const values = (typeof ptoGetSheetValuesCached_ === 'function')
    ? ptoGetSheetValuesCached_(workbook, sh.getName())
    : sh.getDataRange().getValues();
  if (!values || values.length < 2) {
    out.sheetName = sh.getName();
    memo.adjusterLeaveRulesByVersion[cacheKey] = out;
    return out;
  }

  const headers = (values[0] || []).map(function(v) { return String(v || '').trim(); });
  const iScope = ptoFindHeaderIndex_(headers, ['Scope', 'Rule Scope', 'Applies To'], 0);
  const iScopeValue = ptoFindHeaderIndex_(headers, ['Scope Value', 'ScopeValue', 'Value', 'Target'], 1);
  const iLeaveType = ptoFindHeaderIndex_(headers, ['Leave Type', 'LeaveType', 'Type', 'Time Off Type', 'Request Type'], 2);
  const iAutoApprove = ptoFindHeaderIndex_(headers, ['Auto Approve', 'AutoApprove', 'Auto Approved', 'AutoApproved'], 3);

  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const scopeRaw = String((iScope >= 0 ? row[iScope] : '') || '').trim();
    const scopeValueRaw = String((iScopeValue >= 0 ? row[iScopeValue] : '') || '').trim();
    const leaveTypeRaw = String((iLeaveType >= 0 ? row[iLeaveType] : '') || '').trim();
    const autoApproveRaw = iAutoApprove >= 0 ? row[iAutoApprove] : '';
    const hasData =
      scopeRaw !== '' ||
      scopeValueRaw !== '' ||
      leaveTypeRaw !== '' ||
      !(autoApproveRaw == null || String(autoApproveRaw).trim() === '');
    if (!hasData) continue;
    if (!leaveTypeRaw || /^pto$/i.test(leaveTypeRaw)) continue;
    out.rules.push({
      rowIndex: r + 1,
      scope: ptoAvailabilityNormalizeScope_(scopeRaw),
      scopeValue: scopeValueRaw,
      leaveType: leaveTypeRaw,
      autoApprove: ptoAvailabilityParseBool_(autoApproveRaw, false)
    });
  }

  out.sheetName = sh.getName();
  out.hasRules = out.rules.length > 0;
  out.compiled = ptoCompileAdjusterLeaveRules_(out.rules);
  memo.adjusterLeaveRulesByVersion[cacheKey] = out;
  return out;
}

function ptoResolveAdjusterLeaveRules_(context, options) {
  const ctx = (context && typeof context === 'object') ? context : {};
  const opts = (options && typeof options === 'object') ? options : {};
  const workbook = opts.ss || getConfiguredSpreadsheet_();
  const rulesData = (opts.rulesData && typeof opts.rulesData === 'object')
    ? opts.rulesData
    : ptoGetAdjusterLeaveRules_(workbook);
  const compiled = Array.isArray(rulesData.compiled)
    ? rulesData.compiled
    : ptoCompileAdjusterLeaveRules_(rulesData.rules || []);
  const bucketNorm = ptoAvailabilityNormalizeToken_(ctx.bucket);
  const departmentNorm = ptoAvailabilityNormalizeToken_(ctx.department);
  const bestByType = Object.create(null);

  for (let i = 0; i < compiled.length; i++) {
    const rule = compiled[i];
    if (!rule || !rule.leaveTypeNorm) continue;
    if (rule.scope === 'BUCKET') {
      if (!bucketNorm || !rule.scopeValueNorm || bucketNorm !== rule.scopeValueNorm) continue;
    } else if (rule.scope === 'DEPARTMENT') {
      if (!departmentNorm || !rule.scopeValueNorm || departmentNorm !== rule.scopeValueNorm) continue;
    }

    const key = String(rule.leaveTypeNorm || rule.leaveTypeCompact || '').trim();
    if (!key) continue;
    const current = bestByType[key];
    if (!current) {
      bestByType[key] = rule;
      continue;
    }
    if (rule.scopeRank > current.scopeRank) {
      bestByType[key] = rule;
      continue;
    }
    if (rule.scopeRank < current.scopeRank) continue;
    if (rule.rowIndex >= current.rowIndex) bestByType[key] = rule;
  }

  const optionsList = Object.keys(bestByType)
    .map(function(key) { return bestByType[key]; })
    .sort(function(a, b) {
      const typeCmp = String(a.leaveType || '').localeCompare(String(b.leaveType || ''));
      if (typeCmp !== 0) return typeCmp;
      return Number(a.rowIndex || 0) - Number(b.rowIndex || 0);
    })
    .map(function(rule) {
      return {
        rowIndex: Number(rule.rowIndex || 0),
        scope: String(rule.scope || 'ALL'),
        scopeValue: String(rule.scopeValue || ''),
        type: String(rule.leaveType || ''),
        autoApprove: !!rule.autoApprove
      };
    });

  const optionMap = Object.create(null);
  optionsList.forEach(function(option) {
    const key = ptoAvailabilityNormalizeToken_(option.type);
    if (!key) return;
    optionMap[key] = option;
    const split = ptoSplitTypeSubtype_(option.type, '');
    const alias = String(split.subtype || '').trim();
    const aliasKey = ptoAvailabilityNormalizeToken_(alias);
    if (aliasKey && !optionMap[aliasKey]) optionMap[aliasKey] = option;
  });

  return {
    sheetName: String(rulesData.sheetName || ''),
    hasRules: !!rulesData.hasRules,
    generatedAtIso: String(rulesData.generatedAtIso || new Date().toISOString()),
    options: optionsList,
    optionMap: optionMap
  };
}

function ptoResolveAdjusterLeaveType_(rawType, context, options) {
  const text = String(rawType || '').trim();
  const lookupText = ptoStripRequestPartialDaySuffix_(text) || text;
  const split = ptoSplitTypeSubtype_(lookupText, '');
  const baseType = String(split.type || text || 'PTO').trim() || 'PTO';
  if (/^pto$/i.test(baseType)) {
    return {
      allowed: true,
      type: 'PTO',
      autoApprove: false,
      isPto: true
    };
  }
  const resolved = ptoResolveAdjusterLeaveRules_(context, options);
  const rawKey = ptoAvailabilityNormalizeToken_(lookupText);
  const baseKey = ptoAvailabilityNormalizeToken_(baseType);
  const subtypeKey = ptoAvailabilityNormalizeToken_(split.subtype || '');
  const match = resolved.optionMap[rawKey] || resolved.optionMap[subtypeKey] || resolved.optionMap[baseKey];
  if (!match) {
    return {
      allowed: false,
      type: lookupText || text || baseType,
      autoApprove: false,
      isPto: false
    };
  }
  return {
    allowed: true,
    type: String(match.type || text || baseType),
    autoApprove: !!match.autoApprove,
    isPto: false,
    scope: String(match.scope || ''),
    scopeValue: String(match.scopeValue || '')
  };
}

function ptoGetAvailabilityCountingRulesForClient_(ss) {
  const data = ptoGetAvailabilityCountingRules_(ss || getConfiguredSpreadsheet_());
  return {
    sheetName: String(data.sheetName || ''),
    hasRules: !!data.hasRules,
    generatedAtIso: String(data.generatedAtIso || new Date().toISOString()),
    rules: (data.rules || []).map(function(rule) {
      return {
        rowIndex: Number(rule.rowIndex || 0),
        scope: String(rule.scope || 'ALL'),
        scopeValue: String(rule.scopeValue || ''),
        type: String(rule.type || ''),
        subtype: String(rule.subtype || ''),
        countAgainstAvailability: !!rule.countAgainstAvailability,
        countAgainstPto: !!rule.countAgainstPto
      };
    })
  };
}

function ptoResolveAvailabilityRuleMatch_(context, options) {
  const ctx = (context && typeof context === 'object') ? context : {};
  const opts = (options && typeof options === 'object') ? options : {};
  const workbook = opts.ss || getConfiguredSpreadsheet_();
  const rulesData = (opts.rulesData && typeof opts.rulesData === 'object')
    ? opts.rulesData
    : ptoGetAvailabilityCountingRules_(workbook);
  const compiled = Array.isArray(rulesData.compiled) ? rulesData.compiled : ptoCompileAvailabilityCountingRules_(rulesData.rules || []);

  const fallbackKind = String(ctx.fallbackKind || opts.fallbackKind || '').trim();
  const callOffTypeSet = (opts.callOffTypeSet instanceof Set)
    ? opts.callOffTypeSet
    : ptoGetCallOffTypeSet_(workbook);
  const rawType = String(ctx.rawType || ctx.type || '').trim();
  const effectiveRawType = ptoCoerceAvailabilityType_(rawType, {
    fallbackKind: fallbackKind,
    callOffTypeSet: callOffTypeSet
  });
  const baseTypeForSplit = ptoCoerceAvailabilityType_(String(ctx.type || '').trim() || effectiveRawType, {
    fallbackKind: fallbackKind,
    callOffTypeSet: callOffTypeSet
  });
  const split = ptoSplitTypeSubtype_(baseTypeForSplit, ctx.subtype || '');
  const typeNorm = ptoAvailabilityNormalizeToken_(split.type);
  const typeCompact = ptoAvailabilityCompactToken_(split.type);
  const subtypeNorm = ptoAvailabilityNormalizeToken_(split.subtype);
  const subtypeCompact = ptoAvailabilityCompactToken_(split.subtype);
  const bucketNorm = ptoAvailabilityNormalizeToken_(ctx.bucket);
  const departmentNorm = ptoAvailabilityNormalizeToken_(ctx.department);

  const defaultTypeForEvaluation = effectiveRawType || baseTypeForSplit;
  const defaultResult = (typeof opts.defaultResult === 'boolean')
    ? opts.defaultResult
    : (defaultTypeForEvaluation ? ptoIsPtoUsageType_(defaultTypeForEvaluation) : fallbackKind === 'PTO');
  if (!compiled.length) {
    return {
      best: null,
      defaultResult: defaultResult
    };
  }

  let best = null;
  for (let i = 0; i < compiled.length; i++) {
    const rule = compiled[i];
    if (!rule) continue;
    if (rule.scope === 'BUCKET') {
      if (!bucketNorm || !rule.scopeValueNorm || bucketNorm !== rule.scopeValueNorm) continue;
    } else if (rule.scope === 'DEPARTMENT') {
      if (!departmentNorm || !rule.scopeValueNorm || departmentNorm !== rule.scopeValueNorm) continue;
    }

    if (!rule.typeAny) {
      const typeMatches = rule.typeNorm === typeNorm || (rule.typeCompact && rule.typeCompact === typeCompact);
      if (!typeMatches) continue;
    }
    if (!rule.subtypeAny) {
      const subtypeMatches = rule.subtypeNorm === subtypeNorm || (rule.subtypeCompact && rule.subtypeCompact === subtypeCompact);
      if (!subtypeMatches) continue;
    }

    if (!best) {
      best = rule;
      continue;
    }
    if (rule.scopeRank > best.scopeRank) {
      best = rule;
      continue;
    }
    if (rule.scopeRank < best.scopeRank) continue;
    if (rule.specificity > best.specificity) {
      best = rule;
      continue;
    }
    if (rule.specificity < best.specificity) continue;
    if (rule.rowIndex >= best.rowIndex) best = rule;
  }

  return {
    best: best,
    defaultResult: defaultResult
  };
}

function ptoCountsAgainstAvailability_(context, options) {
  const resolved = ptoResolveAvailabilityRuleMatch_(context, options);
  if (!resolved.best) return !!resolved.defaultResult;
  return !!resolved.best.countAgainstAvailability;
}

function ptoCountsAgainstPto_(context, options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const resolved = ptoResolveAvailabilityRuleMatch_(context, options);
  const defaultResult = (typeof opts.defaultResultPto === 'boolean')
    ? opts.defaultResultPto
    : !!resolved.defaultResult;
  if (!resolved.best) return defaultResult;
  return !!resolved.best.countAgainstPto;
}

function ptoProjectedApprovedUnits_(currentApprovedUnits, requestUnits) {
  const current = Math.max(0, Number(currentApprovedUnits || 0));
  const request = Math.max(0, Number(requestUnits || 0));
  return current + request;
}

function ptoWithinAutoApprovalLimit_(currentApprovedUnits, requestUnits, autoApprovalDays) {
  const limit = Math.max(0, Number(autoApprovalDays || 0));
  const projected = ptoProjectedApprovedUnits_(currentApprovedUnits, requestUnits);
  return projected <= (limit + 1e-9);
}

function ptoExceedsAutoApprovalLimit_(currentApprovedUnits, requestUnits, autoApprovalDays) {
  return !ptoWithinAutoApprovalLimit_(currentApprovedUnits, requestUnits, autoApprovalDays);
}

function ptoEscapeHtml_(value) {
  const entityMap = {
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;'
  };
  return String(value == null ? '' : value).replace(/[&<>"']/g, function(ch) { return entityMap[ch]; });
}

function ptoParseIncomingRequestEntries_(rawCell, defaultAdjuster) {
  const out = [];
  const raw = String(rawCell || '').trim();
  if (!raw || raw.indexOf('.') < 0) return out;
  const chunks = raw.split('|').map(function(s) { return String(s || '').trim(); }).filter(Boolean);
  const source = chunks.length ? chunks : [raw];

  source.forEach(function(chunk, idx) {
    const parsedChunk = ptoParseIncomingRequestChunk_(chunk, defaultAdjuster);
    if (!parsedChunk) return;
    const dateObj = new Date(parsedChunk.dateMdy);
    if (isNaN(dateObj)) return;
    dateObj.setHours(0, 0, 0, 0);
    const dateIso = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    out.push({
      entryIndex: idx,
      adjuster: parsedChunk.adjuster,
      dateMdy: parsedChunk.dateMdy,
      dateIso: dateIso,
      dateText: dateObj.toDateString(),
      type: parsedChunk.type,
      submittedMdy: parsedChunk.submittedMdy,
      status: ptoNormalizeIncomingStatus_(parsedChunk.status),
      rawStatus: String(parsedChunk.status || '').trim(),
      srDirectorName: parsedChunk.srDirectorName
    });
  });
  return out;
}

function ptoParseIncomingRequestChunk_(chunk, defaultAdjuster) {
  const text = String(chunk || '').trim();
  if (!text) return null;
  const mdy = '\\d{1,2}\\/\\d{1,2}\\/\\d{4}';
  const iso = '\\d{4}-\\d{1,2}-\\d{1,2}';
  const dateToken = '(?:' + mdy + '|' + iso + ')';
  const firstDateRe = new RegExp('(^|\\.)(' + dateToken + ')\\.');
  const firstDate = firstDateRe.exec(text);
  if (!firstDate) return null;
  const dateMdy = ptoFormatIncomingRequestMdy_(firstDate[2]);
  if (!dateMdy) return null;
  const prefixEnd = Number(firstDate.index || 0) + (firstDate[1] ? 1 : 0);
  const adjusterPrefix = text.slice(0, prefixEnd).replace(/\.$/, '').trim();
  const restStart = Number(firstDate.index || 0) + String(firstDate[0] || '').length;
  const rest = text.slice(restStart);

  const standardTailRe = new RegExp('^(.*)\\.(' + dateToken + ')\\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\\d*)(?:\\.(.*))?$', 'i');
  const standardTail = rest.match(standardTailRe);
  if (standardTail) {
    const submittedMdy = ptoFormatIncomingRequestMdy_(standardTail[2]);
    if (!submittedMdy) return null;
    return {
      adjuster: String(adjusterPrefix || defaultAdjuster || '').trim(),
      dateMdy: dateMdy,
      type: String(standardTail[1] || 'PTO').trim() || 'PTO',
      submittedMdy: submittedMdy,
      status: String(standardTail[3] || '').trim(),
      srDirectorName: String(standardTail[4] || '').trim()
    };
  }

  const legacyTailRe = new RegExp('^(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\\d*)\\.(' + dateToken + ')$', 'i');
  const legacyTail = rest.match(legacyTailRe);
  if (!legacyTail) return null;
  const legacySubmittedMdy = ptoFormatIncomingRequestMdy_(legacyTail[2]);
  if (!legacySubmittedMdy) return null;
  return {
    adjuster: String(adjusterPrefix || defaultAdjuster || '').trim(),
    dateMdy: dateMdy,
    type: 'PTO',
    submittedMdy: legacySubmittedMdy,
    status: String(legacyTail[1] || '').trim(),
    srDirectorName: ''
  };
}

function ptoFormatIncomingRequestMdy_(value) {
  const raw = String(value || '').trim();
  if (!raw) return '';
  let dateObj = null;
  let m = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) {
    dateObj = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  } else {
    m = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m) return '';
    dateObj = new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2]));
  }
  if (!dateObj || isNaN(dateObj)) return '';
  return Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'M/d/yyyy');
}

function ptoParseIncomingRequestEntriesLegacy_(rawCell, defaultAdjuster) {
  const out = [];
  const raw = String(rawCell || '').trim();
  if (!raw || raw.indexOf('.') < 0) return out;
  const chunks = raw.split('|').map(function(s) { return String(s || '').trim(); }).filter(Boolean);
  const source = chunks.length ? chunks : [raw];
  const re = /^(?:(.*?)\.)?(\d{1,2}\/\d{1,2}\/\d{4})\.(.*?)\.(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)(?:\.(.*))?$/i;
  const legacyRe = /^(?:(.*?)\.)?(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)\.(\d{1,2}\/\d{1,2}\/\d{4})$/i;

  source.forEach(function(chunk, idx) {
    const m = chunk.match(re);
    let adjuster = '';
    let dateMdy = '';
    let type = 'PTO';
    let submittedMdy = '';
    let status = '';
    let srDirectorName = '';
    if (m) {
      adjuster = String(m[1] || defaultAdjuster || '').trim();
      dateMdy = String(m[2] || '').trim();
      type = String(m[3] || 'PTO').trim() || 'PTO';
      submittedMdy = String(m[4] || '').trim();
      status = String(m[5] || '').trim();
      srDirectorName = String(m[6] || '').trim();
    } else {
      const legacy = chunk.match(legacyRe);
      if (!legacy) return;
      adjuster = String(legacy[1] || defaultAdjuster || '').trim();
      dateMdy = String(legacy[2] || '').trim();
      type = 'PTO';
      submittedMdy = String(legacy[4] || '').trim();
      status = String(legacy[3] || '').trim();
    }
    const dateObj = new Date(dateMdy);
    if (isNaN(dateObj)) return;
    dateObj.setHours(0, 0, 0, 0);
    const dateIso = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    out.push({
      entryIndex: idx,
      adjuster: adjuster,
      dateMdy: dateMdy,
      dateIso: dateIso,
      dateText: dateObj.toDateString(),
      type: type,
      submittedMdy: submittedMdy,
      status: ptoNormalizeIncomingStatus_(status),
      rawStatus: String(status || '').trim(),
      srDirectorName: srDirectorName
    });
  });
  return out;
}

function ptoGetIncomingRequestsIndex_(opts) {
  const options = opts || {};
  const t0 = ptoPerfNow_();
  const ss = getConfiguredSpreadsheet_();
  const includeRawCell = options.includeRawCell !== false;
  const requestedStatuses = Array.isArray(options.statuses)
    ? options.statuses.map(function(s) { return ptoNormalizeIncomingStatus_(s); }).filter(Boolean)
    : [];
  const statusTokenSet = new Set();
  requestedStatuses.forEach(function(status) {
    const normalized = String(status || '').toLowerCase();
    if (normalized === 'approved') statusTokenSet.add('approved');
    if (normalized === 'pending') statusTokenSet.add('pending');
    if (normalized === 'denied') statusTokenSet.add('denied');
    if (normalized === 'cancelled') {
      statusTokenSet.add('cancelled');
      statusTokenSet.add('canceled');
    }
    if (normalized === 'waitlisted') statusTokenSet.add('waitlist');
  });
  const statusTokens = Array.from(statusTokenSet).sort();
  const useFastStatusScan = !!options.fastStatusScan && statusTokens.length > 0;
  const wantedAdjusters = new Set();
  const wantedAdjustersNorm = new Set();
  const scopedAdjusters = Array.isArray(options.adjusters)
    ? options.adjusters
    : (options.adjuster ? [options.adjuster] : []);
  scopedAdjusters.forEach(function(name) {
    const clean = String(name || '').trim();
    if (!clean) return;
    wantedAdjusters.add(clean);
    wantedAdjustersNorm.add(ptoNormalizePersonKey_(clean));
  });
  const isScopedByAdjuster = wantedAdjusters.size > 0;
  const scopeKey = isScopedByAdjuster
    ? ('scope:' + ptoHashText_(Array.from(wantedAdjustersNorm).sort().join('|')))
    : 'scope:all';
  const parseScopeKey = useFastStatusScan
    ? ('status:' + ptoHashText_(statusTokens.join('|')))
    : 'status:none';
  const cacheKey = ptoBuildVersionedCacheKey_(
    'incoming_index_v7:' + (includeRawCell ? 'raw' : 'noraw') + ':' + scopeKey + ':' + parseScopeKey
  );
  let base = null;
  let fromCache = false;
  const cache = CacheService.getScriptCache();
  const useCache = !options.skipCache;
  if (useCache) {
    try {
      const hit = ptoCacheGetLarge_(cache, cacheKey);
      if (hit) {
        base = JSON.parse(hit);
        fromCache = !!(base && Array.isArray(base.entries));
      }
    } catch (_) {}
  }

  if (!base || !Array.isArray(base.entries)) {
    const entries = [];
    const canUseIndexedRead = (typeof ptoFastRequestSupportsIndexedReads_ === 'function')
      && ptoFastRequestSupportsIndexedReads_(ss)
      && (typeof ptoFastRequestReadEntryIndexState_ === 'function');
    if (canUseIndexedRead) {
      const entryState = ptoFastRequestReadEntryIndexState_(ss);
      let records = Array.isArray(entryState.rows) ? entryState.rows.slice() : [];
      if (isScopedByAdjuster) {
        records = records.filter(function(rec) {
          const adjuster = String((rec && rec.adjusterName) || '').trim();
          if (!adjuster) return false;
          return wantedAdjusters.has(adjuster) || wantedAdjustersNorm.has(ptoNormalizePersonKey_(adjuster));
        });
      }
      if (useFastStatusScan) {
        const allow = new Set(requestedStatuses);
        records = records.filter(function(rec) {
          const status = ptoNormalizeIncomingStatus_((rec && (rec.statusNorm || rec.rawStatus)) || '');
          return allow.has(status);
        });
      }
      const rawBySegment = includeRawCell && records.length && (typeof ptoFastRequestReadIncomingSegmentValues_ === 'function')
        ? ptoFastRequestReadIncomingSegmentValues_(ss, records.map(function(rec) {
            return {
              rowNum: Number((rec && rec.rowNum) || 0),
              colNum: Number((rec && rec.colNum) || 0)
            };
          }))
        : Object.create(null);
      for (let i = 0; i < records.length; i++) {
        const rec = records[i] || {};
        const adjuster = String(rec.adjusterName || '').trim();
        const type = String(rec.type || 'PTO').trim() || 'PTO';
        const dateIso = String(rec.dateIso || '').trim();
        const dateMdy = String(rec.dateMdy || '').trim();
        const parsedDate = dateIso ? ptoParseIsoDateLocal_(dateIso) : new Date(dateMdy);
        const dateObj = parsedDate && !isNaN(parsedDate) ? parsedDate : null;
        entries.push({
          adjuster: adjuster,
          row: Number(rec.rowNum || 0),
          col: Number(rec.colNum || 0),
          entryIndex: Number(rec.entryIndex || 0),
          dateMdy: dateMdy,
          dateIso: dateIso,
          dateText: dateObj ? dateObj.toDateString() : '',
          type: type,
          submittedMdy: String(rec.submittedMdy || '').trim(),
          status: ptoNormalizeIncomingStatus_(rec.statusNorm || rec.rawStatus || ''),
          weight: ptoRequestWeight_(type),
          isHolidayBid: /holiday\s*bid/i.test(type),
          isPtoUsage: ptoIsPtoUsageType_(type),
          rawCell: includeRawCell ? String(rawBySegment[`${Number(rec.rowNum || 0)}|${Number(rec.colNum || 0)}`] || '') : '',
          sourceShape: 'incoming_segment'
        });
      }
    } else {
      const canUseScopedPackedRead = isScopedByAdjuster
        && typeof ptoFastRequestIncomingLayoutIsPacked_ === 'function'
        && ptoFastRequestIncomingLayoutIsPacked_(ss)
        && typeof ptoFastRequestResolveIncomingRowContext_ === 'function';
      if (canUseScopedPackedRead) {
        const handledAdjusters = new Set();
        const scopedNames = Array.from(wantedAdjusters);
        const includeEntryFromRaw_ = function(adjuster, rowNum, colNum, raw) {
          const parsed = ptoParseIncomingRequestEntries_(raw, adjuster);
          for (let i = 0; i < parsed.length; i++) {
            const e = parsed[i];
            entries.push({
              adjuster: adjuster,
              row: rowNum,
              col: colNum,
              entryIndex: Number(e.entryIndex || 0),
              dateMdy: e.dateMdy,
              dateIso: e.dateIso,
              dateText: e.dateText,
              type: e.type,
              submittedMdy: e.submittedMdy,
              status: e.status,
              weight: ptoRequestWeight_(e.type),
              isHolidayBid: /holiday\s*bid/i.test(String(e.type || '')),
              isPtoUsage: ptoIsPtoUsageType_(e.type),
              rawCell: includeRawCell ? raw : '',
              sourceShape: 'incoming_packed_row'
            });
          }
        };
        for (let n = 0; n < scopedNames.length; n++) {
          const wantedName = String(scopedNames[n] || '').trim();
          if (!wantedName) continue;
          const rowContext = ptoFastRequestResolveIncomingRowContext_(ss, wantedName, {
            forceDirectTail: true,
            skipIndexedLookup: true
          });
          if (!rowContext || !Array.isArray(rowContext.rowValues)) continue;
          const adjuster = String(rowContext.canonicalName || wantedName).trim();
          const adjusterKey = ptoNormalizePersonKey_(adjuster);
          if (!adjuster || handledAdjusters.has(adjusterKey)) continue;
          handledAdjusters.add(adjusterKey);
          const rowValues = rowContext.rowValues;
          for (let c = 1; c < rowValues.length; c++) {
            const raw = String(rowValues[c] || '');
            if (!raw || raw.indexOf('.') < 0) continue;
            if (useFastStatusScan) {
              const rawLower = raw.toLowerCase();
              let statusMatch = false;
              for (let i = 0; i < statusTokens.length; i++) {
                if (rawLower.indexOf(statusTokens[i]) >= 0) {
                  statusMatch = true;
                  break;
                }
              }
              if (!statusMatch) continue;
            }
            includeEntryFromRaw_(adjuster, Number(rowContext.rowNum || 0), c + 1, raw);
          }
        }
      } else {
      const values = ptoGetSheetValuesCached_(ss, 'Incoming Requests');
      for (let r = 0; r < values.length; r++) {
        const row = values[r] || [];
        const adjuster = String(row[0] || '').trim();
        if (!adjuster) continue;
        if (isScopedByAdjuster) {
          const adjusterNorm = ptoNormalizePersonKey_(adjuster);
          if (!wantedAdjusters.has(adjuster) && !wantedAdjustersNorm.has(adjusterNorm)) continue;
        }
        for (let c = 1; c < row.length; c++) {
          const raw = String(row[c] || '');
          if (!raw || raw.indexOf('.') < 0) continue;
          if (useFastStatusScan) {
            const rawLower = raw.toLowerCase();
            let statusMatch = false;
            for (let i = 0; i < statusTokens.length; i++) {
              if (rawLower.indexOf(statusTokens[i]) >= 0) {
                statusMatch = true;
                break;
              }
            }
            if (!statusMatch) continue;
          }
          const parsed = ptoParseIncomingRequestEntries_(raw, adjuster);
          for (let i = 0; i < parsed.length; i++) {
            const e = parsed[i];
            entries.push({
              adjuster: adjuster,
              row: r + 1,
              col: c + 1,
              entryIndex: Number(e.entryIndex || 0),
              dateMdy: e.dateMdy,
              dateIso: e.dateIso,
              dateText: e.dateText,
              type: e.type,
              submittedMdy: e.submittedMdy,
              status: e.status,
              weight: ptoRequestWeight_(e.type),
              isHolidayBid: /holiday\s*bid/i.test(String(e.type || '')),
              isPtoUsage: ptoIsPtoUsageType_(e.type),
              rawCell: includeRawCell ? raw : '',
              sourceShape: 'incoming_cell'
            });
          }
        }
      }
      }
    }
    base = {
      generatedAtIso: new Date().toISOString(),
      entries: entries
    };
    if (useCache) {
      try { ptoCachePutLarge_(cache, cacheKey, JSON.stringify(base), 600); } catch (_) {}
    }
  }

  let rows = base.entries || [];
  if (options.adjuster) {
    const wantedAdjuster = String(options.adjuster || '').trim();
    rows = rows.filter(function(e) { return String(e.adjuster || '').trim() === wantedAdjuster; });
  }
  if (isScopedByAdjuster) {
    rows = rows.filter(function(e) {
      const name = String((e && e.adjuster) || '').trim();
      if (!name) return false;
      return wantedAdjusters.has(name) || wantedAdjustersNorm.has(ptoNormalizePersonKey_(name));
    });
  }
  if (Array.isArray(options.statuses) && options.statuses.length) {
    const allow = new Set(requestedStatuses);
    rows = rows.filter(function(e) { return allow.has(String(e.status || '')); });
  }
  if (options.fromIso) {
    const fromIso = String(options.fromIso || '');
    rows = rows.filter(function(e) { return String(e.dateIso || '') >= fromIso; });
  }
  if (options.toIso) {
    const toIso = String(options.toIso || '');
    rows = rows.filter(function(e) { return String(e.dateIso || '') <= toIso; });
  }
  if (options.excludeHolidayBid) {
    rows = rows.filter(function(e) { return !e.isHolidayBid; });
  }
  const tookMs = ptoPerfNow_() - t0;
  ptoLogPerf_('ptoGetIncomingRequestsIndex_', {
    rows: rows.length,
    cacheMiss: !fromCache,
    adjusterScoped: isScopedByAdjuster,
    fastStatusScan: useFastStatusScan,
    tookMs: tookMs
  });
  return {
    generatedAtIso: base.generatedAtIso,
    entries: rows
  };
}

/**
 * Reads approval-related criteria from Configuration (fallback Days) sheet.
 */
function ptoGetApprovalCriteria_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const out = {
    autoApprovalDays: 12,
    srDirectorRequiredAfterDays: 25,
    noRequestsAfterIso: '',
    minimumDaysBefore: 1,
    lowCapacityThresholdFraction: 0.5,
    utilizationWatchThresholdPct: 85,
    utilizationCriticalThresholdPct: 100,
    sourceSheet: ''
  };
  try {
    const sh = getFirstExistingSheet_(workbook, ['Configuration', 'Days']);
    if (!sh || sh.getLastRow() < 1) return out;
    out.sourceSheet = sh.getName();
    const values = (typeof ptoGetSheetValuesCached_ === 'function')
      ? ptoGetSheetValuesCached_(workbook, sh.getName())
      : sh.getRange(1, 1, sh.getLastRow(), Math.max(sh.getLastColumn(), 1)).getValues();
    for (let r = 0; r < values.length; r++) {
      const keyRaw = String((values[r] && values[r][0]) || '').trim();
      if (!keyRaw) continue;
      const val = (values[r] && values[r][1]);
      const key = keyRaw.toLowerCase().replace(/[^a-z0-9]/g, '');
      if (key.includes('autoapproval')) {
        out.autoApprovalDays = Math.max(0, ptoConfigNumber_(val, out.autoApprovalDays));
        continue;
      }
      if (key.includes('srdirectorrequiredafterdays') || key.includes('seniordirectorrequiredafterdays')) {
        out.srDirectorRequiredAfterDays = Math.max(0, ptoConfigNumber_(val, out.srDirectorRequiredAfterDays));
        continue;
      }
      if (key.includes('norequestsafter') || key.includes('noautoapprovalafter')) {
        out.noRequestsAfterIso = ptoConfigDateIso_(val, out.noRequestsAfterIso);
        continue;
      }
      if (
        key.includes('minimumdaysbefore') ||
        key.includes('minimumbusinessdaysbefore') ||
        key.includes('minimumleadtime')
      ) {
        out.minimumDaysBefore = Math.max(0, ptoConfigNumber_(val, out.minimumDaysBefore));
        continue;
      }
      if (
        key.includes('lowcapacitythresholdfraction') ||
        key.includes('atrisklowcapacityfraction') ||
        key.includes('lowcapacityfraction')
      ) {
        out.lowCapacityThresholdFraction = Math.max(0, Math.min(1, ptoConfigNumber_(val, out.lowCapacityThresholdFraction)));
        continue;
      }
      if (key.includes('watchthresholdpct') || key.includes('utilizationwatchthresholdpct')) {
        out.utilizationWatchThresholdPct = Math.max(0, ptoConfigNumber_(val, out.utilizationWatchThresholdPct));
        continue;
      }
      if (key.includes('criticalthresholdpct') || key.includes('utilizationcriticalthresholdpct')) {
        out.utilizationCriticalThresholdPct = Math.max(0, ptoConfigNumber_(val, out.utilizationCriticalThresholdPct));
        continue;
      }
      
    }
  } catch (_) {}
  return out;
}

function ptoRequireRole_(allowedRoles) {
  const roles = Array.isArray(allowedRoles) ? allowedRoles.map(v => String(v || '').trim().toUpperCase()).filter(Boolean) : [];
  if (!roles.length) throw new Error('Unauthorized.');
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  const roleResult = getUserRole(email);
  ptoAssertSiteAvailable_({ email: email, roleResult: roleResult });
  const role = String((roleResult && roleResult.role) || 'UNKNOWN').toUpperCase();
  const hasAllowedMembership = roles.some(function(name) {
    return (typeof ptoHasRoleMembership_ === 'function')
      ? ptoHasRoleMembership_(roleResult, name)
      : name === role;
  });
  if (!hasAllowedMembership) {
    throw new Error('Unauthorized. Required role: ' + roles.join(', ') + '.');
  }
  return { email: email, role: role, roleResult: roleResult };
}

/**
 * Stable RPC wrapper for manager bootstrap payload.
 * Keeps Manager.html working even when deployment versions lag behind file changes.
 */
function ptoManagerGetBootstrapData() {
  if (typeof managerGetBootstrapData === 'function') {
    return managerGetBootstrapData();
  }
  if (typeof getManagerAppData === 'function') {
    return { managerData: getManagerAppData() };
  }
  if (typeof wfmGetPtoCalendarData === 'function') {
    const fallback = wfmGetPtoCalendarData() || {};
    return {
      managerData: fallback.managerData || {},
      capacities: fallback.capacities || { __norm: {} }
    };
  }
  throw new Error('Manager data service is unavailable in this deployment.');
}

/**
 * Stable RPC wrapper for manager app data payload.
 */
function ptoManagerGetAppData() {
  if (typeof getManagerAppData === 'function') {
    return getManagerAppData();
  }
  const payload = ptoManagerGetBootstrapData() || {};
  if (payload.managerData && typeof payload.managerData === 'object') return payload.managerData;
  if (payload.currentManager && typeof payload.currentManager === 'object') return payload;
  return {};
}

function ptoBuildPortalMessagePage_(message, frameMode) {
  return HtmlService.createHtmlOutput(`
    <div style="min-height:100vh; display:flex; align-items:center; justify-content:center; padding:32px; background:#f7f7fb; color:#1f2937; font-family:sans-serif; text-align:center;">
      <div style="max-width:560px; padding:32px; border:1px solid #d7deea; border-radius:20px; background:#ffffff; box-shadow:0 16px 40px rgba(15,23,42,0.08); font-size:24px; line-height:1.45; font-weight:600;">
        ${ptoEscapeHtml_(message)}
      </div>
    </div>
  `)
    .setXFrameOptionsMode(frameMode || HtmlService.XFrameOptionsMode.DEFAULT)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function ptoBuildMaintenancePage_(frameMode) {
  try {
    return HtmlService.createHtmlOutputFromFile('maintenance')
      .setTitle('Maintenance')
      .setXFrameOptionsMode(frameMode || HtmlService.XFrameOptionsMode.DEFAULT)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (_) {
    return ptoBuildPortalMessagePage_('Site is currently down for maintenance. Please check back later.', frameMode);
  }
}

function ptoIsConfigurationError_(reason) {
  const text = String(reason || '').trim();
  if (!text) return false;
  return /SPREADSHEET_ID|required|Unable to open configured spreadsheet|backing spreadsheet/i.test(text);
}

function doGet(e) {
  try {
    const forcedPortal = String((e && e.parameter && e.parameter.portal) || '').toLowerCase().trim();
    const embedMode = String((e && e.parameter && e.parameter.embed) || '') === '1';
    const frameMode = embedMode
      ? HtmlService.XFrameOptionsMode.ALLOWALL
      : HtmlService.XFrameOptionsMode.DEFAULT;
    const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
    const manualMaintenanceState = ptoGetManualMaintenanceStatus_();
    if (manualMaintenanceState.active && !ptoCanBypassManualMaintenance_(email)) {
      return ptoBuildMaintenancePage_(frameMode);
    }
    const maintenanceState = ptoGetSiteRestartStatus_({ preserveExpired: false });
    if (maintenanceState.active && !ptoCanBypassSiteMaintenance_(email)) {
      return ptoBuildMaintenancePage_(frameMode);
    }
    const roleResult = getUserRole(email);
    const role = roleResult.role;

    if (role === 'ADMIN') {
      if (forcedPortal === 'adjuster') {
        return HtmlService.createTemplateFromFile('Adjuster')
          .evaluate()
          .setTitle('Root Claims and Appraising - Adjuster')
          .setXFrameOptionsMode(frameMode)
          .addMetaTag('viewport', 'width=device-width, initial-scale=1');
      }
      if (forcedPortal === 'manager') {
        return HtmlService.createTemplateFromFile('Manager')
          .evaluate()
          .setTitle('Root Claims and Appraising - Manager')
          .setXFrameOptionsMode(frameMode)
          .addMetaTag('viewport', 'width=device-width, initial-scale=1');
      }
      if (forcedPortal === 'wfm') {
        return HtmlService.createTemplateFromFile('WFM')
          .evaluate()
          .setTitle('Root Claims and Appraising - WFM')
          .setXFrameOptionsMode(frameMode)
          .addMetaTag('viewport', 'width=device-width, initial-scale=1');
      }
      if (forcedPortal === 'hr') {
        return HtmlService.createTemplateFromFile('HRAudit')
          .evaluate()
          .setTitle('Root Claims and Appraising - HR Audit')
          .setXFrameOptionsMode(frameMode)
          .addMetaTag('viewport', 'width=device-width, initial-scale=1');
      }
      return HtmlService.createTemplateFromFile('Admin')
        .evaluate()
        .setTitle('Root Claims and Appraising - Admin')
        .setXFrameOptionsMode(frameMode)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }

    if (forcedPortal === 'adjuster' && role !== 'ADMIN') {
      const access = ptoGetAdjusterRosterAccess_(email);
      if (!access.found) return ptoBuildPortalMessagePage_(ptoAdjusterNoAccessMessage_(), frameMode);
      if (access.inactive) return ptoBuildPortalMessagePage_(ptoAdjusterInactiveMessage_(), frameMode);
      return HtmlService.createTemplateFromFile('Adjuster')
        .evaluate()
        .setTitle('Root Claims and Appraising - Adjuster')
        .setXFrameOptionsMode(frameMode)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }

    if (role === 'ADJUSTER') {
      const access = ptoGetAdjusterRosterAccess_(email);
      if (access.inactive) return ptoBuildPortalMessagePage_(ptoAdjusterInactiveMessage_(), frameMode);
      return HtmlService.createTemplateFromFile('Adjuster')
        .evaluate()
        .setTitle('Root Claims and Appraising - Adjuster')
        .setXFrameOptionsMode(frameMode)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    else if (role === 'MANAGER') {
      return HtmlService.createTemplateFromFile('Manager')
        .evaluate()
        .setTitle('Root Claims and Appraising - Manager')
        .setXFrameOptionsMode(frameMode)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    else if (role === 'WFM') {
      return HtmlService.createTemplateFromFile('WFM')
        .evaluate()
        .setTitle('Root Claims and Appraising - WFM')
        .setXFrameOptionsMode(frameMode)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    else if (role === 'HR') {
      return HtmlService.createTemplateFromFile('HRAudit')
        .evaluate()
        .setTitle('Root Claims and Appraising - HR Audit')
        .setXFrameOptionsMode(frameMode)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }

    if (String(role || '').toUpperCase() === 'UNKNOWN') {
      if (ptoIsConfigurationError_(roleResult.reason)) {
        return buildAccessDeniedPage_(email, roleResult.reason);
      }
      return ptoBuildPortalMessagePage_(ptoAdjusterNoAccessMessage_(), frameMode);
    }
    return buildAccessDeniedPage_(email, roleResult.reason || 'Your email was not found in the Admin, HR, Adjusters, Managers, or WFM lists.');
  } catch (e) {
    const email = Session.getActiveUser().getEmail() || 'unknown user';
    const errMsg = (e && e.message) ? e.message : String(e);
    console.error('doGet failed:', e);
    return buildAccessDeniedPage_(email, errMsg);
  }
  return false;
}

function buildAccessDeniedPage_(email, reason) {
  const reasonText = String(reason || 'Access could not be verified.');
  const permissionHint = /permission|access/i.test(reasonText)
    ? '<p><strong>Admin:</strong> In Deployments → Web app, set <em>Execute as</em> to the script owner, or grant access to the backing spreadsheet.</p>'
    : '';
  const configHint = /SPREADSHEET_ID|required|backing spreadsheet/i.test(reasonText)
    ? '<p><strong>Admin:</strong> In Project Settings → Script properties, set <code>SPREADSHEET_ID</code>.</p>'
    : '';
  const safeEmail = ptoEscapeHtml_(email);
  const safeReason = ptoEscapeHtml_(reasonText);

  return HtmlService.createHtmlOutput(`
    <div style="font-family:sans-serif; padding:50px; text-align:center; color:#d32f2f; background:#fff3e0;">
      <h2>Access Denied</h2>
      <p><strong>${safeEmail}</strong></p>
      <p>${safeReason}</p>
      ${permissionHint}
      ${configHint}
    </div>
  `);
}


function normalizeHeaderNameForRole_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function ptoAdjusterInactiveMessage_() {
  return 'Marked inactive. See your manager for access.';
}

function ptoAdjusterNoAccessMessage_() {
  return 'No access. See your manager if needed.';
}

function ptoFindHeaderIndex_(headers, candidates, fallbackIndex) {
  const list = Array.isArray(headers) ? headers : [];
  const normalized = list.map(normalizeHeaderNameForRole_);
  const options = Array.isArray(candidates) ? candidates : [];
  for (let i = 0; i < options.length; i++) {
    const target = normalizeHeaderNameForRole_(options[i]);
    const idx = normalized.indexOf(target);
    if (idx >= 0) return idx;
  }
  return Number.isInteger(fallbackIndex) ? fallbackIndex : -1;
}

function ptoRosterRowIsInactive_(row, statusIdx, statusHeader) {
  if (!Array.isArray(row) || statusIdx < 0) return false;
  const headerKey = normalizeHeaderNameForRole_(statusHeader);
  const raw = row[statusIdx];
  if (raw == null || raw === '') return false;
  if (typeof raw === 'boolean') return headerKey === 'active' ? raw === false : false;
  const text = String(raw || '').trim().toLowerCase();
  if (!text) return false;
  if (headerKey === 'active') return /^(false|no|n|0|off|inactive|disabled)$/.test(text);
  if (text === 'active') return false;
  return /^(inactive|disabled|terminated|former|separated)$/.test(text);
}

function ptoGetAdjusterRosterAccess_(email, options) {
  const cleanEmail = String(email || '').toLowerCase().trim();
  const opts = (options && typeof options === 'object') ? options : {};
  const ss = opts.ss || getConfiguredSpreadsheet_();
  const out = {
    found: false,
    active: false,
    inactive: false,
    row: null,
    headers: [],
    statusIdx: -1,
    statusHeader: '',
    message: ptoAdjusterNoAccessMessage_()
  };
  if (!cleanEmail) return out;

  const values = (typeof ptoGetSheetValuesCached_ === 'function')
    ? ptoGetSheetValuesCached_(ss, 'Adjusters')
    : ((function() {
        const sh = ss.getSheetByName('Adjusters');
        return sh ? sh.getDataRange().getValues() : [];
      })());
  if (!values || values.length < 2) return out;

  const headers = (values[0] || []).map(function(h) { return String(h || '').trim(); });
  const emailIdx = ptoFindHeaderIndex_(headers, ['Work Email', 'Email'], 2);
  const statusIdx = ptoFindHeaderIndex_(headers, ['Status', 'Employment Status', 'Roster Status', 'Active'], -1);
  if (emailIdx < 0) return out;

  for (let i = 1; i < values.length; i++) {
    const row = values[i] || [];
    const rowEmail = String(row[emailIdx] || '').toLowerCase().trim();
    if (!rowEmail || rowEmail !== cleanEmail) continue;
    const inactive = ptoRosterRowIsInactive_(row, statusIdx, headers[statusIdx] || '');
    out.found = true;
    out.active = !inactive;
    out.inactive = inactive;
    out.row = row;
    out.headers = headers;
    out.statusIdx = statusIdx;
    out.statusHeader = String(headers[statusIdx] || '').trim();
    out.message = inactive ? ptoAdjusterInactiveMessage_() : '';
    return out;
  }
  return out;
}

function ptoAdjusterRequireAccess_() {
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  const roleResult = getUserRole(email);
  ptoAssertSiteAvailable_({ email: email, roleResult: roleResult });
  const role = String((roleResult && roleResult.role) || 'UNKNOWN').toUpperCase();
  if (role === 'ADMIN') return { email: email, role: role, roleResult: roleResult };
  if (role !== 'ADJUSTER') throw new Error(ptoAdjusterNoAccessMessage_());
  const access = ptoGetAdjusterRosterAccess_(email);
  if (!access.found) throw new Error(ptoAdjusterNoAccessMessage_());
  if (access.inactive) throw new Error(ptoAdjusterInactiveMessage_());
  return { email: email, role: role, roleResult: roleResult, access: access };
}

function ptoGetRoleMemberships_(roleResult) {
  const out = {
    ADMIN: false,
    HR: false,
    ADJUSTER: false,
    MANAGER: false,
    WFM: false
  };
  const source = (roleResult && typeof roleResult === 'object' && roleResult.memberships && typeof roleResult.memberships === 'object')
    ? roleResult.memberships
    : null;
  if (source) {
    Object.keys(out).forEach(function(key) {
      out[key] = !!source[key];
    });
  }
  const primaryRole = String((roleResult && roleResult.role) || '').toUpperCase().trim();
  if (Object.prototype.hasOwnProperty.call(out, primaryRole)) out[primaryRole] = true;
  return out;
}

function ptoHasRoleMembership_(roleResult, roleName) {
  const target = String(roleName || '').toUpperCase().trim();
  if (!target) return false;
  const memberships = ptoGetRoleMemberships_(roleResult);
  return !!memberships[target];
}

function emailExistsInSheet_(sheet, email, candidates, fallbackIndex) {
  if (!sheet || sheet.getLastRow() < 2) return false;
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const values = ptoGetSheetValuesCached_(sheet.getParent(), sheet.getName());
  if (!values || !values.length) return false;
  const headers = (values[0] || []).slice(0, lastCol).map(h => String(h || '').trim());
  const normalized = headers.map(normalizeHeaderNameForRole_);
  const candidateIndexes = [];

  for (let i = 0; i < candidates.length; i++) {
    const target = normalizeHeaderNameForRole_(candidates[i]);
    const hit = normalized.indexOf(target);
    if (hit >= 0) candidateIndexes.push(hit);
  }

  for (let i = 0; i < normalized.length; i++) {
    if (normalized[i].includes('email')) candidateIndexes.push(i);
  }

  if (Number.isInteger(fallbackIndex) && fallbackIndex >= 0) {
    candidateIndexes.push(fallbackIndex);
  }

  const cleanEmail = String(email || '').toLowerCase().trim();
  const uniqueIndexes = [...new Set(candidateIndexes)].filter(i => i >= 0 && i < headers.length);

  if (!cleanEmail) return false;
  if (uniqueIndexes.length === 0) return false;

  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    for (let i = 0; i < uniqueIndexes.length; i++) {
      const colIdx = uniqueIndexes[i];
      const rowEmail = String(row[colIdx] || '').toLowerCase().trim();
      if (rowEmail && rowEmail === cleanEmail) return true;
    }
  }
  return false;
}

function getFirstExistingSheet_(ss, names) {
  for (let i = 0; i < names.length; i++) {
    const sheet = ss.getSheetByName(names[i]);
    if (sheet) return sheet;
  }
  return null;
}

/**
 * Checks which sheet the email exists on.
 */
function getUserRole(email) {
  if (!email) return { role: 'UNKNOWN', reason: 'No active user email available.' };

  const cleanEmail = email.toLowerCase().trim();
  const memo = ptoExecMemo_();
  if (memo.userRoleByEmail[cleanEmail]) return memo.userRoleByEmail[cleanEmail];
  const cacheKey = (typeof ptoBuildVersionedCacheKey_ === 'function')
    ? ptoBuildVersionedCacheKey_('user_role:' + cleanEmail)
    : '';
  if (cacheKey) {
    try {
      const hit = CacheService.getScriptCache().get(cacheKey);
      if (hit) {
        const parsed = JSON.parse(hit);
        if (parsed && typeof parsed === 'object' && parsed.role) {
          memo.userRoleByEmail[cleanEmail] = parsed;
          return parsed;
        }
      }
    } catch (_) {}
  }
  let ss;
  try {
    ss = getConfiguredSpreadsheet_();
  } catch (e) {
    const out = {
      role: 'UNKNOWN',
      reason: 'Unable to open the backing spreadsheet. Please verify web app deployment access. ' + ((e && e.message) ? e.message : String(e))
    };
    memo.userRoleByEmail[cleanEmail] = out;
    return out;
  }

  const errors = [];
  const memberships = {
    ADMIN: false,
    HR: false,
    ADJUSTER: false,
    MANAGER: false,
    WFM: false
  };

  // 0. CHECK ADMIN SHEET (FIRST, SHORT-CIRCUIT)
  let adminReadFailed = false;
  try {
    const adminSheet = getFirstExistingSheet_(ss, ['Admin', 'Admins']);
    memberships.ADMIN = emailExistsInSheet_(adminSheet, cleanEmail, ['Email', 'Work Email'], 1);
  } catch (e) {
    adminReadFailed = true;
    errors.push('Could not read Admin sheet.');
    console.error('getUserRole Admin read failed:', e);
  }

  // 1. CHECK HR SHEET
  try {
    const hrSheet = getFirstExistingSheet_(ss, ['HR', 'Human Resources']);
    memberships.HR = emailExistsInSheet_(hrSheet, cleanEmail, ['Email', 'Work Email'], 1);
  } catch (e) {
    errors.push('Could not read HR sheet.');
    console.error('getUserRole HR read failed:', e);
  }

  // 2. CHECK ADJUSTERS SHEET
  try {
    const adjSheet = ss.getSheetByName('Adjusters');
    memberships.ADJUSTER = emailExistsInSheet_(adjSheet, cleanEmail, ['Work Email', 'Email'], 2);
  } catch (e) {
    errors.push('Could not read Adjusters sheet.');
    console.error('getUserRole Adjusters read failed:', e);
  }

  // 3. CHECK MANAGERS SHEET
  try {
    const mgrSheet = ss.getSheetByName('Managers');
    memberships.MANAGER = emailExistsInSheet_(mgrSheet, cleanEmail, ['Email', 'Work Email'], 4);
  } catch (e) {
    errors.push('Could not read Managers sheet.');
    console.error('getUserRole Managers read failed:', e);
  }

  // 4. CHECK WFM SHEETS
  try {
    const wfmSheet = getFirstExistingSheet_(ss, ['WFM', 'Workforce Management', 'Workforce']);
    memberships.WFM = emailExistsInSheet_(wfmSheet, cleanEmail, ['Email', 'Work Email'], 1);
  } catch (e) {
    errors.push('Could not read WFM sheet.');
    console.error('getUserRole WFM read failed:', e);
  }

  let primaryRole = 'UNKNOWN';
  if (memberships.ADMIN) primaryRole = 'ADMIN';
  else if (memberships.HR) primaryRole = 'HR';
  else if (memberships.WFM) primaryRole = 'WFM';
  else if (memberships.MANAGER) primaryRole = 'MANAGER';
  else if (memberships.ADJUSTER) primaryRole = 'ADJUSTER';

  let out = {
    role: primaryRole,
    memberships: memberships
  };
  if (primaryRole === 'UNKNOWN') {
    out.reason = errors.length > 0
      ? errors.join(' ')
      : 'Your email was not found in the Admin, HR, Adjusters, Managers, or WFM sheets.';
  } else if (adminReadFailed && primaryRole !== 'ADMIN' && errors.length > 0) {
    out.warning = errors.join(' ');
  }

  memo.userRoleByEmail[cleanEmail] = out;
  if (cacheKey) {
    try { CacheService.getScriptCache().put(cacheKey, JSON.stringify(out), 120); } catch (_) {}
  }
  return out;
}

function unmergeColumnsAandB() {
  // The spreadsheet ID extracted from your URL
  const spreadsheetId = '1Xzy_F3oQfIa3pFzhAObVsX5XKgSo9mRGExUGqFTaj_E';
  const sheetName = 'Incoming Requests';
  
  // Open the spreadsheet and get the specific sheet
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    Logger.log('Error: A sheet named "' + sheetName + '" could not be found.');
    return;
  }
  
  // Get all merged ranges present in the sheet
  const mergedRanges = sheet.getDataRange().getMergedRanges();
  
  // Keep track of how many ranges are unmerged for the log
  let unmergedCount = 0;
  
  // Loop through all merged ranges
  for (let i = 0; i < mergedRanges.length; i++) {
    const range = mergedRanges[i];
    
    // Check if the merged range starts exactly at Column A (index 1) 
    // and ends exactly at Column B (index 2)
    if (range.getColumn() === 1 && range.getLastColumn() === 2) {
      // Unmerge the cells
      range.breakApart();
      unmergedCount++;
    }
  }
  
  Logger.log('Successfully unmerged ' + unmergedCount + ' range(s) spanning only columns A and B.');
}

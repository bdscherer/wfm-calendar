/* Admin portal helpers */

function adminNormalizeHeader_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function adminFindHeaderIndex_(headers, candidates, fallback) {
  const norm = (headers || []).map(adminNormalizeHeader_);
  for (let i = 0; i < candidates.length; i++) {
    const token = adminNormalizeHeader_(candidates[i]);
    const idx = norm.indexOf(token);
    if (idx >= 0) return idx;
  }
  return typeof fallback === 'number' ? fallback : -1;
}

function adminReadSheetValues_(ss, sheetName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  if (typeof ptoGetSheetValuesCached_ === 'function') {
    return ptoGetSheetValuesCached_(workbook, sheetName);
  }
  const sh = workbook.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getDataRange().getValues();
}

function adminDirectoryCacheKey_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  if (typeof ptoBuildVersionedCacheKey_ === 'function') {
    return ptoBuildVersionedCacheKey_('admin_directory_v1:' + workbook.getId());
  }
  return '';
}

function adminReadCachedObject_(cacheKey) {
  const key = String(cacheKey || '').trim();
  if (!key) return null;
  try {
    const directHit = CacheService.getScriptCache().get(key);
    const chunkHit = (typeof ptoCacheGetLarge_ === 'function')
      ? ptoCacheGetLarge_(CacheService.getScriptCache(), key)
      : '';
    const hit = directHit || chunkHit;
    if (!hit) return null;
    const parsed = JSON.parse(String(hit || ''));
    return (parsed && typeof parsed === 'object') ? parsed : null;
  } catch (_) {
    return null;
  }
}

function adminWriteCachedObject_(cacheKey, payload, ttlSeconds) {
  const key = String(cacheKey || '').trim();
  if (!key || !payload || typeof payload !== 'object') return;
  try {
    const raw = JSON.stringify(payload);
    try { CacheService.getScriptCache().put(key, raw, Number(ttlSeconds || 300)); } catch (_) {}
    if (typeof ptoCachePutLarge_ === 'function') {
      try { ptoCachePutLarge_(CacheService.getScriptCache(), key, raw, Number(ttlSeconds || 300)); } catch (_) {}
    }
  } catch (_) {}
}

function adminGetAppUrl_() {
  try {
    if (ScriptApp && typeof ScriptApp.getService === 'function') {
      const service = ScriptApp.getService();
      if (service && typeof service.getUrl === 'function') {
        return String(service.getUrl() || '');
      }
    }
  } catch (_) {}
  return '';
}

function adminGetCurrentRecord_(ss, email) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sheet = getFirstExistingSheet_(workbook, ['Admin', 'Admins']);
  const cleanEmail = String(email || '').toLowerCase().trim();
  if (!sheet || sheet.getLastRow() < 2) return null;
  const values = adminReadSheetValues_(workbook, sheet.getName());
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const iName = adminFindHeaderIndex_(headers, ['Name', 'Admin Name', 'User'], 0);
  const iEmail = adminFindHeaderIndex_(headers, ['Email', 'Work Email'], 1);
  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const rowEmail = String(row[iEmail] || '').toLowerCase().trim();
    if (!rowEmail || rowEmail !== cleanEmail) continue;
    return {
      name: String(row[iName] || '').trim(),
      email: rowEmail
    };
  }
  return null;
}

function adminGetAdjusterContext_() {
  const props = PropertiesService.getUserProperties();
  return String(props.getProperty('ADMIN_PROXY_ADJUSTER') || '').trim();
}

function adminGetManagerContext_() {
  const props = PropertiesService.getUserProperties();
  return String(props.getProperty('ADMIN_PROXY_MANAGER') || '').trim();
}

function adminSetAdjusterContext(adjusterName) {
  const email = Session.getActiveUser().getEmail();
  const role = getUserRole(email).role;
  if (role !== 'ADMIN') throw new Error('Admin access required.');
  const name = String(adjusterName || '').trim();
  if (!name) throw new Error('Adjuster name is required.');

  const ss = getConfiguredSpreadsheet_();
  const sh = ss.getSheetByName('Adjusters');
  if (!sh || sh.getLastRow() < 2) throw new Error('Adjusters sheet not found.');
  const values = adminReadSheetValues_(ss, 'Adjusters');
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const iAdj = adminFindHeaderIndex_(headers, ['Adjuster', 'Employee', 'Name'], 0);
  const normalize = (typeof ptoNormalizePersonKey_ === 'function')
    ? ptoNormalizePersonKey_
    : function(value) {
        return String(value || '').toLowerCase().normalize('NFKC').replace(/[^a-z0-9]+/g, '').trim();
      };
  const wanted = normalize(name);
  const match = values.slice(1).find(row => normalize(String((row && row[iAdj]) || '').trim()) === wanted);
  const canonicalName = String((match && match[iAdj]) || '').trim();
  if (!canonicalName) throw new Error('Adjuster not found.');

  PropertiesService.getUserProperties().setProperty('ADMIN_PROXY_ADJUSTER', canonicalName);
  return { ok: true, adjuster: canonicalName };
}

function adminSetManagerContext(managerName) {
  const email = Session.getActiveUser().getEmail();
  const role = getUserRole(email).role;
  if (role !== 'ADMIN') throw new Error('Admin access required.');
  const name = String(managerName || '').trim();
  if (!name) throw new Error('Manager name is required.');

  const ss = getConfiguredSpreadsheet_();
  const sh = ss.getSheetByName('Managers');
  if (!sh || sh.getLastRow() < 2) throw new Error('Managers sheet not found.');
  const values = adminReadSheetValues_(ss, 'Managers');
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const iMgr = adminFindHeaderIndex_(headers, ['Manager Name', 'Manager', 'Name'], 0);
  const found = values.slice(1).some(row => String((row && row[iMgr]) || '').trim() === name);
  if (!found) throw new Error('Manager not found.');

  PropertiesService.getUserProperties().setProperty('ADMIN_PROXY_MANAGER', name);
  return { ok: true, manager: name };
}

function adminGetSheetLink_(ss, candidates) {
  const sh = getFirstExistingSheet_(ss, candidates || []);
  if (!sh) return null;
  return {
    name: sh.getName(),
    gid: String(sh.getSheetId()),
    url: String(ss.getUrl() || '').split('#')[0] + '#gid=' + String(sh.getSheetId())
  };
}

function adminBuildConfigLinks_(ss) {
  return {
    bucketCapacity: adminGetSheetLink_(ss, ['Bucket Capacity', 'BucketCapacity']),
    holidays: adminGetSheetLink_(ss, ['Holidays']),
    occurrences: adminGetSheetLink_(ss, ['Occurrences', 'Occurrence Types']),
    occurrenceCounts: adminGetSheetLink_(ss, ['Occurrence Counts']),
    approvalCriteria: adminGetSheetLink_(ss, ['Configuration']),
    callOffTypes: adminGetSheetLink_(ss, ['Call Off Types']),
    timeOffTypes: adminGetSheetLink_(ss, ['Time Off Types']),
    leaveTypes: adminGetSheetLink_(ss, ['Time Off Types']),
    adjusterLeaveRules: adminGetSheetLink_(ss, ['Adjuster Leave Rules', 'AdjusterLeaveRules']),
    availabilityCountingRules: adminGetSheetLink_(ss, ['Availability Counting Rules', 'AvailabilityCountingRules'])
  };
}

function adminRequireAdmin_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const email = Session.getActiveUser().getEmail();
  const roleResult = getUserRole(email);
  const role = roleResult.role;
  if (role !== 'ADMIN') throw new Error('Admin access required.');
  if (typeof ptoAssertSiteAvailable_ === 'function') {
    ptoAssertSiteAvailable_({
      email: email,
      roleResult: roleResult,
      allowAdmin: !!opts.allowDuringMaintenance,
      allowSystem: !!opts.allowDuringMaintenance
    });
  }
  return String(email || '').toLowerCase().trim();
}

function adminGetSiteRestartStatus() {
  adminRequireAdmin_({ allowDuringMaintenance: true });
  return (typeof ptoGetSiteRestartStatus_ === 'function')
    ? ptoGetSiteRestartStatus_({ preserveExpired: false })
    : { active: false, phase: 'idle', message: '' };
}

function adminStartSiteRestart() {
  const email = adminRequireAdmin_({ allowDuringMaintenance: true });
  return (typeof ptoBeginSiteRestart_ === 'function')
    ? ptoBeginSiteRestart_({ requestedByEmail: email })
    : { active: false, phase: 'idle', message: '' };
}

function adminEndSiteRestart() {
  adminRequireAdmin_({ allowDuringMaintenance: true });
  if (typeof ptoSetMaintenanceMode === 'function') {
    ptoSetMaintenanceMode(false);
  }
  if (typeof ptoClearSiteRestartState_ === 'function') {
    ptoClearSiteRestartState_();
  }
  return (typeof ptoGetSiteRestartStatus_ === 'function')
    ? ptoGetSiteRestartStatus_({ preserveExpired: false })
    : { active: false, phase: 'idle', message: '' };
}

function adminConfigSections_() {
  return {
    bucketCapacity: { key: 'bucketCapacity', title: 'Bucket Capacity', candidates: ['Bucket Capacity', 'BucketCapacity'] },
    holidays: { key: 'holidays', title: 'Holidays', candidates: ['Holidays'] },
    occurrences: { key: 'occurrences', title: 'Occurrence Catalog', candidates: ['Occurrences', 'Occurrence Types'] },
    occurrenceCounts: { key: 'occurrenceCounts', title: 'Occurrence Thresholds', candidates: ['Occurrence Counts'] },
    approvalCriteria: {
      key: 'approvalCriteria',
      title: 'Approval Criteria',
      candidates: ['Configuration'],
      mode: 'keyValueNoHeader',
      width: 2,
      headers: ['Setting', 'Value']
    },
    callOffTypes: { key: 'callOffTypes', title: 'Call-Off Reasons', candidates: ['Call Off Types'] },
    timeOffTypes: {
      key: 'timeOffTypes',
      title: 'Time-Off Catalog',
      candidates: ['Time Off Types'],
      mode: 'singleColumn',
      width: 1,
      headers: ['Type']
    },
    leaveTypes: {
      key: 'leaveTypes',
      title: 'Leave Subtypes',
      candidates: ['Time Off Types'],
      mode: 'singleColumn',
      width: 1,
      headers: ['Leave Type']
    },
    adjusterLeaveRules: {
      key: 'adjusterLeaveRules',
      title: 'Adjuster Request Ability',
      candidates: ['Adjuster Leave Rules', 'AdjusterLeaveRules'],
      headers: (typeof ptoAdjusterLeaveRulesDefaultHeaders_ === 'function')
        ? ptoAdjusterLeaveRulesDefaultHeaders_()
        : ['Scope', 'Scope Value', 'Leave Type', 'Auto Approve'],
      autoCreate: true
    },
    availabilityCountingRules: {
      key: 'availabilityCountingRules',
      title: 'Availability Impact Rules',
      candidates: ['Availability Counting Rules', 'AvailabilityCountingRules'],
      headers: (typeof ptoAvailabilityRulesDefaultHeaders_ === 'function')
        ? ptoAvailabilityRulesDefaultHeaders_()
        : ['Scope', 'Scope Value', 'Type', 'Subtype', 'Count Against Availability', 'Count Against PTO'],
      autoCreate: true
    }
  };
}

function adminResolveConfigSection_(ss, sectionKey) {
  const key = String(sectionKey || '').trim();
  const map = adminConfigSections_();
  const meta = map[key];
  if (!meta) throw new Error('Unknown configuration section.');
  let sh = getFirstExistingSheet_(ss, meta.candidates || []);
  if (!sh && meta.autoCreate) {
    const primaryName = String((meta.candidates && meta.candidates[0]) || meta.title || '').trim();
    if (!primaryName) throw new Error(meta.title + ' sheet not found.');
    const headers = Array.isArray(meta.headers) ? meta.headers.slice() : [];
    if (typeof ptoEnsureSheetWithHeaders_ === 'function') {
      sh = ptoEnsureSheetWithHeaders_(primaryName, headers);
    } else {
      sh = ss.getSheetByName(primaryName) || ss.insertSheet(primaryName);
      if (headers.length) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }
  if (sh && meta.autoCreate && Array.isArray(meta.headers) && meta.headers.length) {
    const headers = meta.headers.slice();
    const width = headers.length;
    const existing = sh.getLastRow() >= 1
      ? sh.getRange(1, 1, 1, Math.max(width, sh.getLastColumn())).getValues()[0]
      : [];
    const rowIsBlank = !existing.some(function(v) { return String(v == null ? '' : v).trim() !== ''; });
    if (sh.getLastRow() < 1 || rowIsBlank) {
      sh.getRange(1, 1, 1, width).setValues([headers]);
    } else {
      let changed = false;
      const next = existing.slice(0, width);
      while (next.length < width) next.push('');
      for (let i = 0; i < headers.length; i++) {
        if (String(next[i] == null ? '' : next[i]).trim() !== '') continue;
        next[i] = headers[i];
        changed = true;
      }
      if (changed) sh.getRange(1, 1, 1, width).setValues([next]);
    }
  }
  if (!sh) throw new Error(meta.title + ' sheet not found.');
  return {
    key: key,
    title: meta.title,
    mode: String(meta.mode || ''),
    width: Number(meta.width || 0),
    headers: Array.isArray(meta.headers) ? meta.headers.slice() : [],
    sheet: sh
  };
}

function adminCellDisplayValue_(value) {
  if (value instanceof Date && !isNaN(value)) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  if (value == null) return '';
  return String(value);
}

function adminEnsureApprovalCriteriaRows_(rows) {
  return adminNormalizeApprovalCriteriaRows_(rows);
}

function adminApprovalCriteriaSpecs_() {
  return [
    { label: 'Sr. Director Required After Days', defaultValue: '25' },
    { label: 'Auto Approval Days', defaultValue: '12' },
    { label: 'No Requests After', defaultValue: '' },
    { label: 'Minimum Days Before', defaultValue: '1' },
    { label: 'Low Capacity Threshold (Fraction)', defaultValue: '0.5' }
  ];
}

function adminNormalizeApprovalCriteriaLabel_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function adminCanonicalApprovalCriteriaLabel_(value) {
  const normalized = adminNormalizeApprovalCriteriaLabel_(value);
  const specs = adminApprovalCriteriaSpecs_();
  for (let i = 0; i < specs.length; i++) {
    if (adminNormalizeApprovalCriteriaLabel_(specs[i].label) === normalized) return specs[i].label;
  }
  return '';
}

function adminApprovalCriteriaLooksLikeDate_(value) {
  if (value instanceof Date && !isNaN(value)) return true;
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return false;
  return /^\d{4}-\d{2}-\d{2}$/.test(raw) || /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(raw);
}

function adminNormalizeApprovalCriteriaValue_(label, value) {
  const canonicalLabel = adminCanonicalApprovalCriteriaLabel_(label);
  const specs = adminApprovalCriteriaSpecs_();
  let spec = null;
  for (let i = 0; i < specs.length; i++) {
    if (specs[i].label === canonicalLabel) {
      spec = specs[i];
      break;
    }
  }
  if (!spec) return String(value == null ? '' : value);
  if (spec.label === 'No Requests After' && value instanceof Date && !isNaN(value)) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return '';
  if (spec.label === 'No Requests After') {
    if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) return raw;
    const parsed = new Date(raw);
    if (!isNaN(parsed)) return Utilities.formatDate(parsed, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    return raw;
  }
  if (spec.label === 'Minimum Days Before' || spec.label === 'Sr. Director Required After Days' || spec.label === 'Auto Approval Days') {
    if (adminApprovalCriteriaLooksLikeDate_(value)) return String(spec.defaultValue || '');
    const num = Number(raw);
    return Number.isFinite(num) ? String(Math.trunc(num)) : String(spec.defaultValue || '');
  }
  if (spec.label === 'Low Capacity Threshold (Fraction)') {
    if (adminApprovalCriteriaLooksLikeDate_(value)) return String(spec.defaultValue || '');
    const num = Number(raw);
    if (!Number.isFinite(num)) return String(spec.defaultValue || '');
    const rounded = Math.round(num * 1000000) / 1000000;
    return Number.isInteger(rounded) ? String(rounded) : String(rounded);
  }
  return raw;
}

function adminNormalizeApprovalCriteriaRows_(rows) {
  const list = Array.isArray(rows) ? rows : [];
  const specs = adminApprovalCriteriaSpecs_();
  const valuesByKey = Object.create(null);
  list.forEach(function(row) {
    const cells = Array.isArray(row) ? row : ['', ''];
    const label = adminCanonicalApprovalCriteriaLabel_(cells[0]);
    if (!label) return;
    valuesByKey[label] = adminNormalizeApprovalCriteriaValue_(label, cells[1]);
  });
  return specs.map(function(spec) {
    const value = Object.prototype.hasOwnProperty.call(valuesByKey, spec.label)
      ? valuesByKey[spec.label]
      : spec.defaultValue;
    return [spec.label, value];
  });
}

function adminTrimTrailingEmptyColumns_(arr) {
  let end = Array.isArray(arr) ? arr.length : 0;
  while (end > 0) {
    const v = String((arr[end - 1] == null ? '' : arr[end - 1])).trim();
    if (v) break;
    end--;
  }
  return Math.max(end, 1);
}

function adminUniqueSortedStrings_(list) {
  const seen = new Set();
  const out = [];
  (Array.isArray(list) ? list : []).forEach(function(v) {
    const clean = String(v || '').trim();
    const key = clean.toLowerCase();
    if (!clean || seen.has(key)) return;
    seen.add(key);
    out.push(clean);
  });
  out.sort(function(a, b) { return a.localeCompare(b); });
  return out;
}

function adminGetDirectoryData_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const cacheKey = adminDirectoryCacheKey_(workbook);
  const memo = (typeof ptoExecMemo_ === 'function') ? ptoExecMemo_() : null;
  if (memo && !memo.adminDirectoryByVersion) memo.adminDirectoryByVersion = Object.create(null);
  if (memo && cacheKey && memo.adminDirectoryByVersion[cacheKey]) {
    return memo.adminDirectoryByVersion[cacheKey];
  }
  if (cacheKey) {
    const cached = adminReadCachedObject_(cacheKey);
    if (cached && Array.isArray(cached.adjusters) && Array.isArray(cached.managers)) {
      if (memo) memo.adminDirectoryByVersion[cacheKey] = cached;
      return cached;
    }
  }

  const managers = [];
  const mgrSh = workbook.getSheetByName('Managers');
  if (mgrSh && mgrSh.getLastRow() > 1) {
    const values = adminReadSheetValues_(workbook, 'Managers');
    const headers = (values[0] || []).map(function(h) { return String(h || '').trim(); });
    const iMgr = adminFindHeaderIndex_(headers, ['Manager Name', 'Manager', 'Name'], 0);
    values.slice(1).forEach(function(row) {
      const name = String((row && row[iMgr]) || '').trim();
      if (name) managers.push(name);
    });
  }

  const adjusters = [];
  const adjSh = workbook.getSheetByName('Adjusters');
  if (adjSh && adjSh.getLastRow() > 1) {
    const values = adminReadSheetValues_(workbook, 'Adjusters');
    const headers = (values[0] || []).map(function(h) { return String(h || '').trim(); });
    const iAdj = adminFindHeaderIndex_(headers, ['Adjuster', 'Employee', 'Name'], 0);
    values.slice(1).forEach(function(row) {
      const name = String((row && row[iAdj]) || '').trim();
      if (name) adjusters.push(name);
    });
  }

  adjusters.sort(function(a, b) { return a.localeCompare(b); });
  const out = {
    managers: adminUniqueSortedStrings_(managers),
    adjusters: adjusters,
    adjusterTotal: adjusters.length,
    appUrl: adminGetAppUrl_(),
    configLinks: adminBuildConfigLinks_(workbook)
  };
  if (memo && cacheKey) memo.adminDirectoryByVersion[cacheKey] = out;
  if (cacheKey) adminWriteCachedObject_(cacheKey, out, 300);
  return out;
}

function adminReadTimeOffTypeMap_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const out = Object.create(null);
  const sh = workbook.getSheetByName('Time Off Types');
  if (!sh || sh.getLastRow() < 2) return out;
  const values = adminReadSheetValues_(workbook, sh.getName());
  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const type = String(row[0] || '').trim();
    if (!type) continue;
    const subtypeSet = new Set(out[type] || []);
    for (let c = 1; c < row.length; c++) {
      const subtype = String(row[c] || '').trim();
      if (subtype) subtypeSet.add(subtype);
    }
    out[type] = Array.from(subtypeSet);
  }
  Object.keys(out).forEach(function(type) {
    out[type] = adminUniqueSortedStrings_(out[type]);
  });
  return out;
}

function adminReadCallOffTypeList_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sh = workbook.getSheetByName('Call Off Types');
  if (!sh || sh.getLastRow() < 1) return [];
  const values = adminReadSheetValues_(workbook, sh.getName());
  const raw = [];
  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    for (let c = 0; c < row.length; c++) {
      const token = String(row[c] || '').trim();
      if (!token) continue;
      const norm = adminNormalizeHeader_(token);
      if (norm === 'type' || norm === 'callofftype' || norm === 'callofftypes' || norm === 'reason') continue;
      raw.push(token);
    }
  }
  return adminUniqueSortedStrings_(raw);
}

function adminSplitTypeSubtype_(rawType) {
  const text = String(rawType || '').trim();
  if (!text) return { type: '', subtype: '' };
  const parts = text.split(/\s+-\s+/);
  if (parts.length < 2) return { type: text, subtype: '' };
  return {
    type: String(parts.shift() || '').trim(),
    subtype: String(parts.join(' - ') || '').trim()
  };
}

function adminNormalizeAdjusterRequestAbilityType_(rawType, options) {
  const opts = (options && typeof options === 'object') ? options : {};
  let text = String(rawType || '').trim();
  if (!text) return '';
  if (typeof ptoStripRequestPartialDaySuffix_ === 'function') {
    text = ptoStripRequestPartialDaySuffix_(text) || text;
  }
  if (!text) return '';
  if (typeof ptoCoerceAvailabilityType_ === 'function') {
    text = ptoCoerceAvailabilityType_(text, {
      callOffTypeSet: (opts.callOffTypeSet instanceof Set) ? opts.callOffTypeSet : null
    });
  }
  const split = (typeof ptoSplitTypeSubtype_ === 'function')
    ? ptoSplitTypeSubtype_(text, '')
    : adminSplitTypeSubtype_(text);
  const baseType = String(split.type || text).trim();
  const subtype = String(split.subtype || '').trim();
  if (!baseType || /^pto$/i.test(baseType)) return '';
  return subtype ? (baseType + ' - ' + subtype) : baseType;
}

function adminReadAdjusterRequestAbilityTypes_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const timeOffTypeMap = adminReadTimeOffTypeMap_(workbook);
  const callOffTypes = adminReadCallOffTypeList_(workbook);
  const occurrenceValues = adminReadSheetValues_(workbook, 'Occurrences');
  const callOffTypeSet = (typeof ptoGetCallOffTypeSet_ === 'function')
    ? ptoGetCallOffTypeSet_(workbook)
    : null;
  const rawTypes = [];

  const pushType = function(rawType) {
    const clean = adminNormalizeAdjusterRequestAbilityType_(rawType, { callOffTypeSet: callOffTypeSet });
    if (clean) rawTypes.push(clean);
  };

  Object.keys(timeOffTypeMap).forEach(function(type) {
    const cleanType = String(type || '').trim();
    if (!cleanType) return;
    const subtypes = adminUniqueSortedStrings_(timeOffTypeMap[type] || []);
    if (!subtypes.length) {
      pushType(cleanType);
      return;
    }
    subtypes.forEach(function(subtype) {
      pushType(cleanType + ' - ' + String(subtype || '').trim());
    });
  });

  callOffTypes.forEach(function(subtype) {
    pushType('Call Offs - ' + String(subtype || '').trim());
  });

  for (let r = 1; r < occurrenceValues.length; r++) {
    const row = occurrenceValues[r] || [];
    const type = String(row[0] || '').trim();
    if (!type) continue;
    const subtypes = [];
    for (let c = 1; c < row.length; c++) {
      const subtype = String(row[c] || '').trim();
      if (subtype) subtypes.push(subtype);
    }
    if (!subtypes.length) {
      pushType(type);
      continue;
    }
    adminUniqueSortedStrings_(subtypes).forEach(function(subtype) {
      pushType(type + ' - ' + subtype);
    });
  }

  if (typeof ptoGetIncomingRequestsIndex_ === 'function') {
    const incomingIndex = ptoGetIncomingRequestsIndex_({ includeRawCell: false, excludeHolidayBid: true });
    ((incomingIndex && incomingIndex.entries) || []).forEach(function(entry) {
      pushType(entry && entry.type);
    });
  }

  return adminUniqueSortedStrings_(rawTypes);
}

function adminReadBucketDepartmentOptions_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const buckets = (typeof wfmGetBucketOptionList_ === 'function')
    ? (wfmGetBucketOptionList_(workbook) || []).map(function(bucket) { return String(bucket || '').trim(); }).filter(Boolean)
    : [];
  const departments = [];

  const mgrSh = workbook.getSheetByName('Managers');
  if (mgrSh && mgrSh.getLastRow() >= 2) {
    const values = adminReadSheetValues_(workbook, mgrSh.getName());
    const headers = (values[0] || []).map(function(h) { return String(h || '').trim(); });
    const iBucket = adminFindHeaderIndex_(headers, ['Bucket', 'Team', 'Bucket/Team'], 3);
    const iDept = adminFindHeaderIndex_(headers, ['Department', 'Dept'], 2);
    for (let r = 1; r < values.length; r++) {
      const row = values[r] || [];
      const bucket = String((iBucket >= 0 ? row[iBucket] : '') || '').trim();
      const dept = String((iDept >= 0 ? row[iDept] : '') || '').trim();
      if (bucket) buckets.push(bucket);
      if (dept) departments.push(dept);
    }
  }

  const adjSh = workbook.getSheetByName('Adjusters');
  if (adjSh && adjSh.getLastRow() >= 2) {
    const values = adminReadSheetValues_(workbook, adjSh.getName());
    const headers = (values[0] || []).map(function(h) { return String(h || '').trim(); });
    const iDept = adminFindHeaderIndex_(headers, ['Department', 'Dept'], -1);
    if (iDept >= 0) {
      for (let r = 1; r < values.length; r++) {
        const row = values[r] || [];
        const dept = String(row[iDept] || '').trim();
        if (dept) departments.push(dept);
      }
    }
  }

  return {
    buckets: adminUniqueSortedStrings_(buckets),
    departments: adminUniqueSortedStrings_(departments)
  };
}

function adminBuildAvailabilityCountingEditorOptions_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const scopeData = adminReadBucketDepartmentOptions_(workbook);
  const timeOffTypeMap = adminReadTimeOffTypeMap_(workbook);
  const callOffTypes = adminReadCallOffTypeList_(workbook);

  const typeSet = new Set(['*', 'PTO', 'Call Offs', 'Leave']);
  Object.keys(timeOffTypeMap).forEach(function(type) {
    const clean = String(type || '').trim();
    if (clean) typeSet.add(clean);
  });

  const subtypesByType = Object.create(null);
  Object.keys(timeOffTypeMap).forEach(function(type) {
    subtypesByType[type] = adminUniqueSortedStrings_(timeOffTypeMap[type] || []);
  });
  subtypesByType['Call Offs'] = adminUniqueSortedStrings_((subtypesByType['Call Offs'] || []).concat(callOffTypes));
  subtypesByType['Leave'] = adminUniqueSortedStrings_(subtypesByType['Leave'] || []);
  subtypesByType['*'] = ['*'];

  return {
    scopes: ['ALL', 'DEPARTMENT', 'BUCKET'],
    countValues: ['TRUE', 'FALSE'],
    countPtoValues: ['TRUE', 'FALSE'],
    buckets: scopeData.buckets,
    departments: scopeData.departments,
    types: adminUniqueSortedStrings_(Array.from(typeSet)),
    subtypesByType: subtypesByType
  };
}

function adminBuildAdjusterLeaveRulesEditorOptions_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const scopeData = adminReadBucketDepartmentOptions_(workbook);
  const requestTypeChoices = adminReadAdjusterRequestAbilityTypes_(workbook);
  return {
    scopes: ['DEPARTMENT', 'BUCKET'],
    autoApproveValues: ['TRUE', 'FALSE'],
    buckets: scopeData.buckets,
    departments: scopeData.departments,
    leaveTypes: requestTypeChoices
  };
}

function adminBuildOccurrenceEditorOptions_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const timeOffTypeMap = adminReadTimeOffTypeMap_(workbook);
  const callOffTypes = adminReadCallOffTypeList_(workbook);
  const occurrenceValues = adminReadSheetValues_(workbook, 'Occurrences');

  const typeSet = new Set();
  const subtypesByType = Object.create(null);

  const ensureType = function(type) {
    const clean = String(type || '').trim();
    if (!clean) return '';
    typeSet.add(clean);
    if (!Array.isArray(subtypesByType[clean])) subtypesByType[clean] = [];
    return clean;
  };

  Object.keys(timeOffTypeMap).forEach(function(type) {
    const cleanType = ensureType(type);
    if (!cleanType) return;
    subtypesByType[cleanType] = adminUniqueSortedStrings_(timeOffTypeMap[type] || []);
  });

  const callOffType = ensureType('Call Offs');
  if (callOffType) {
    subtypesByType[callOffType] = adminUniqueSortedStrings_((subtypesByType[callOffType] || []).concat(callOffTypes));
  }

  for (let r = 1; r < occurrenceValues.length; r++) {
    const row = occurrenceValues[r] || [];
    const type = ensureType(row[0]);
    if (!type) continue;
    const subtypeSet = new Set(subtypesByType[type] || []);
    for (let c = 1; c < row.length; c++) {
      const subtype = String(row[c] || '').trim();
      if (subtype) subtypeSet.add(subtype);
    }
    subtypesByType[type] = adminUniqueSortedStrings_(Array.from(subtypeSet));
  }

  return {
    types: adminUniqueSortedStrings_(Array.from(typeSet)),
    subtypesByType: subtypesByType
  };
}

function adminGetConfigSectionData(sectionKey) {
  adminRequireAdmin_();
  const ss = getConfiguredSpreadsheet_();
  const resolved = adminResolveConfigSection_(ss, sectionKey);
  const sh = resolved.sheet;
  const values = adminReadSheetValues_(ss, sh.getName());
  if (resolved.key === 'leaveTypes') {
    const outRows = [];
    const src = Array.isArray(values) ? values : [];
    for (let r = 0; r < src.length; r++) {
      const row = src[r] || [];
      if (String(row[0] || '').trim().toLowerCase() !== 'leave') continue;
      for (let c = 1; c < row.length; c++) {
        const v = adminCellDisplayValue_(row[c]).trim();
        if (v) outRows.push([v]);
      }
      break;
    }
    return {
      key: resolved.key,
      title: resolved.title,
      sheetName: sh.getName(),
      headers: ['Leave Type'],
      rows: outRows
    };
  }
  if (resolved.key === 'timeOffTypes') {
    const outRows = [];
    const src = Array.isArray(values) ? values : [];
    for (let r = 1; r < src.length; r++) {
      const type = adminCellDisplayValue_((src[r] || [])[0]).trim();
      if (type) outRows.push([type]);
    }
    return {
      key: resolved.key,
      title: resolved.title,
      sheetName: sh.getName(),
      headers: ['Type'],
      rows: outRows
    };
  }
  if (!values || !values.length) {
    const emptyResponse = {
      key: resolved.key,
      title: resolved.title,
      sheetName: sh.getName(),
      headers: [],
      rows: []
    };
    if (resolved.key === 'approvalCriteria') {
      emptyResponse.actionState = {
        siteRestart: (typeof ptoGetSiteRestartStatus_ === 'function')
          ? ptoGetSiteRestartStatus_({ preserveExpired: false })
          : { active: false, phase: 'idle', message: '' }
      };
    }
    if (resolved.key === 'adjusterLeaveRules') {
      emptyResponse.editorOptions = adminBuildAdjusterLeaveRulesEditorOptions_(ss);
    }
    if (resolved.key === 'availabilityCountingRules') {
      emptyResponse.editorOptions = adminBuildAvailabilityCountingEditorOptions_(ss);
    }
    return emptyResponse;
  }
  const keyValueMode = resolved.mode === 'keyValueNoHeader';
  const headerWidth = keyValueMode
    ? Math.max(Number(resolved.width || 2), 2)
    : adminTrimTrailingEmptyColumns_(values[0]);
  const headers = keyValueMode
    ? (resolved.headers && resolved.headers.length ? resolved.headers.slice(0, headerWidth) : ['Setting', 'Value'])
    : values[0].slice(0, headerWidth).map(adminCellDisplayValue_);
  const startRow = keyValueMode ? 0 : 1;
  const rows = [];
  for (let r = startRow; r < values.length; r++) {
    const row = (values[r] || []).slice(0, headerWidth).map(adminCellDisplayValue_);
    const hasData = row.some(v => String(v || '').trim() !== '');
    if (!hasData) continue;
    rows.push(row);
  }
  const finalRows = resolved.key === 'approvalCriteria'
    ? adminEnsureApprovalCriteriaRows_(rows)
    : rows;

  const response = {
    key: resolved.key,
    title: resolved.title,
    sheetName: sh.getName(),
    headers: headers,
    rows: finalRows
  };
  if (resolved.key === 'approvalCriteria') {
    response.actionState = {
      siteRestart: (typeof ptoGetSiteRestartStatus_ === 'function')
        ? ptoGetSiteRestartStatus_({ preserveExpired: false })
        : { active: false, phase: 'idle', message: '' }
    };
  }
  if (resolved.key === 'adjusterLeaveRules') {
    response.editorOptions = adminBuildAdjusterLeaveRulesEditorOptions_(ss);
  }
  if (resolved.key === 'availabilityCountingRules') {
    response.editorOptions = adminBuildAvailabilityCountingEditorOptions_(ss);
  }
  if (resolved.key === 'occurrences') {
    response.editorOptions = adminBuildOccurrenceEditorOptions_(ss);
  }
  return response;
}

function adminCoerceConfigCellValue_(value) {
  const raw = value == null ? '' : String(value);
  const text = raw.trim();
  if (!text) return '';
  if (/^(true|false)$/i.test(text)) return text.toLowerCase() === 'true';
  if (/^-?\d+(?:\.\d+)?$/.test(text)) return Number(text);
  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) {
    const dIso = new Date(text + 'T00:00:00');
    if (!isNaN(dIso)) return dIso;
  }
  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(text)) {
    const dMdy = new Date(text);
    if (!isNaN(dMdy)) return dMdy;
  }
  return raw;
}

function adminSaveConfigSectionData(sectionKey, rows) {
  adminRequireAdmin_();
  const ss = getConfiguredSpreadsheet_();
  const resolved = adminResolveConfigSection_(ss, sectionKey);
  const sh = resolved.sheet;
  if (resolved.key === 'leaveTypes') {
    const srcRows = Array.isArray(rows) ? rows : [];
    const leaveTypes = srcRows
      .map(r => Array.isArray(r) ? String(r[0] == null ? '' : r[0]).trim() : '')
      .filter(v => v !== '');
    const deduped = [];
    const seen = new Set();
    leaveTypes.forEach(v => {
      const k = v.toLowerCase();
      if (seen.has(k)) return;
      seen.add(k);
      deduped.push(v);
    });
    const values = adminReadSheetValues_(ss, sh.getName());
    let leaveRow = -1;
    for (let r = 0; r < values.length; r++) {
      if (String((values[r] && values[r][0]) || '').trim().toLowerCase() === 'leave') {
        leaveRow = r + 1;
        break;
      }
    }
    const outRow = ['Leave'].concat(deduped);
    if (leaveRow < 1) {
      sh.appendRow(outRow);
    } else {
      const clearWidth = Math.max(sh.getLastColumn(), outRow.length);
      sh.getRange(leaveRow, 1, 1, clearWidth).clearContent();
      sh.getRange(leaveRow, 1, 1, outRow.length).setValues([outRow]);
    }
    SpreadsheetApp.flush();
    if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    return {
      ok: true,
      key: resolved.key,
      title: resolved.title,
      rowCount: deduped.length
    };
  }
  if (resolved.key === 'approvalCriteria') {
    const normalizedCriteriaRows = adminNormalizeApprovalCriteriaRows_(rows);
    const existingDataRows = Math.max(sh.getLastRow() - 1, 0);
    const clearRows = Math.max(existingDataRows, normalizedCriteriaRows.length);
    if (clearRows > 0) sh.getRange(2, 1, clearRows, 2).clearContent();
    if (normalizedCriteriaRows.length > 0) {
      sh.getRange(2, 1, normalizedCriteriaRows.length, 2).setValues(normalizedCriteriaRows.map(function(row) {
        return [row[0], adminCoerceConfigCellValue_(row[1])];
      }));
    }
    SpreadsheetApp.flush();
    if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    return {
      ok: true,
      key: resolved.key,
      title: resolved.title,
      rowCount: normalizedCriteriaRows.length
    };
  }
  if (resolved.key === 'timeOffTypes') {
    const srcRows = Array.isArray(rows) ? rows : [];
    const lastCol = Math.max(sh.getLastColumn(), 1);
    const values = adminReadSheetValues_(ss, sh.getName());
    const headerVals = sh.getRange(1, 1, 1, lastCol).getValues()[0] || [];
    const preservedTailByType = Object.create(null);
    for (let r = 1; r < values.length; r++) {
      const row = values[r] || [];
      const type = String(row[0] || '').trim();
      if (!type) continue;
      const key = type.toLowerCase();
      if (!preservedTailByType[key]) preservedTailByType[key] = [];
      preservedTailByType[key].push(row.slice(1));
    }

    const seen = new Set();
    const mergedRows = [];
    srcRows.forEach(function(row) {
      const type = Array.isArray(row) ? String(row[0] == null ? '' : row[0]).trim() : '';
      if (!type) return;
      const key = type.toLowerCase();
      if (seen.has(key)) return;
      seen.add(key);
      const tailQueue = preservedTailByType[key] || [];
      const tail = tailQueue.length ? tailQueue.shift() : [];
      mergedRows.push([type].concat(tail));
    });

    const width = Math.max(
      1,
      lastCol,
      mergedRows.reduce(function(max, row) {
        return Math.max(max, Array.isArray(row) ? row.length : 0);
      }, 1)
    );
    const headerOut = new Array(width).fill('');
    for (let c = 0; c < width; c++) headerOut[c] = headerVals[c] == null ? '' : headerVals[c];
    headerOut[0] = String(headerOut[0] || '').trim() || 'Type';

    const normalizedRows = mergedRows.map(function(row) {
      const out = new Array(width).fill('');
      for (let c = 0; c < row.length; c++) out[c] = adminCoerceConfigCellValue_(row[c]);
      return out;
    });

    sh.getRange(1, 1, 1, width).setValues([headerOut]);
    const existingDataRows = Math.max(sh.getLastRow() - 1, 0);
    const clearRows = Math.max(existingDataRows, normalizedRows.length);
    if (clearRows > 0) sh.getRange(2, 1, clearRows, width).clearContent();
    if (normalizedRows.length > 0) {
      sh.getRange(2, 1, normalizedRows.length, width).setValues(normalizedRows);
    }
    SpreadsheetApp.flush();
    if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    return {
      ok: true,
      key: resolved.key,
      title: resolved.title,
      rowCount: mergedRows.length
    };
  }
  const keyValueMode = resolved.mode === 'keyValueNoHeader';
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headerVals = sh.getRange(1, 1, 1, lastCol).getValues()[0] || [];
  const srcRows = Array.isArray(rows) ? rows : [];
  const maxRowWidth = srcRows.reduce(function(max, row) {
    return Math.max(max, adminTrimTrailingEmptyColumns_(row));
  }, 1);
  const width = keyValueMode
    ? Math.max(Number(resolved.width || 2), 2)
    : adminTrimTrailingEmptyColumns_(headerVals);
  if (!keyValueMode && width < 1) throw new Error('Header row is missing for ' + resolved.title + '.');
  const startRow = keyValueMode ? 2 : 2;

  const normalizedRows = srcRows.map(r => {
    const row = Array.isArray(r) ? r : [];
    const out = new Array(width).fill('');
    for (let c = 0; c < width; c++) out[c] = adminCoerceConfigCellValue_(row[c]);
    return out;
  }).filter(function(row) {
    return row.some(function(value) { return String(value == null ? '' : value).trim() !== ''; });
  });

  const existingDataRows = Math.max(sh.getLastRow() - 1, 0);
  const clearRows = Math.max(existingDataRows, normalizedRows.length);
  if (clearRows > 0) {
    sh.getRange(startRow, 1, clearRows, width).clearContent();
  }
  if (normalizedRows.length > 0) {
    sh.getRange(startRow, 1, normalizedRows.length, width).setValues(normalizedRows);
  }
  SpreadsheetApp.flush();
  if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();

  return {
    ok: true,
    key: resolved.key,
    title: resolved.title,
    rowCount: normalizedRows.length
  };
}

function getAdminPortalData(params) {
  const ss = getConfiguredSpreadsheet_();
  const email = Session.getActiveUser().getEmail();
  const role = getUserRole(email).role;
  if (role !== 'ADMIN') throw new Error('Admin access required.');
  const p = (params && typeof params === 'object') ? params : {};
  const pageSize = Math.max(0, Math.min(1000, Number(p.pageSize || 0)));
  const page = Math.max(1, Number(p.page || 1));

  const admin = adminGetCurrentRecord_(ss, email) || { name: '', email: String(email || '').toLowerCase().trim() };
  const directory = adminGetDirectoryData_(ss);
  const adjusters = Array.isArray(directory.adjusters) ? directory.adjusters : [];
  const total = Number(directory.adjusterTotal || adjusters.length || 0);
  const pageAdjusters = pageSize > 0
    ? adjusters.slice((page - 1) * pageSize, (page - 1) * pageSize + pageSize)
    : adjusters;

  return {
    admin: admin,
    adjusters: pageAdjusters,
    adjusterTotal: total,
    adjusterPage: page,
    adjusterPageSize: pageSize || total,
    adjusterHasMore: pageSize > 0 ? ((page * pageSize) < total) : false,
    managers: Array.isArray(directory.managers) ? directory.managers.slice() : [],
    selectedAdjuster: adminGetAdjusterContext_(),
    selectedManager: adminGetManagerContext_(),
    appUrl: String(directory.appUrl || ''),
    configLinks: directory.configLinks || adminBuildConfigLinks_(ss)
  };
}

function adminGetPortalData(params) {
  return getAdminPortalData(params);
}

function adminGetAdjustersPage(page, pageSize) {
  adminRequireAdmin_();
  const ss = getConfiguredSpreadsheet_();
  const directory = adminGetDirectoryData_(ss);
  const safePage = Math.max(1, Number(page || 1));
  const safePageSize = Math.max(1, Math.min(1000, Number(pageSize || 250)));
  const adjusters = Array.isArray(directory.adjusters) ? directory.adjusters : [];
  const total = Number(directory.adjusterTotal || adjusters.length || 0);
  return {
    adjusters: adjusters.slice((safePage - 1) * safePageSize, (safePage - 1) * safePageSize + safePageSize),
    adjusterTotal: total,
    adjusterPage: safePage,
    adjusterPageSize: safePageSize,
    adjusterHasMore: (safePage * safePageSize) < total
  };
}

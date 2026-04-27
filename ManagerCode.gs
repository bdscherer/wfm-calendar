/* MANAGER.GS - Manager Portal Logic */

function normalizeManagerCallOffTypeToken_(value) {
  return String(value || '').toLowerCase().trim().replace(/\s+/g, ' ');
}

function managerPerfNow_() {
  return (typeof ptoPerfNow_ === 'function') ? ptoPerfNow_() : Date.now();
}

function managerPerfLog_(label, meta) {
  if (typeof ptoLogPerf_ === 'function') {
    ptoLogPerf_(label, meta);
  }
}

function managerBuildMeta_(partial, ss, extras) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const extra = (extras && typeof extras === 'object') ? extras : {};
  const featureFlags = (typeof ptoGetFeatureFlags_ === 'function')
    ? ptoGetFeatureFlags_(workbook)
    : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true };
  if (typeof ptoBuildResponseMeta_ === 'function') {
    return ptoBuildResponseMeta_(Object.assign({}, extra, {
      partial: !!partial,
      featureFlags: featureFlags
    }));
  }
  return {
    generatedAtIso: new Date().toISOString(),
    dataVersion: (typeof ptoGetDataVersion_ === 'function') ? ptoGetDataVersion_() : '',
    partial: !!partial,
    featureFlags: featureFlags
  };
}

function managerParseDateInput_(value) {
  if (value instanceof Date && !isNaN(value)) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }
  const s = String(value || '').trim();
  if (!s) return null;
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) {
    const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return isNaN(d) ? null : d;
  }
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    const d = new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2]));
    return isNaN(d) ? null : d;
  }
  const parsed = new Date(s);
  if (isNaN(parsed)) return null;
  return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
}

function managerDateToIso_(dateObj) {
  const d = managerParseDateInput_(dateObj);
  if (!d) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function managerOccurrenceNorm_(value) {
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function managerOccurrenceCompact_(value) {
  return managerOccurrenceNorm_(value).replace(/\s+/g, '');
}

function managerExpandOccurrenceTokenAliases_(value) {
  const text = String(value || '').trim();
  if (!text) return [];
  const compact = managerOccurrenceCompact_(text);
  const out = [text];
  if (compact === 'calloff' || compact === 'calloffs') {
    out.push('Call Off');
    out.push('Call-Off');
    out.push('Call Offs');
    out.push('Call-Offs');
  }
  const seen = new Set();
  return out.filter(token => {
    const key = managerOccurrenceCompact_(token);
    if (!key || seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

function managerOccurrenceMatchesToken_(text, tokenNorm, tokenCompact) {
  const norm = managerOccurrenceNorm_(text);
  if (tokenNorm && norm.indexOf(tokenNorm) >= 0) return true;
  const compact = managerOccurrenceCompact_(text);
  return !!(tokenCompact && compact.indexOf(tokenCompact) >= 0);
}

function managerIsoToLocalDate_(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return isNaN(d) ? null : d;
}

function managerIsBusinessIso_(iso, holidayIsoSet) {
  const d = managerIsoToLocalDate_(iso);
  if (!d) return false;
  const dow = d.getDay();
  if (dow === 0 || dow === 6) return false;
  return !(holidayIsoSet && holidayIsoSet.has(iso));
}

function managerNextBusinessIso_(iso, holidayIsoSet) {
  const d = managerIsoToLocalDate_(iso);
  if (!d) return '';
  d.setDate(d.getDate() + 1);
  while (true) {
    const nextIso = managerDateToIso_(d);
    if (managerIsBusinessIso_(nextIso, holidayIsoSet)) return nextIso;
    d.setDate(d.getDate() + 1);
  }
}

function managerGetOccurrenceTokens_(ss) {
  const values = managerReadSheetValues_(ss, 'Occurrences');
  const out = [];
  const seen = new Set();
  for (let r = 0; r < values.length; r++) {
    const token = String((values[r] && values[r][0]) || '').trim();
    if (!token || token === 'type') continue;
    const aliases = managerExpandOccurrenceTokenAliases_(token);
    for (let i = 0; i < aliases.length; i++) {
      const alias = String(aliases[i] || '').trim().toLowerCase();
      if (!alias || seen.has(alias)) continue;
      seen.add(alias);
      out.push(alias);
    }
  }
  return out;
}

function managerResolveOccurrenceTokenForType_(typeText, tokens) {
  const hayNorm = managerOccurrenceNorm_(typeText);
  const hayCompact = managerOccurrenceCompact_(typeText);
  if (!hayNorm && !hayCompact) return '';
  for (let i = 0; i < (tokens || []).length; i++) {
    const rawToken = String(tokens[i] || '').trim();
    if (!rawToken) continue;
    const tokenNorm = managerOccurrenceNorm_(rawToken);
    const tokenCompact = managerOccurrenceCompact_(rawToken);
    if (!tokenNorm && !tokenCompact) continue;
    if ((tokenNorm && hayNorm.indexOf(tokenNorm) >= 0) || (tokenCompact && hayCompact.indexOf(tokenCompact) >= 0)) {
      return rawToken;
    }
  }
  return '';
}

function managerGetHolidayIsoSet_(ss) {
  const out = new Set();
  const values = managerReadSheetValues_(ss, 'Holidays');
  for (let r = 0; r < values.length; r++) {
    const raw = values[r] && values[r][1];
    const d = managerParseDateInput_(raw);
    if (!d) continue;
    out.add(managerDateToIso_(d));
  }
  return out;
}

function managerCountOccurrencesFromIsoDates_(isoDates, holidayIsoSet) {
  const uniqueSorted = Array.from(new Set((isoDates || []).filter(Boolean))).sort();
  const businessOnly = uniqueSorted.filter(function(iso) {
    return managerIsBusinessIso_(iso, holidayIsoSet);
  });
  if (!businessOnly.length) return 0;
  let occurrences = 1;
  for (let i = 1; i < businessOnly.length; i++) {
    const expectedNext = managerNextBusinessIso_(businessOnly[i - 1], holidayIsoSet);
    if (businessOnly[i] !== expectedNext) occurrences++;
  }
  return occurrences;
}

function managerCollectOccurrenceIsoDatesForAdjuster_(ss, adjusterName, occurrenceToken, additionalIsoDates) {
  const targetAdjuster = String(adjusterName || '').trim();
  const incomingIndex = managerGetIncomingIndex_(
    targetAdjuster ? { adjusters: [targetAdjuster], includeRawCell: true } : { includeRawCell: true }
  );
  const entries = (incomingIndex && incomingIndex.entries) || [];
  const tokenNorm = managerOccurrenceNorm_(occurrenceToken);
  const tokenCompact = managerOccurrenceCompact_(occurrenceToken);
  const isoSet = new Set();
  const holidayIsoSet = managerGetHolidayIsoSet_(ss);
  if (!tokenNorm && !tokenCompact) return { isoDates: [], holidayIsoSet: holidayIsoSet };

  entries.forEach(function(entry) {
    if (String((entry && entry.adjuster) || '').trim() !== targetAdjuster) return;
    if (String((entry && entry.status) || '').trim().toLowerCase() !== 'approved') return;
    const typeText = String((entry && entry.type) || '');
    if (!managerOccurrenceMatchesToken_(typeText, tokenNorm, tokenCompact)) return;

    const iso = String((entry && entry.dateIso) || '').trim() || managerDateToIso_(entry && entry.dateMdy);
    if (!iso) return;
    if (!managerIsBusinessIso_(iso, holidayIsoSet)) return;
    isoSet.add(iso);
  });

  (additionalIsoDates || []).forEach(function(iso) {
    const clean = String(iso || '').trim();
    if (!clean) return;
    if (!managerIsBusinessIso_(clean, holidayIsoSet)) return;
    isoSet.add(clean);
  });

  return { isoDates: Array.from(isoSet), holidayIsoSet: holidayIsoSet };
}

function managerCollectOccurrenceIsoDatesFromEntries_(entries, adjusterName, tokenNorm, tokenCompact, holidayIsoSet, additionalIsoDates) {
  const targetAdjuster = String(adjusterName || '').trim();
  const isoSet = new Set();
  (entries || []).forEach(function(entry) {
    if (String((entry && entry.adjuster) || '').trim() !== targetAdjuster) return;
    if (String((entry && entry.status) || '').trim().toLowerCase() !== 'approved') return;
    const typeText = String((entry && entry.type) || '');
    if (!managerOccurrenceMatchesToken_(typeText, tokenNorm, tokenCompact)) return;
    const iso = String((entry && entry.dateIso) || '').trim() || managerDateToIso_(entry && entry.dateMdy);
    if (!iso) return;
    if (!managerIsBusinessIso_(iso, holidayIsoSet)) return;
    isoSet.add(iso);
  });
  (additionalIsoDates || []).forEach(function(iso) {
    const clean = String(iso || '').trim();
    if (!clean) return;
    if (!managerIsBusinessIso_(clean, holidayIsoSet)) return;
    isoSet.add(clean);
  });
  return Array.from(isoSet);
}

function managerReadOccurrenceWarningRules_(ss) {
  const values = managerReadSheetValues_(ss, 'Occurrence Counts');
  const out = [];
  for (let r = 0; r < values.length; r++) {
    const rawCount = String((values[r] && values[r][0]) || '').trim();
    const warning = String((values[r] && values[r][1]) || '').trim();
    if (!rawCount) continue;
    const m = rawCount.match(/-?\d+(?:\.\d+)?/);
    if (!m) continue;
    const count = Math.floor(Number(m[0]));
    if (!isFinite(count) || count < 0) continue;
    out.push({ count: count, warning: warning });
  }
  out.sort(function(a, b) { return a.count - b.count; });
  return out;
}

function managerResolveOccurrenceWarning_(rules, baselineCount, projectedCount) {
  const result = { warning: '', threshold: null };
  const list = Array.isArray(rules) ? rules : [];
  const baseline = Number(baselineCount || 0);
  const target = Number(projectedCount || 0);
  if (!list.length || !isFinite(target) || target < 0 || !isFinite(baseline)) return result;
  if (target <= baseline) return result;

  // Choose the highest newly crossed warning threshold. This ensures
  // bulk inserts surface the message for the largest threshold reached.
  let crossed = null;
  for (let i = 0; i < list.length; i++) {
    const count = Number(list[i].count);
    if (!isFinite(count)) continue;
    if (count <= baseline) continue;
    if (count > target) continue;
    if (!crossed || count > crossed.count) crossed = list[i];
  }
  if (!crossed) return result;

  const threshold = Number(crossed.count);
  const warningText = String(crossed.warning || '').trim();
  result.threshold = threshold;
  result.warning = warningText || ('Occurrence threshold reached: ' + String(threshold) + '.');
  return result;
}

function managerEvaluateOccurrenceImpact_(ss, adjusterName, typeValue, requestIsoDates) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const token = managerResolveOccurrenceTokenForType_(typeValue, managerGetOccurrenceTokens_(workbook));
  if (!token) {
    return {
      applies: false,
      createsOccurrence: false,
      baselineCount: 0,
      projectedCount: 0,
      deltaOccurrences: 0,
      warning: '',
      warningThreshold: null
    };
  }
  const tokenNorm = managerOccurrenceNorm_(token);
  const tokenCompact = managerOccurrenceCompact_(token);
  const holidayIsoSet = managerGetHolidayIsoSet_(workbook);
  const incomingIndex = managerGetIncomingIndex_(
    adjusterName ? { adjusters: [adjusterName], includeRawCell: true } : { includeRawCell: true }
  );
  const entries = (incomingIndex && incomingIndex.entries) || [];
  const baselineIsoDates = managerCollectOccurrenceIsoDatesFromEntries_(
    entries,
    adjusterName,
    tokenNorm,
    tokenCompact,
    holidayIsoSet,
    []
  );
  const projectedIsoDates = managerCollectOccurrenceIsoDatesFromEntries_(
    entries,
    adjusterName,
    tokenNorm,
    tokenCompact,
    holidayIsoSet,
    requestIsoDates || []
  );
  const baselineCount = managerCountOccurrencesFromIsoDates_(baselineIsoDates, holidayIsoSet);
  const projectedCount = managerCountOccurrencesFromIsoDates_(projectedIsoDates, holidayIsoSet);
  const delta = Math.max(0, projectedCount - baselineCount);
  const warningRule = managerResolveOccurrenceWarning_(managerReadOccurrenceWarningRules_(workbook), baselineCount, projectedCount);
  return {
    applies: true,
    token: token,
    createsOccurrence: delta > 0,
    baselineCount: baselineCount,
    projectedCount: projectedCount,
    deltaOccurrences: delta,
    warning: delta > 0 ? String(warningRule.warning || '') : '',
    warningThreshold: delta > 0 ? warningRule.threshold : null
  };
}

function managerGetIncomingIndex_(opts) {
  const options = (opts && typeof opts === 'object') ? opts : {};
  if (typeof ptoGetIncomingRequestsIndex_ === 'function') {
    return ptoGetIncomingRequestsIndex_(options);
  }
  const ss = getConfiguredSpreadsheet_();
  const values = managerReadSheetValues_(ss, 'Incoming Requests');
  const entries = [];
  const scopedAdjusters = new Set();
  const scopedAdjustersNorm = new Set();
  const adjusterList = Array.isArray(options.adjusters)
    ? options.adjusters
    : (options.adjuster ? [options.adjuster] : []);
  adjusterList.forEach(name => {
    const clean = String(name || '').trim();
    if (!clean) return;
    scopedAdjusters.add(clean);
    scopedAdjustersNorm.add(
      (typeof ptoNormalizePersonKey_ === 'function')
        ? ptoNormalizePersonKey_(clean)
        : String(clean).toLowerCase().normalize('NFKC').replace(/[^a-z0-9]+/g, '').trim()
    );
  });
  const scoped = scopedAdjusters.size > 0;
  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;
    if (scoped) {
      const norm = (typeof ptoNormalizePersonKey_ === 'function')
        ? ptoNormalizePersonKey_(adjuster)
        : String(adjuster || '').toLowerCase().normalize('NFKC').replace(/[^a-z0-9]+/g, '').trim();
      if (!scopedAdjusters.has(adjuster) && !scopedAdjustersNorm.has(norm)) continue;
    }
    for (let c = 1; c < row.length; c++) {
      const raw = String(row[c] || '');
      if (!raw || raw.indexOf('.') < 0) continue;
      const parsed = parseIncomingRequestCell(raw);
      parsed.forEach((entry, idx) => {
        const d = new Date(entry.date);
        if (isNaN(d)) return;
        entries.push({
          adjuster: adjuster,
          row: r + 1,
          col: c + 1,
          entryIndex: idx,
          dateText: d.toDateString(),
          dateMdy: Utilities.formatDate(d, Session.getScriptTimeZone(), 'M/d/yyyy'),
          type: String(entry.type || 'PTO'),
          status: String(entry.status || ''),
          rawCell: raw
        });
      });
    }
  }
  return { generatedAtIso: new Date().toISOString(), entries: entries };
}

function managerReadSheetValues_(ss, sheetName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  if (typeof ptoGetSheetValuesCached_ === 'function') {
    return ptoGetSheetValuesCached_(workbook, sheetName);
  }
  const sh = workbook.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getDataRange().getValues();
}

function getCallOffTypeSet_(ss) {
  const set = new Set();
  try {
    const values = managerReadSheetValues_(ss, 'Call Off Types');
    if (!values || !values.length) return set;
    for (let r = 0; r < values.length; r++) {
      for (let c = 0; c < values[r].length; c++) {
        const token = normalizeManagerCallOffTypeToken_(values[r][c]);
        if (token) set.add(token);
      }
    }
  } catch (e) {
    console.error('getCallOffTypeSet_ failed:', e);
  }
  return set;
}

function coerceIncomingTypeWithCallOffTypes_(rawType, callOffTypeSet, memo) {
  const memoMap = (memo && typeof memo === 'object') ? memo : null;
  const cacheKey = String(rawType == null ? '' : rawType);
  if (memoMap && Object.prototype.hasOwnProperty.call(memoMap, cacheKey)) {
    return memoMap[cacheKey];
  }
  const base = String(rawType || 'PTO').trim();
  const norm = normalizeManagerCallOffTypeToken_(base);
  if (!norm) {
    if (memoMap) memoMap[cacheKey] = 'PTO';
    return 'PTO';
  }

  const isExplicitCallOff = /\bcall\s*offs?\b/i.test(base);
  const tokens = Array.isArray(callOffTypeSet) ? callOffTypeSet : Array.from(callOffTypeSet || []);
  const matchedCallOffType = tokens.some(token => token && norm.includes(token));

  let out = base;
  if (isExplicitCallOff || matchedCallOffType) {
    out = isExplicitCallOff ? base : ('Call Offs - ' + base);
  }
  if (memoMap) memoMap[cacheKey] = out;
  return out;
}

function getIncomingRequestsNormalized(reqSheet, adjusterBucketMap, callOffTypeSet, reqValues) {
  const requests = [];
  const data = Array.isArray(reqValues)
    ? reqValues
    : ((reqSheet && reqSheet.getLastRow() > 0) ? reqSheet.getDataRange().getValues() : []);
  if (!data.length) return requests;
  data.forEach(row => {
    const adjuster = row[0];
    if (!adjuster) return;

    const bucket = adjusterBucketMap[adjuster] || '';
    for (let i = 1; i < row.length; i++) {
      const entries = parseIncomingRequestCell(row[i]);
      entries.forEach(entry => {
        if (!entry.date || entry.date === 'Invalid Date') return;
        const resolvedType = coerceIncomingTypeWithCallOffTypes_(entry.type || 'PTO', callOffTypeSet);
        requests.push({
          date: entry.date,
          adjuster: adjuster,
          bucket: bucket,
          type: resolvedType,
          status: entry.status,
          rawCell: String(row[i] || '')
        });
      });
    }
  });

  return requests;
}


function normalizeHeaderName_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function findColumnIndex_(headers, candidates, defaultIndex) {
  const normalized = headers.map(h => normalizeHeaderName_(h));
  for (let i = 0; i < candidates.length; i++) {
    const target = normalizeHeaderName_(candidates[i]);
    const idx = normalized.indexOf(target);
    if (idx >= 0) return idx;
  }
  return defaultIndex;
}

function managerGetBucketCapacities_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  let parsed = null;
  if (typeof getBucketCapacities === 'function') {
    try { parsed = getBucketCapacities(); } catch (_) {}
  }
  if (parsed && typeof parsed === 'object' && Object.keys(parsed).length > 1) {
    return parsed;
  }

  const out = { __norm: {} };
  const sh = getFirstExistingSheet_(workbook, ['Bucket Capacity', 'BucketCapacity']);
  if (!sh || sh.getLastRow() < 2) return out;

  const values = managerReadSheetValues_(workbook, sh.getName());
  if (!values || values.length < 2) return out;
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const iBucket = findColumnIndex_(headers, ['Bucket', 'Team', 'Bucket/Team'], 0);
  const iDefault = findColumnIndex_(headers, ['DefaultDays', 'Default Days', 'Default', 'Default PTO', 'Default Cap', 'Default Capacity'], 1);
  const iDate = findColumnIndex_(headers, ['Date', 'For Date', 'Override Date', 'Date Override'], 2);
  const iOverride = findColumnIndex_(headers, ['Override', 'Daily Cap', 'Capacity', 'Cap', 'Override Value', 'OverrideValue'], 3);
  const iWeekday = findColumnIndex_(headers, ['Weekday', 'Day', 'Day of Week', 'DayOfWeek'], 4);
  if (iBucket < 0 || iOverride < 0) return out;

  const normalize = s => String(s || '').normalize('NFKC').toLowerCase().replace(/\s+/g, '').replace(/[._\-\/\\()]/g, '');
  const weekdayNames = new Set(['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']);
  const globalKey = '_GLOBAL';
  out[globalKey] = { default: null, dates: {}, weekdays: {} };

  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const rawBucket = String(row[iBucket] || '').trim();
    if (!rawBucket) continue;
    const isAll = rawBucket.toLowerCase() === 'all';
    const bucket = isAll ? globalKey : rawBucket;
    if (!out[bucket]) out[bucket] = { default: null, dates: {}, weekdays: {} };
    if (!isAll) out.__norm[normalize(bucket)] = out[bucket];

    const defRaw = row[iDefault];
    if (defRaw !== '' && defRaw != null && !isNaN(Number(defRaw))) {
      out[bucket].default = Number(defRaw);
    }

    const ovRaw = String(row[iOverride] == null ? '' : row[iOverride]).trim();
    if (!ovRaw) continue;
    const ovLower = ovRaw.toLowerCase();
    const ovVal = (!isNaN(Number(ovRaw))) ? Number(ovRaw) : ovRaw;

    const rawDate = row[iDate];
    const dateObj = (rawDate instanceof Date && !isNaN(rawDate)) ? rawDate : (String(rawDate || '').trim() ? new Date(rawDate) : null);
    if (dateObj && !isNaN(dateObj)) {
      const iso = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (ovLower === 'waitlist') out[bucket].dates[iso] = 'Waitlist';
      else if (ovLower === 'closed') out[bucket].dates[iso] = 'Closed';
      else if (typeof ovVal === 'number') out[bucket].dates[iso] = ovVal;
    }

    const weekdayRaw = String(row[iWeekday] || '').trim();
    if (weekdayRaw) {
      const day = weekdayRaw.charAt(0).toUpperCase() + weekdayRaw.slice(1).toLowerCase();
      if (weekdayNames.has(day)) {
        if (ovLower === 'waitlist') out[bucket].weekdays[day] = 'Waitlist';
        else if (ovLower === 'closed') out[bucket].weekdays[day] = 'Closed';
        else if (typeof ovVal === 'number') out[bucket].weekdays[day] = ovVal;
      }
    }
  }

  if (
    Object.keys(out[globalKey].dates).length === 0 &&
    Object.keys(out[globalKey].weekdays).length === 0 &&
    typeof out[globalKey].default !== 'number'
  ) {
    delete out[globalKey];
  }
  return out;
}

function managerBuildAdjusterMapsFast_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const cacheKey = (typeof ptoBuildVersionedCacheKey_ === 'function')
    ? ptoBuildVersionedCacheKey_('manager_adjuster_maps_v1')
    : '';
  if (cacheKey) {
    try {
      const direct = CacheService.getScriptCache().get(cacheKey);
      const chunked = (typeof ptoCacheGetLarge_ === 'function')
        ? ptoCacheGetLarge_(CacheService.getScriptCache(), cacheKey)
        : '';
      const hit = direct || chunked;
      if (hit) {
        const parsed = JSON.parse(String(hit || ''));
        if (parsed && typeof parsed === 'object') {
          return parsed;
        }
      }
    } catch (_) {}
  }

  const mgrData = managerReadSheetValues_(workbook, 'Managers');
  const adjData = managerReadSheetValues_(workbook, 'Adjusters');
  const mgrBucketMap = Object.create(null);
  const mgrDepartmentMap = Object.create(null);
  const out = {
    adjusterBuckets: Object.create(null),
    adjusterDepartments: Object.create(null)
  };

  if (mgrData && mgrData.length > 1) {
    const mgrHeaders = (mgrData[0] || []).map(h => String(h || '').trim());
    const mgrNameIdx = findColumnIndex_(mgrHeaders, ['Manager Name', 'Manager', 'Name'], 0);
    const mgrBucketIdx = findColumnIndex_(mgrHeaders, ['Bucket', 'Team', 'Bucket/Team'], 3);
    const mgrDeptIdx = findColumnIndex_(mgrHeaders, ['Department', 'Dept'], -1);
    for (let i = 1; i < mgrData.length; i++) {
      const row = mgrData[i] || [];
      const mgrName = String(row[mgrNameIdx] || '').trim();
      if (!mgrName) continue;
      mgrBucketMap[mgrName] = String((mgrBucketIdx >= 0 ? row[mgrBucketIdx] : '') || '').trim();
      mgrDepartmentMap[mgrName] = String((mgrDeptIdx >= 0 ? row[mgrDeptIdx] : '') || '').trim();
    }
  }

  if (adjData && adjData.length > 1) {
    const headers = (adjData[0] || []).map(h => String(h || '').trim());
    const adjusterIdx = findColumnIndex_(headers, ['Adjuster', 'Employee', 'Name'], 0);
    const managerIdx = findColumnIndex_(headers, ['Manager'], 1);
    const departmentIdx = findColumnIndex_(headers, ['Department', 'Dept'], -1);
    const bucketIdx = findColumnIndex_(headers, ['Bucket', 'Team', 'Bucket/Team'], -1);
    const bucketOverrideIdx = findColumnIndex_(headers, ['Bucket Override', 'BucketOverride'], -1);
    for (let i = 1; i < adjData.length; i++) {
      const row = adjData[i] || [];
      const adjusterName = String(row[adjusterIdx] || '').trim();
      if (!adjusterName) continue;
      const managerName = String((managerIdx >= 0 ? row[managerIdx] : '') || '').trim();
      const department = String((departmentIdx >= 0 ? row[departmentIdx] : '') || '').trim() || String(mgrDepartmentMap[managerName] || '').trim();
      const directBucket = String((bucketOverrideIdx >= 0 ? row[bucketOverrideIdx] : '') || String((bucketIdx >= 0 ? row[bucketIdx] : '') || '')).trim();
      out.adjusterBuckets[adjusterName] = String(directBucket || mgrBucketMap[managerName] || '').trim();
      out.adjusterDepartments[adjusterName] = department;
    }
  }
  if (cacheKey) {
    try {
      const raw = JSON.stringify(out);
      try { CacheService.getScriptCache().put(cacheKey, raw, 600); } catch (_) {}
      if (typeof ptoCachePutLarge_ === 'function') {
        try { ptoCachePutLarge_(CacheService.getScriptCache(), cacheKey, raw, 600); } catch (_) {}
      }
    } catch (_) {}
  }
  return out;
}

function getManagerAppData(options) {
  const t0 = managerPerfNow_();
  const opts = (options && typeof options === 'object') ? options : {};
  const omitTeamRequests = !!opts.omitTeamRequests;
  const omitBucketCalendarRows = !!opts.omitBucketCalendarRows;
  const ss = getConfiguredSpreadsheet_();
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  const roleResult = getUserRole(email);
  if (typeof ptoAssertSiteAvailable_ === 'function') {
    ptoAssertSiteAvailable_({ email: email, roleResult: roleResult });
  }
  const isAdmin = roleResult.role === 'ADMIN';
  const hasManagerMembership = (typeof ptoHasRoleMembership_ === 'function') ? ptoHasRoleMembership_(roleResult, 'MANAGER') : roleResult.role === 'MANAGER';
  const hasWfmMembership = (typeof ptoHasRoleMembership_ === 'function') ? ptoHasRoleMembership_(roleResult, 'WFM') : roleResult.role === 'WFM';
  const selectedManagerContext = (isAdmin && typeof adminGetManagerContext_ === 'function')
    ? String(adminGetManagerContext_() || '').trim()
    : '';
  const selectedManagerContextNorm = selectedManagerContext.toLowerCase();
  const managerContextMode = isAdmin && !!selectedManagerContextNorm;
  const cacheContextSuffix = managerContextMode ? selectedManagerContextNorm : '__none';
  const cachePayloadMode = [
    omitTeamRequests ? 'noteam' : 'team',
    omitBucketCalendarRows ? 'nobucket' : 'bucket'
  ].join('_');
  const cacheKey = (typeof ptoBuildVersionedCacheKey_ === 'function')
    ? ptoBuildVersionedCacheKey_('manager_app_data_v7:' + cachePayloadMode + ':' + email + ':' + cacheContextSuffix)
    : '';
  if (cacheKey) {
    try {
      const directHit = CacheService.getScriptCache().get(cacheKey);
      const chunkHit = (typeof ptoCacheGetLarge_ === 'function')
        ? ptoCacheGetLarge_(CacheService.getScriptCache(), cacheKey)
        : '';
      const hit = directHit || chunkHit;
      if (hit) {
        const parsed = JSON.parse(String(hit || ''));
        if (parsed && typeof parsed === 'object') {
          if (!parsed.meta) parsed.meta = managerBuildMeta_(false, ss);
          managerPerfLog_('manager.getManagerAppData', { cached: true, tookMs: managerPerfNow_() - t0 });
          return parsed;
        }
      }
    } catch (_) {}
  }
  const isWfmUser = roleResult.role === 'WFM' || hasWfmMembership || (isAdmin && !managerContextMode && !hasManagerMembership);

  const output = {
    currentManager: { email: email, name: null, bucket: null, department: '', holidayBidAdmin: false },
    buckets: [],
    allManagers: [],
    managerDepartments: [],
    holidays: [],
    companyHolidays: [],
    holidayBidDates: [],
    holidayBidOpenDates: [],
    requests: [],
    bucketCalendarRequests: [],
    teamAdjusters: [],
    allAdjusters: [],
    timeOffTypes: {},
    occurrenceRules: {},
    availabilityCountingRules: { hasRules: false, rules: [] },
    capacities: { __norm: {} },
    managerParents: {},
    adjusterDepartments: {},
    adjusterScms: {},
    adjusterManagers: {},
    adjusterBuckets: {},
    inactiveAdjusters: {},
    noRequestsAfterIso: '',
    lowCapacityThresholdFraction: 0.5,
    requestRowsOmitted: omitTeamRequests,
    bucketCalendarRowsOmitted: omitBucketCalendarRows,
    error: null,
    featureFlags: (typeof ptoGetFeatureFlags_ === 'function')
      ? ptoGetFeatureFlags_(ss)
      : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true }
  };

  try {
    const criteria = (typeof ptoGetApprovalCriteria_ === 'function')
      ? ptoGetApprovalCriteria_(ss)
      : {};
    output.noRequestsAfterIso = String(criteria.noRequestsAfterIso || '').trim();
    output.lowCapacityThresholdFraction = Math.max(0, Math.min(1, Number(criteria.lowCapacityThresholdFraction == null ? 0.5 : criteria.lowCapacityThresholdFraction)));

    const bucketSet = new Set();
    const teamAdjusterSet = new Set();
    const allAdjusterSet = new Set();

    const holidayValues = managerReadSheetValues_(ss, 'Holidays');
    if (holidayValues && holidayValues.length > 1) {
      const data = holidayValues.slice(1).map(r => (r || []).slice(0, 2));
      output.companyHolidays = data.filter(r => r[1]).map(r => new Date(r[1]).toDateString());
    }
    output.holidays = (output.companyHolidays || []).slice();
    output.holidayBidDates = getHolidayBidDateStrings_(ss);
    output.holidayBidOpenDates = getHolidayBidOpenDateStrings_(ss);

    const mgrData = managerReadSheetValues_(ss, 'Managers');
    const adjData = managerReadSheetValues_(ss, 'Adjusters');
    const typeData = managerReadSheetValues_(ss, 'Time Off Types');
    const occurrenceData = managerReadSheetValues_(ss, 'Occurrences');

    const mgrBucketMap = {};
    const mgrScmMap = {};
    const mgrDepartmentMap = {};
    const mgrHolidayBidAdminMap = {};
    let managerContextMatched = false;
    if (mgrData && mgrData.length > 1) {
      const managerSet = new Set();
      const managerDeptSet = new Set();
      const mgrHeaders = (mgrData[0] || []).map(h => String(h || '').trim());
      const mgrNameIdx = findColumnIndex_(mgrHeaders, ['Manager Name', 'Manager', 'Name'], 0);
      const mgrScmIdx = findColumnIndex_(mgrHeaders, ['SCM', 'Sr Manager', 'Sr. Manager', 'Senior Manager', 'Manager Manager', 'Managers Manager'], 1);
      const mgrDeptIdx = findColumnIndex_(mgrHeaders, ['Department', 'Dept'], 2);
      const mgrBucketIdx = findColumnIndex_(mgrHeaders, ['Bucket', 'Team', 'Bucket/Team'], 3);
      const mgrEmailIdx = findColumnIndex_(mgrHeaders, ['Email', 'Work Email'], 4);
      const mgrHolidayBidAdminIdx = findColumnIndex_(mgrHeaders, ['Holiday Bid Admin', 'HolidayBidAdmin'], -1);
      for (let i = 1; i < mgrData.length; i++) {
        const row = mgrData[i];
        const mgrName = String(row[mgrNameIdx] || '').trim();
        const scm = String(row[mgrScmIdx] || '').trim();
        const department = String((mgrDeptIdx >= 0 ? row[mgrDeptIdx] : '') || '').trim();
        const bucket = String((mgrBucketIdx >= 0 ? row[mgrBucketIdx] : '') || '').trim();
        const mgrEmail = String(row[mgrEmailIdx] || '').toLowerCase().trim();
        if (!mgrName) continue;

        managerSet.add(mgrName);
        if (department) managerDeptSet.add(department);
        mgrBucketMap[mgrName] = bucket || '';
        mgrScmMap[mgrName] = scm || '';
        mgrDepartmentMap[mgrName] = department || '';
        mgrHolidayBidAdminMap[mgrName] = mgrHolidayBidAdminIdx >= 0 ? hbToBool_(row[mgrHolidayBidAdminIdx]) : false;
        output.managerParents[mgrName] = scm || '';
        if (bucket) bucketSet.add(bucket);

        const proxyMatch = managerContextMode && String(mgrName || '').toLowerCase().trim() === selectedManagerContextNorm;
        const emailMatch = !managerContextMode && mgrEmail && mgrEmail === email;
        if (proxyMatch || emailMatch) {
          output.currentManager.name = mgrName;
          output.currentManager.bucket = bucket || '';
          output.currentManager.department = department || '';
          output.currentManager.holidayBidAdmin = !!mgrHolidayBidAdminMap[mgrName];
          if (proxyMatch) managerContextMatched = true;
        }
      }
      output.allManagers = Array.from(managerSet).sort((a, b) => a.localeCompare(b));
      output.managerDepartments = Array.from(managerDeptSet).sort((a, b) => a.localeCompare(b));
      if (managerContextMode && !managerContextMatched) {
        output.error = 'Selected manager context was not found. Please choose a valid manager context in Admin.';
      }
    }

    const scopedManagerSet = isWfmUser
      ? new Set(output.allManagers)
      : managerCollectDescendantManagers_(output.currentManager.name, output.managerParents);

    const adjusterBucketMap = {};
    if (adjData && adjData.length > 1) {
      const headers = (adjData[0] || []).map(h => String(h || '').trim());
      const adjusterIdx = findColumnIndex_(headers, ['Adjuster', 'Employee', 'Name'], 0);
      const managerIdx = findColumnIndex_(headers, ['Manager'], 1);
      const departmentIdx = findColumnIndex_(headers, ['Department'], -1);
      const bucketIdx = findColumnIndex_(headers, ['Bucket', 'Team', 'Bucket/Team'], -1);
      const bucketOverrideIdx = findColumnIndex_(headers, ['Bucket Override', 'BucketOverride'], -1);
      const statusIdx = findColumnIndex_(headers, ['Status', 'Employment Status', 'Roster Status', 'Active'], -1);

      for (let i = 1; i < adjData.length; i++) {
        const row = adjData[i];
        const adjusterName = String(row[adjusterIdx] || '').trim();
        const managerName = String(row[managerIdx] || '').trim();
        if (!adjusterName) continue;

        const directBucket = String((bucketOverrideIdx >= 0 ? row[bucketOverrideIdx] : '') || String((bucketIdx >= 0 ? row[bucketIdx] : '') || '')).trim();
        const bucket = directBucket || mgrBucketMap[managerName] || '';
        const scm = mgrScmMap[managerName] || '';
        const department = (departmentIdx >= 0 ? String(row[departmentIdx] || '').trim() : '') || String(mgrDepartmentMap[managerName] || '').trim();
        const inactive = (typeof ptoRosterRowIsInactive_ === 'function')
          ? ptoRosterRowIsInactive_(row, statusIdx, headers[statusIdx] || '')
          : false;
        adjusterBucketMap[adjusterName] = bucket;
        output.adjusterDepartments[adjusterName] = department;
        output.adjusterScms[adjusterName] = scm;
        output.adjusterManagers[adjusterName] = managerName;
        output.adjusterBuckets[adjusterName] = bucket;
        output.inactiveAdjusters[adjusterName] = !!inactive;
        if (!inactive) allAdjusterSet.add(adjusterName);
        if (bucket) bucketSet.add(bucket);
        if (!inactive && (isWfmUser || (output.currentManager.name && scopedManagerSet.has(managerName)))) {
          teamAdjusterSet.add(adjusterName);
        }
      }
    }

    output.buckets = Array.from(bucketSet).sort((a, b) => a.localeCompare(b));
    output.teamAdjusters = Array.from(teamAdjusterSet).sort((a, b) => a.localeCompare(b));
    output.allAdjusters = Array.from(allAdjusterSet).sort((a, b) => a.localeCompare(b));

    if (typeData && typeData.length > 1) {
      for (let i = 1; i < typeData.length; i++) {
        const row = typeData[i];
        const type = String(row[0] || '').trim();
        if (!type) continue;

        if (!output.timeOffTypes[type]) output.timeOffTypes[type] = [];
        const subtypeSet = new Set(output.timeOffTypes[type]);

        for (let c = 1; c < row.length; c++) {
          const subtype = String(row[c] || '').trim();
          if (subtype) subtypeSet.add(subtype);
        }
        output.timeOffTypes[type] = Array.from(subtypeSet);
      }
    }

    if (occurrenceData && occurrenceData.length > 1) {
      for (let i = 1; i < occurrenceData.length; i++) {
        const row = occurrenceData[i];
        const type = String(row[0] || '').trim();
        if (!type) continue;
        if (!output.occurrenceRules[type]) output.occurrenceRules[type] = [];
        const occurrenceSet = new Set(output.occurrenceRules[type]);

        for (let c = 1; c < row.length; c++) {
          const subtype = String(row[c] || '').trim();
          if (subtype) occurrenceSet.add(subtype);
        }
        output.occurrenceRules[type] = Array.from(occurrenceSet);
      }
    }

    const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
      ? ptoGetAvailabilityCountingRules_(ss)
      : { hasRules: false, rules: [], compiled: [] };
    output.availabilityCountingRules = (typeof ptoGetAvailabilityCountingRulesForClient_ === 'function')
      ? ptoGetAvailabilityCountingRulesForClient_(ss)
      : {
          hasRules: !!availabilityRulesData.hasRules,
          rules: Array.isArray(availabilityRulesData.rules) ? availabilityRulesData.rules.slice() : []
        };
    const countsAgainstAvailabilityCache = Object.create(null);
    const countsAgainstPtoCache = Object.create(null);
    const countsAgainstAvailability = function(rawType, bucket, department) {
      const cacheKey = [
        String(rawType || ''),
        String(bucket || ''),
        String(department || '')
      ].join('|');
      if (Object.prototype.hasOwnProperty.call(countsAgainstAvailabilityCache, cacheKey)) {
        return countsAgainstAvailabilityCache[cacheKey];
      }
      let out;
      if (typeof ptoCountsAgainstAvailability_ === 'function') {
        out = ptoCountsAgainstAvailability_({
          rawType: rawType,
          bucket: bucket,
          department: department
        }, { ss: ss, rulesData: availabilityRulesData });
      } else {
        out = (typeof ptoIsPtoUsageType_ === 'function')
          ? ptoIsPtoUsageType_(rawType)
          : /^pto$/i.test(String(rawType || '').split(/\s+-\s+/)[0]);
      }
      countsAgainstAvailabilityCache[cacheKey] = !!out;
      return !!out;
    };
    const countsAgainstPto = function(rawType, bucket, department) {
      const cacheKey = [
        String(rawType || ''),
        String(bucket || ''),
        String(department || '')
      ].join('|');
      if (Object.prototype.hasOwnProperty.call(countsAgainstPtoCache, cacheKey)) {
        return countsAgainstPtoCache[cacheKey];
      }
      const out = managerCountsAgainstPto_(ss, rawType, bucket, department, {
        rulesData: availabilityRulesData,
        fallbackKind: managerNormalizeSummaryType_(rawType)
      });
      countsAgainstPtoCache[cacheKey] = !!out;
      return !!out;
    };

    if (omitBucketCalendarRows && omitTeamRequests) {
      output.bucketCalendarRequests = [];
      output.requests = [];
    } else {
      const callOffTypeSet = getCallOffTypeSet_(ss);
      const callOffTypeTokens = Array.from(callOffTypeSet || []);
      const resolvedTypeMemo = Object.create(null);
      const incomingScope = {};
      if (!isWfmUser && omitBucketCalendarRows && !omitTeamRequests) {
        const scopedAdjusters = Array.from(teamAdjusterSet)
          .map(name => String(name || '').trim())
          .filter(Boolean);
        if (scopedAdjusters.length) incomingScope.adjusters = scopedAdjusters;
      }
      incomingScope.includeRawCell = false;
      const incomingIndex = managerGetIncomingIndex_(incomingScope);
      const incomingEntries = (incomingIndex && incomingIndex.entries) || [];
      const allBucketCalendarRequests = [];
      const teamRequests = [];
      incomingEntries.forEach(entry => {
        const adjuster = String(entry.adjuster || '').trim();
        if (!adjuster) return;
        const resolvedType = coerceIncomingTypeWithCallOffTypes_(entry.type || 'PTO', callOffTypeTokens, resolvedTypeMemo);
        const bucket = String(adjusterBucketMap[adjuster] || '').trim();
        const department = String((output.adjusterDepartments || {})[adjuster] || '').trim();
        const rowOut = {
          date: String(entry.dateText || ''),
          dateIso: String(entry.dateIso || ''),
          adjuster: adjuster,
          bucket: bucket,
          department: department,
          type: resolvedType,
          status: String(entry.status || ''),
          countsAgainstAvailability: countsAgainstAvailability(resolvedType, bucket, department),
          countsAgainstPto: countsAgainstPto(resolvedType, bucket, department)
        };
        if (!omitBucketCalendarRows) allBucketCalendarRequests.push(rowOut);
        if (!omitTeamRequests && (isWfmUser || teamAdjusterSet.has(adjuster))) teamRequests.push(rowOut);
      });
      output.bucketCalendarRequests = allBucketCalendarRequests;
      output.requests = omitTeamRequests ? [] : (isWfmUser ? allBucketCalendarRequests : teamRequests);
    }
    output.capacities = managerGetBucketCapacities_(ss);
    if (!output.buckets.length) {
      const derivedBuckets = new Set();
      Object.keys(output.adjusterBuckets || {}).forEach(name => {
        const b = String((output.adjusterBuckets || {})[name] || '').trim();
        if (b) derivedBuckets.add(b);
      });
      Object.keys(output.capacities || {}).forEach(k => {
        if (!k || k === '__norm' || k === '_GLOBAL') return;
        derivedBuckets.add(String(k));
      });
      output.buckets = Array.from(derivedBuckets).sort((a, b) => a.localeCompare(b));
    }

    if (isWfmUser && !output.currentManager.name) {
      output.currentManager.name = 'WFM';
      output.currentManager.bucket = '';
    }
    if (!output.currentManager.bucket && output.buckets.length) {
      output.currentManager.bucket = output.buckets[0];
    }

    if (!isWfmUser && !output.currentManager.name) {
      output.error = managerContextMode
        ? 'Selected manager context was not found. Please choose a valid manager context in Admin.'
        : 'Manager record not found for current user.';
    }
  } catch (e) {
    output.error = e.toString();
    Logger.log(e);
  }

  if (cacheKey && !output.error) {
    try {
      output.meta = managerBuildMeta_(false, ss);
      const raw = JSON.stringify(output);
      try { CacheService.getScriptCache().put(cacheKey, raw, 600); } catch (_) {}
      if (typeof ptoCachePutLarge_ === 'function') {
        try { ptoCachePutLarge_(CacheService.getScriptCache(), cacheKey, raw, 600); } catch (_) {}
      }
    } catch (_) {}
  }
  managerPerfLog_('manager.getManagerAppData', {
    cached: false,
    bootstrap: omitTeamRequests,
    bucketRows: Array.isArray(output.bucketCalendarRequests) ? output.bucketCalendarRequests.length : 0,
    requests: Array.isArray(output.requests) ? output.requests.length : 0,
    tookMs: managerPerfNow_() - t0
  });
  if (!output.meta) output.meta = managerBuildMeta_(false, ss);
  return output;
}

function managerGetBootstrapData(params) {
  const p = (params && typeof params === 'object') ? params : {};
  const managerData = getManagerAppData({ omitTeamRequests: false, omitBucketCalendarRows: true });
  const initialBucket = String((p.initialBucket || ((managerData || {}).currentManager || {}).bucket || '')).trim();
  if (initialBucket) {
    try {
      const bucketRes = managerGetBucketCalendarRequests(initialBucket);
      managerData.bucketCalendarRequests = (bucketRes && Array.isArray(bucketRes.rows)) ? bucketRes.rows.slice() : [];
      managerData.loadedBuckets = [initialBucket];
    } catch (e) {
      managerData.bucketCalendarRequests = [];
      managerData.loadedBuckets = [];
      managerData.initialBucketError = e && e.message ? e.message : String(e);
    }
  } else {
    managerData.bucketCalendarRequests = [];
    managerData.loadedBuckets = [];
  }
  const out = {
    managerData: managerData,
    meta: managerBuildMeta_(false, getConfiguredSpreadsheet_())
  };
  const includeCalloffs = !!p.includeCalloffs;
  const includeHolidayBid = !!p.includeHolidayBid;

  if (includeCalloffs) {
    try {
      if (typeof managerGetCallOffsData === 'function') {
        out.calloffs = managerGetCallOffsData();
      }
    } catch (e) {
      out.calloffs = null;
      out.calloffsError = e && e.message ? e.message : String(e);
    }
  }

  if (includeHolidayBid) {
    const isAdmin = !!(managerData && managerData.currentManager && managerData.currentManager.holidayBidAdmin);
    const isWfm = !!(managerData && managerData.currentManager && managerData.currentManager.name === 'WFM');
    if (isAdmin || isWfm) {
      try {
        if (typeof managerGetHolidayBidAdminData === 'function') {
          out.holidayBidAdmin = managerGetHolidayBidAdminData();
        }
      } catch (e) {
        out.holidayBidAdmin = null;
        out.holidayBidError = e && e.message ? e.message : String(e);
      }
    } else {
      out.holidayBidAdmin = null;
    }
  }

  return out;
}

function managerGetCalendarData() {
  const managerData = getManagerAppData();
  return {
    currentManager: managerData.currentManager || {},
    buckets: managerData.buckets || [],
    allAdjusters: managerData.allAdjusters || [],
    holidays: managerData.holidays || [],
    companyHolidays: managerData.companyHolidays || [],
    holidayBidDates: managerData.holidayBidDates || [],
    holidayBidOpenDates: managerData.holidayBidOpenDates || [],
    timeOffTypes: managerData.timeOffTypes || {},
    requests: managerData.requests || [],
    bucketCalendarRequests: managerData.bucketCalendarRequests || [],
    capacities: managerData.capacities || { __norm: {} },
    availabilityCountingRules: managerData.availabilityCountingRules || { hasRules: false, rules: [] }
  };
}

function managerGetBucketCalendarRequests(bucket) {
  const t0 = managerPerfNow_();
  ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const targetBucket = String(bucket || '').trim();
  if (!targetBucket) return { ok: true, bucket: '', rows: [] };

  const ss = getConfiguredSpreadsheet_();
  const maps = managerBuildAdjusterMapsFast_(ss);
  const adjusterBuckets = (maps && maps.adjusterBuckets) || {};
  const adjusterDepartments = (maps && maps.adjusterDepartments) || {};
  const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
    ? ptoGetAvailabilityCountingRules_(ss)
    : { hasRules: false, rules: [], compiled: [] };
  const countsAgainstAvailabilityCache = Object.create(null);
  const countsAgainstAvailability = function(rawType, resolvedBucket, resolvedDepartment) {
    const cacheKey = [
      String(rawType || ''),
      String(resolvedBucket || ''),
      String(resolvedDepartment || '')
    ].join('|');
    if (Object.prototype.hasOwnProperty.call(countsAgainstAvailabilityCache, cacheKey)) {
      return countsAgainstAvailabilityCache[cacheKey];
    }
    let out;
    if (typeof ptoCountsAgainstAvailability_ === 'function') {
      out = ptoCountsAgainstAvailability_({
        rawType: rawType,
        bucket: resolvedBucket,
        department: resolvedDepartment
      }, { ss: ss, rulesData: availabilityRulesData });
    } else {
      out = (typeof ptoIsPtoUsageType_ === 'function')
        ? ptoIsPtoUsageType_(rawType)
        : /^pto$/i.test(String(rawType || '').split(/\s+-\s+/)[0]);
    }
    countsAgainstAvailabilityCache[cacheKey] = !!out;
    return !!out;
  };
  const scopedAdjusters = [];
  Object.keys(adjusterBuckets).forEach(name => {
    const b = String(adjusterBuckets[name] || '').trim();
    if (b !== targetBucket) return;
    const clean = String(name || '').trim();
    if (clean) scopedAdjusters.push(clean);
  });
  if (!scopedAdjusters.length) {
    return { ok: true, bucket: targetBucket, rows: [] };
  }

  const callOffTypeSet = getCallOffTypeSet_(ss);
  const callOffTypeTokens = Array.from(callOffTypeSet || []);
  const resolvedTypeMemo = Object.create(null);
  const countsAgainstPtoCache = Object.create(null);
  const countsAgainstPto = function(rawType, bucket, department) {
    const cacheKey = [
      String(rawType || ''),
      String(bucket || ''),
      String(department || '')
    ].join('|');
    if (Object.prototype.hasOwnProperty.call(countsAgainstPtoCache, cacheKey)) {
      return countsAgainstPtoCache[cacheKey];
    }
    const out = managerCountsAgainstPto_(ss, rawType, bucket, department, {
      rulesData: availabilityRulesData,
      fallbackKind: managerNormalizeSummaryType_(rawType)
    });
    countsAgainstPtoCache[cacheKey] = !!out;
    return !!out;
  };
  const incomingIndex = managerGetIncomingIndex_({ adjusters: scopedAdjusters, includeRawCell: false });
  const entries = (incomingIndex && incomingIndex.entries) || [];
  const rows = entries.reduce((list, entry) => {
    const adjuster = String(entry.adjuster || '').trim();
    if (!adjuster) return list;
    const resolvedType = coerceIncomingTypeWithCallOffTypes_(entry.type || 'PTO', callOffTypeTokens, resolvedTypeMemo);
    const department = String(adjusterDepartments[adjuster] || '').trim();
    list.push({
      date: String(entry.dateText || ''),
      dateIso: String(entry.dateIso || ''),
      adjuster: adjuster,
      bucket: targetBucket,
      department: department,
      type: resolvedType,
      status: String(entry.status || ''),
      countsAgainstAvailability: countsAgainstAvailability(resolvedType, targetBucket, department),
      countsAgainstPto: countsAgainstPto(resolvedType, targetBucket, department)
    });
    return list;
  }, []);

  managerPerfLog_('manager.managerGetBucketCalendarRequests', {
    bucket: targetBucket,
    rows: rows.length,
    tookMs: managerPerfNow_() - t0
  });
  return { ok: true, bucket: targetBucket, rows: rows };
}

function managerGetSummaryUniverseData() {
  const t0 = managerPerfNow_();
  const auth = ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const email = String((auth && auth.email) || '').trim().toLowerCase();
  const role = String((auth && auth.role) || '').trim().toUpperCase();
  const roleResult = (auth && auth.roleResult) || getUserRole(email);
  const isAdmin = role === 'ADMIN';
  const hasManagerMembership = (typeof ptoHasRoleMembership_ === 'function') ? ptoHasRoleMembership_(roleResult, 'MANAGER') : role === 'MANAGER';
  const selectedManagerContext = (isAdmin && typeof adminGetManagerContext_ === 'function')
    ? String(adminGetManagerContext_() || '').trim().toLowerCase()
    : '';
  const cacheContextSuffix = selectedManagerContext || '__none';
  const cacheKey = (typeof ptoBuildVersionedCacheKey_ === 'function')
    ? ptoBuildVersionedCacheKey_('manager_summary_universe_v4:' + email + ':' + cacheContextSuffix)
    : '';

  if (cacheKey) {
    try {
      const directHit = CacheService.getScriptCache().get(cacheKey);
      const chunkHit = (typeof ptoCacheGetLarge_ === 'function')
        ? ptoCacheGetLarge_(CacheService.getScriptCache(), cacheKey)
        : '';
      const hit = directHit || chunkHit;
      if (hit) {
        const parsed = JSON.parse(String(hit || ''));
        if (parsed && typeof parsed === 'object') {
          managerPerfLog_('manager.managerGetSummaryUniverseData', {
            cached: true,
            rows: Array.isArray(parsed.requests) ? parsed.requests.length : 0,
            tookMs: managerPerfNow_() - t0
          });
          return parsed;
        }
      }
    } catch (_) {}
  }

  const managerData = getManagerAppData() || {};
  const ss = getConfiguredSpreadsheet_();
  const adjusterBuckets = (managerData && managerData.adjusterBuckets) || {};
  const adjusterDepartments = (managerData && managerData.adjusterDepartments) || {};
  const callOffTypeSet = getCallOffTypeSet_(ss);
  const callOffTypeTokens = Array.from(callOffTypeSet || []);
  const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
    ? ptoGetAvailabilityCountingRules_(ss)
    : { hasRules: false, rules: [], compiled: [] };
  const countsAgainstAvailabilityCache = Object.create(null);
  const countsAgainstPtoCache = Object.create(null);
  const countsAgainstAvailability = function(rawType, bucket, department) {
    const cacheKey = [
      String(rawType || ''),
      String(bucket || ''),
      String(department || '')
    ].join('|');
    if (Object.prototype.hasOwnProperty.call(countsAgainstAvailabilityCache, cacheKey)) {
      return countsAgainstAvailabilityCache[cacheKey];
    }
    let out;
    if (typeof ptoCountsAgainstAvailability_ === 'function') {
      out = ptoCountsAgainstAvailability_({
        rawType: rawType,
        bucket: bucket,
        department: department
      }, { ss: ss, rulesData: availabilityRulesData });
    } else {
      out = (typeof ptoIsPtoUsageType_ === 'function')
        ? ptoIsPtoUsageType_(rawType)
        : /^pto$/i.test(String(rawType || '').split(/\s+-\s+/)[0]);
    }
    countsAgainstAvailabilityCache[cacheKey] = !!out;
    return !!out;
  };
  const countsAgainstPto = function(rawType, bucket, department) {
    const cacheKey = [
      String(rawType || ''),
      String(bucket || ''),
      String(department || '')
    ].join('|');
    if (Object.prototype.hasOwnProperty.call(countsAgainstPtoCache, cacheKey)) {
      return countsAgainstPtoCache[cacheKey];
    }
    const out = managerCountsAgainstPto_(ss, rawType, bucket, department, {
      rulesData: availabilityRulesData,
      fallbackKind: managerNormalizeSummaryType_(rawType)
    });
    countsAgainstPtoCache[cacheKey] = !!out;
    return !!out;
  };
  const resolvedTypeMemo = Object.create(null);
  const incomingScope = {
    includeRawCell: false,
    statuses: ['Approved', 'Pending', 'Waitlisted'],
    fastStatusScan: true
  };
  const incomingIndex = managerGetIncomingIndex_(incomingScope);
  const entries = (incomingIndex && incomingIndex.entries) || [];
  const rows = entries.reduce((list, entry) => {
    const adjuster = String(entry.adjuster || '').trim();
    if (!adjuster) return list;
    const resolvedType = coerceIncomingTypeWithCallOffTypes_(entry.type || 'PTO', callOffTypeTokens, resolvedTypeMemo);
    const bucket = String(adjusterBuckets[adjuster] || '').trim();
    const department = String(adjusterDepartments[adjuster] || '').trim();
    list.push({
      date: String(entry.dateText || ''),
      dateIso: String(entry.dateIso || ''),
      adjuster: adjuster,
      bucket: bucket,
      department: department,
      type: resolvedType,
      status: String(entry.status || ''),
      countsAgainstAvailability: countsAgainstAvailability(resolvedType, bucket, department),
      countsAgainstPto: countsAgainstPto(resolvedType, bucket, department)
    });
    return list;
  }, []);

  const allAdjusterSet = new Set();
  Object.keys(adjusterBuckets).forEach(name => {
    const clean = String(name || '').trim();
    if (clean) allAdjusterSet.add(clean);
  });
  (managerData.allAdjusters || []).forEach(name => {
    const clean = String(name || '').trim();
    if (clean) allAdjusterSet.add(clean);
  });
  rows.forEach(r => {
    const clean = String((r && r.adjuster) || '').trim();
    if (clean) allAdjusterSet.add(clean);
  });

  const bucketSet = new Set();
  (managerData.buckets || []).forEach(bucket => {
    const clean = String(bucket || '').trim();
    if (clean) bucketSet.add(clean);
  });
  Object.keys(adjusterBuckets).forEach(name => {
    const clean = String(adjusterBuckets[name] || '').trim();
    if (clean) bucketSet.add(clean);
  });
  rows.forEach(r => {
    const clean = String((r && r.bucket) || '').trim();
    if (clean) bucketSet.add(clean);
  });

  let allManagers = Array.isArray(managerData.allManagers) ? managerData.allManagers.slice() : [];
  let managerDepartments = Array.isArray(managerData.managerDepartments) ? managerData.managerDepartments.slice() : [];
  let teamAdjusters = Array.isArray(managerData.teamAdjusters) ? managerData.teamAdjusters.slice() : [];
  let allAdjusters = Array.from(allAdjusterSet).sort((a, b) => a.localeCompare(b));
  let buckets = Array.from(bucketSet).sort((a, b) => a.localeCompare(b));
  let filteredAdjusterDepartments = (managerData.adjusterDepartments && typeof managerData.adjusterDepartments === 'object')
    ? managerData.adjusterDepartments
    : {};
  let filteredAdjusterScms = (managerData.adjusterScms && typeof managerData.adjusterScms === 'object')
    ? managerData.adjusterScms
    : {};
  let filteredAdjusterManagers = (managerData.adjusterManagers && typeof managerData.adjusterManagers === 'object')
    ? managerData.adjusterManagers
    : {};
  let filteredAdjusterBuckets = adjusterBuckets;

  const out = {
    currentManager: managerData.currentManager || {},
    buckets: buckets,
    allManagers: allManagers,
    managerDepartments: managerDepartments,
    holidays: Array.isArray(managerData.holidays) ? managerData.holidays.slice() : [],
    companyHolidays: Array.isArray(managerData.companyHolidays) ? managerData.companyHolidays.slice() : [],
    holidayBidDates: Array.isArray(managerData.holidayBidDates) ? managerData.holidayBidDates.slice() : [],
    holidayBidOpenDates: Array.isArray(managerData.holidayBidOpenDates) ? managerData.holidayBidOpenDates.slice() : [],
    requests: rows,
    bucketCalendarRequests: rows,
    teamAdjusters: teamAdjusters,
    allAdjusters: allAdjusters,
    timeOffTypes: (managerData.timeOffTypes && typeof managerData.timeOffTypes === 'object') ? managerData.timeOffTypes : {},
    occurrenceRules: (managerData.occurrenceRules && typeof managerData.occurrenceRules === 'object') ? managerData.occurrenceRules : {},
    availabilityCountingRules: (managerData.availabilityCountingRules && typeof managerData.availabilityCountingRules === 'object')
      ? managerData.availabilityCountingRules
      : ((typeof ptoGetAvailabilityCountingRulesForClient_ === 'function')
          ? ptoGetAvailabilityCountingRulesForClient_(ss)
          : { hasRules: false, rules: [] }),
    capacities: (managerData.capacities && typeof managerData.capacities === 'object') ? managerData.capacities : { __norm: {} },
    managerParents: filterManagerParentsToScope_(managerData.managerParents || {}, allManagers),
    adjusterDepartments: filteredAdjusterDepartments,
    adjusterScms: filteredAdjusterScms,
    adjusterManagers: filteredAdjusterManagers,
    adjusterBuckets: filteredAdjusterBuckets,
    error: null,
    meta: managerBuildMeta_(false, ss)
  };

  if (cacheKey) {
    try {
      const raw = JSON.stringify(out);
      try { CacheService.getScriptCache().put(cacheKey, raw, 600); } catch (_) {}
      if (typeof ptoCachePutLarge_ === 'function') {
        try { ptoCachePutLarge_(CacheService.getScriptCache(), cacheKey, raw, 600); } catch (_) {}
      }
    } catch (_) {}
  }

  managerPerfLog_('manager.managerGetSummaryUniverseData', {
    cached: false,
    rows: rows.length,
    tookMs: managerPerfNow_() - t0
  });
  return out;
}

function managerCollectDescendantManagers_(managerName, managerParents) {
  const target = String(managerName || '').trim();
  if (!target) return new Set();
  const parents = (managerParents && typeof managerParents === 'object') ? managerParents : {};
  const keyFor = function(value) {
    return (typeof normalizePersonKey_ === 'function')
      ? normalizePersonKey_(value)
      : String(value || '').toLowerCase().normalize('NFKC').replace(/[^a-z0-9]+/g, '').trim();
  };
  const canonicalNames = Object.create(null);
  const childrenByParent = Object.create(null);

  Object.keys(parents).forEach(function(childName) {
    const child = String(childName || '').trim();
    const parent = String(parents[childName] || '').trim();
    const childKey = keyFor(child);
    const parentKey = keyFor(parent);
    if (!childKey) return;
    if (!canonicalNames[childKey]) canonicalNames[childKey] = child;
    if (parentKey && !canonicalNames[parentKey]) canonicalNames[parentKey] = parent;
    if (!parentKey || parentKey === childKey) return;
    if (!childrenByParent[parentKey]) childrenByParent[parentKey] = [];
    childrenByParent[parentKey].push(child);
  });

  const targetKey = keyFor(target);
  if (!targetKey) return new Set();
  if (!canonicalNames[targetKey]) canonicalNames[targetKey] = target;

  const visited = new Set();
  const names = new Set();
  const queue = [targetKey];
  while (queue.length) {
    const currentKey = queue.shift();
    if (!currentKey || visited.has(currentKey)) continue;
    visited.add(currentKey);
    const currentName = String(canonicalNames[currentKey] || '').trim();
    if (currentName) names.add(currentName);
    const children = childrenByParent[currentKey] || [];
    children.forEach(function(childName) {
      const childKey = keyFor(childName);
      if (childKey && !visited.has(childKey)) queue.push(childKey);
    });
  }
  return names;
}

function filterManagerParentsToScope_(managerParents, managerNames) {
  const parents = (managerParents && typeof managerParents === 'object') ? managerParents : {};
  const allowed = new Set((Array.isArray(managerNames) ? managerNames : []).map(function(name) {
    return String(name || '').trim();
  }).filter(Boolean));
  if (!allowed.size) return {};
  const out = {};
  Object.keys(parents).forEach(function(managerName) {
    const clean = String(managerName || '').trim();
    if (!clean || !allowed.has(clean)) return;
    out[clean] = String(parents[managerName] || '').trim();
  });
  return out;
}

function managerGetSummaryData(params) {
  const p = (params && typeof params === 'object') ? params : {};
  const managerData = managerGetSummaryUniverseData();
  const rows = Array.isArray(managerData.requests) ? managerData.requests : [];
  const fromIso = String(p.fromIso || '').trim();
  const toIso = String(p.toIso || '').trim();
  const onlyApproved = p.onlyApproved !== false;
  const filtered = rows.filter(r => {
    const status = String((r && r.status) || '').toLowerCase();
    if (onlyApproved && status !== 'approved') return false;
    const dateIso = String((r && r.dateIso) || '').trim();
    let iso = '';
    if (/^\d{4}-\d{2}-\d{2}$/.test(dateIso)) {
      iso = dateIso;
    } else {
      const rawDate = String((r && r.date) || '').trim();
      if (/^\d{4}-\d{2}-\d{2}$/.test(rawDate)) {
        iso = rawDate;
      } else {
        const d = new Date(rawDate);
        if (isNaN(d)) return false;
        iso = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
    }
    if (fromIso && iso < fromIso) return false;
    if (toIso && iso > toIso) return false;
    return true;
  });
  return {
    ok: true,
    total: filtered.length,
    rows: filtered
  };
}

function managerNormalizeSummaryType_(rawType) {
  const norm = String(rawType || '').toLowerCase();
  if (norm.indexOf('call') >= 0) return 'Call Offs';
  if (norm.indexOf('leave') >= 0 || norm.indexOf('fmla') >= 0 || norm.indexOf('ada') >= 0 || norm.indexOf('protected') >= 0) {
    return 'Leave';
  }
  return 'PTO';
}

function managerCountsAgainstPto_(ss, rawType, bucket, department, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const text = String(rawType || '').trim();
  const opts = (options && typeof options === 'object') ? options : {};
  if (typeof ptoCountsAgainstPto_ === 'function') {
    return !!ptoCountsAgainstPto_({
      rawType: text,
      bucket: String(bucket || '').trim(),
      department: String(department || '').trim(),
      fallbackKind: String(opts.fallbackKind || '').trim()
    }, {
      ss: workbook,
      rulesData: opts.rulesData,
      defaultResultPto: String(opts.fallbackKind || '').trim() === 'PTO'
    });
  }
  if (typeof ptoIsPtoUsageType_ === 'function') return !!ptoIsPtoUsageType_(text);
  return managerNormalizeSummaryType_(text) === 'PTO';
}

function managerIsPartialDayType_(rawType) {
  return /half|partial|0\.5/i.test(String(rawType || ''));
}

function managerGetMonthEndReportData(params) {
  const t0 = managerPerfNow_();
  const p = (params && typeof params === 'object') ? params : {};
  ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const ss = getConfiguredSpreadsheet_();
  const managerData = getManagerAppData() || {};
  const asOfDate = managerParseDateInput_(p.asOfIso) || managerParseDateInput_(new Date());
  const asOfIso = managerDateToIso_(asOfDate);
  const teamAdjusters = Array.from(new Set(
    (managerData.teamAdjusters || [])
      .map(name => String(name || '').trim())
      .filter(Boolean)
  )).sort((a, b) => a.localeCompare(b));
  const emptyResponse = {
    ok: true,
    currentManager: managerData.currentManager || {},
    asOfIso: asOfIso,
    teamSize: teamAdjusters.length,
    reminderThreshold: 4,
    attendance: [],
    ptoYtd: [],
    calloffsRolling365: [],
    reminders: [],
    nextMonthPto: [],
    meta: managerBuildMeta_(false, ss)
  };
  if (!teamAdjusters.length || !asOfIso) {
    managerPerfLog_('manager.managerGetMonthEndReportData', {
      teamSize: teamAdjusters.length,
      rows: 0,
      tookMs: managerPerfNow_() - t0
    });
    return emptyResponse;
  }

  const teamAdjusterSet = new Set(teamAdjusters);
  const monthStartIso = managerDateToIso_(new Date(asOfDate.getFullYear(), asOfDate.getMonth(), 1));
  const yearStartIso = managerDateToIso_(new Date(asOfDate.getFullYear(), 0, 1));
  const rollingStartDate = new Date(asOfDate.getFullYear(), asOfDate.getMonth(), asOfDate.getDate());
  rollingStartDate.setDate(rollingStartDate.getDate() - 364);
  const rollingStartIso = managerDateToIso_(rollingStartDate);
  const nextMonthStartIso = managerDateToIso_(new Date(asOfDate.getFullYear(), asOfDate.getMonth() + 1, 1));
  const nextMonthEndIso = managerDateToIso_(new Date(asOfDate.getFullYear(), asOfDate.getMonth() + 2, 0));
  const callOffTypeTokens = Array.from(getCallOffTypeSet_(ss) || []);
  const resolvedTypeMemo = Object.create(null);
  const occurrenceTokens = managerGetOccurrenceTokens_(ss);
  const occurrenceGroups = Object.create(null);
  const attendanceMap = Object.create(null);
  const ptoMap = Object.create(null);
  const calloffMap = Object.create(null);
  const nextMonthMap = Object.create(null);
  const countsAgainstPtoCache = Object.create(null);
  const warningRules = managerReadOccurrenceWarningRules_(ss);
  const reminderThreshold = warningRules.length
    ? Math.max(0, Number(warningRules[0].count || 0))
    : 4;

  const ensureSectionRow = function(store, adjuster) {
    if (store[adjuster]) return store[adjuster];
    store[adjuster] = { adjuster: adjuster, count: 0, units: 0, records: [] };
    return store[adjuster];
  };
  const pushRecord = function(target, record) {
    target.records.push({
      dateIso: record.dateIso,
      type: record.type,
      units: record.units
    });
  };
  const countsAgainstPto = function(rawType, bucket, department) {
    const cacheKey = [
      String(rawType || ''),
      String(bucket || ''),
      String(department || '')
    ].join('|');
    if (Object.prototype.hasOwnProperty.call(countsAgainstPtoCache, cacheKey)) {
      return countsAgainstPtoCache[cacheKey];
    }
    const out = managerCountsAgainstPto_(ss, rawType, bucket, department, {
      fallbackKind: managerNormalizeSummaryType_(rawType)
    });
    countsAgainstPtoCache[cacheKey] = !!out;
    return !!out;
  };

  teamAdjusters.forEach(name => {
    ensureSectionRow(attendanceMap, name);
    ensureSectionRow(ptoMap, name);
    ensureSectionRow(calloffMap, name);
    ensureSectionRow(nextMonthMap, name);
  });

  const incomingIndex = managerGetIncomingIndex_({
    adjusters: teamAdjusters,
    includeRawCell: true,
    statuses: ['Approved'],
    fastStatusScan: true
  });
  const entries = (incomingIndex && incomingIndex.entries) || [];

  entries.forEach(entry => {
    const adjuster = String(entry.adjuster || '').trim();
    if (!adjuster || !teamAdjusterSet.has(adjuster)) return;
    const status = String(entry.status || '').trim().toLowerCase();
    if (status !== 'approved') return;
    const resolvedType = coerceIncomingTypeWithCallOffTypes_(entry.type || 'PTO', callOffTypeTokens, resolvedTypeMemo);
    const dateIso = String(entry.dateIso || '').trim() || managerDateToIso_(entry.dateMdy || entry.dateText);
    if (!dateIso) return;
    const kind = managerNormalizeSummaryType_(resolvedType);
    const department = String(((managerData.adjusterDepartments || {})[adjuster] || '')).trim();
    const bucket = String(((managerData.adjusterBuckets || {})[adjuster] || '')).trim();
    const countsPto = countsAgainstPto(resolvedType, bucket, department);
    const units = managerIsPartialDayType_(resolvedType) ? 0.5 : 1;
    const record = {
      dateIso: dateIso,
      type: resolvedType,
      units: units
    };

    if (dateIso >= monthStartIso && dateIso <= asOfIso && kind === 'Call Offs') {
      const row = ensureSectionRow(attendanceMap, adjuster);
      row.count += 1;
      pushRecord(row, record);
    }
    if (dateIso >= yearStartIso && dateIso <= asOfIso && countsPto) {
      const row = ensureSectionRow(ptoMap, adjuster);
      row.units += units;
      pushRecord(row, record);
    }
    if (dateIso >= rollingStartIso && dateIso <= asOfIso && kind === 'Call Offs') {
      const row = ensureSectionRow(calloffMap, adjuster);
      row.count += 1;
      pushRecord(row, record);
    }
    if (dateIso >= nextMonthStartIso && dateIso <= nextMonthEndIso && countsPto) {
      const row = ensureSectionRow(nextMonthMap, adjuster);
      row.units += units;
      pushRecord(row, record);
    }
    if (dateIso >= rollingStartIso && dateIso <= asOfIso) {
      const occurrenceToken = managerResolveOccurrenceTokenForType_(resolvedType, occurrenceTokens);
      if (occurrenceToken) {
        const occKey = adjuster + '@@' + String(occurrenceToken || '').trim();
        if (!occurrenceGroups[occKey]) occurrenceGroups[occKey] = [];
        occurrenceGroups[occKey].push(dateIso);
      }
    }
  });

  const sortRecords = function(row) {
    row.records.sort((a, b) => String(a.dateIso || '').localeCompare(String(b.dateIso || '')));
    row.units = Number((Number(row.units || 0)).toFixed(2));
    return row;
  };
  const occurrenceCounts = Object.create(null);
  const holidayIsoSet = managerGetHolidayIsoSet_(ss);
  Object.keys(occurrenceGroups).forEach(groupKey => {
    const parts = String(groupKey || '').split('@@');
    const adjuster = String(parts[0] || '').trim();
    if (!adjuster) return;
    occurrenceCounts[adjuster] = Number(occurrenceCounts[adjuster] || 0) +
      Number(managerCountOccurrencesFromIsoDates_(occurrenceGroups[groupKey], holidayIsoSet) || 0);
  });

  const reminders = teamAdjusters.reduce((list, adjuster) => {
    const occurrences = Number(occurrenceCounts[adjuster] || 0);
    if (occurrences < reminderThreshold) return list;
    const warningMatch = managerResolveOccurrenceWarning_(warningRules, 0, occurrences);
    list.push({
      adjuster: adjuster,
      occurrences: occurrences,
      threshold: warningMatch.threshold != null ? Number(warningMatch.threshold) : reminderThreshold,
      warning: String(warningMatch.warning || '').trim()
    });
    return list;
  }, []).sort((a, b) => {
    if (b.occurrences !== a.occurrences) return b.occurrences - a.occurrences;
    return a.adjuster.localeCompare(b.adjuster);
  });

  const response = {
    ok: true,
    currentManager: managerData.currentManager || {},
    asOfIso: asOfIso,
    teamSize: teamAdjusters.length,
    reminderThreshold: reminderThreshold,
    attendance: teamAdjusters.map(name => sortRecords(ensureSectionRow(attendanceMap, name))),
    ptoYtd: teamAdjusters.map(name => sortRecords(ensureSectionRow(ptoMap, name))),
    calloffsRolling365: teamAdjusters.map(name => sortRecords(ensureSectionRow(calloffMap, name))),
    reminders: reminders,
    nextMonthPto: teamAdjusters
      .map(name => sortRecords(ensureSectionRow(nextMonthMap, name)))
      .filter(row => Array.isArray(row.records) && row.records.length),
    meta: managerBuildMeta_(false, ss)
  };
  managerPerfLog_('manager.managerGetMonthEndReportData', {
    teamSize: teamAdjusters.length,
    rows: entries.length,
    tookMs: managerPerfNow_() - t0
  });
  return response;
}

function managerGetCallOffsData(params) {
  const t0 = managerPerfNow_();
  const auth = ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const ss = getConfiguredSpreadsheet_();
  const p = (params && typeof params === 'object') ? params : {};
  const pageSize = Math.max(0, Math.min(500, Number(p.pageSize || 0) || 0));
  const page = Math.max(1, Number(p.page || 1));
  const callOffTypes = wfmGetCallOffSubtypeOptions_();
  const callOffTypeSet = wfmGetCallOffTypeSet_(ss);
  const rows = [];
  const rowIndices = [];
  const managerData = getManagerAppData() || {};
  let allowedAdjusters = null;
  if (auth.role === 'MANAGER') {
    allowedAdjusters = new Set((managerData.teamAdjusters || []).map(v => String(v || '').trim()).filter(Boolean));
  }
  const incomingIndex = managerGetIncomingIndex_(
    (allowedAdjusters && allowedAdjusters.size)
      ? { adjusters: Array.from(allowedAdjusters), includeRawCell: false }
      : { includeRawCell: false }
  );
  const entries = (incomingIndex && incomingIndex.entries) || [];
  entries.forEach(entry => {
    const adjuster = String(entry.adjuster || '').trim();
    if (!adjuster) return;
    if (allowedAdjusters && !allowedAdjusters.has(adjuster)) return;
    const resolvedType = coerceIncomingTypeWithCallOffTypes_(entry.type || 'PTO', callOffTypeSet);
    const isCallOff = /\bcall\s*offs?\b/i.test(resolvedType);
    if (!isCallOff) return;
    rows.push([adjuster, String(entry.dateMdy || ''), resolvedType, String(entry.status || '')]);
    rowIndices.push(String(entry.row || '') + ':' + String(entry.col || '') + ':' + String(entry.entryIndex || 0));
  });
  const total = rows.length;
  const outRows = pageSize > 0 ? rows.slice((page - 1) * pageSize, (page - 1) * pageSize + pageSize) : rows;
  const outIndices = pageSize > 0 ? rowIndices.slice((page - 1) * pageSize, (page - 1) * pageSize + pageSize) : rowIndices;
  const response = {
    headers: ['Adjuster', 'Date', 'Call Off Type', 'Status'],
    rows: outRows,
    rowIndices: outIndices,
    overrideColIndex: 2,
    departmentOptions: Array.from(new Set((Object.values(managerData.adjusterDepartments || {})).map(v => String(v || '').trim()).filter(Boolean))).sort((a, b) => a.localeCompare(b)),
    options: callOffTypes,
    total: total,
    page: page,
    pageSize: pageSize > 0 ? pageSize : total,
    meta: managerBuildMeta_(pageSize > 0 && total > outRows.length, ss)
  };
  managerPerfLog_('manager.managerGetCallOffsData', {
    cached: false,
    total: total,
    returned: outRows.length,
    tookMs: managerPerfNow_() - t0
  });
  return response;
}

function managerUpdateCallOffsOverride(rowIndex, newValue) {
  const auth = ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const managerData = getManagerAppData() || {};
  const allowedAdjusters = (auth.role === 'MANAGER')
    ? new Set((managerData.teamAdjusters || []).map(v => String(v || '').trim()).filter(Boolean))
    : null;
  return managerApplyCallOffOverride_(rowIndex, newValue, {
    allowedAdjusters: allowedAdjusters,
    source: 'manager.managerUpdateCallOffsOverride'
  });
}

function managerValidateCallOffOverrideRef_(rowIndex, options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const parts = String(rowIndex || '').split(':');
  if (parts.length !== 3) return { ok: false, message: 'Invalid call-off reference.' };
  const rowNum = Number(parts[0]);
  const colNum = Number(parts[1]);
  const entryIndex = Number(parts[2]);
  if (!rowNum || !colNum || isNaN(entryIndex) || rowNum < 1 || colNum < 2) {
    return { ok: false, message: 'Invalid call-off location.' };
  }
  const ss = getConfiguredSpreadsheet_();
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) return { ok: false, message: 'Incoming Requests sheet not found.' };
  const adjuster = String(reqSheet.getRange(rowNum, 1).getValue() || '').trim();
  const allow = (opts.allowedAdjusters instanceof Set) ? opts.allowedAdjusters : null;
  if (allow && !allow.has(adjuster)) {
    return { ok: false, message: 'Call-off entry is outside your team scope.' };
  }
  const raw = String(reqSheet.getRange(rowNum, colNum).getValue() || '');
  if (!raw || !adjuster) return { ok: false, message: 'Call-off entry not found.' };
  const entries = wfmParseIncomingRequestCellDetailed_(raw, adjuster);
  const entry = entries[entryIndex] || null;
  if (!entry) return { ok: false, message: 'Call-off entry not found.' };
  return { ok: true, adjuster: adjuster, entry: entry };
}

function managerApplyCallOffOverride_(rowIndex, newValue, options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const parts = String(rowIndex || '').split(':');
  const rowNum = Number(parts[0]);
  const colNum = Number(parts[1]);
  const entryIndex = Number(parts[2]);
  const validated = managerValidateCallOffOverrideRef_(rowIndex, { allowedAdjusters: opts.allowedAdjusters });
  if (!validated || validated.ok === false) return validated;
  const ss = getConfiguredSpreadsheet_();
  const reqSheet = ss.getSheetByName('Incoming Requests');
  const adjuster = String(validated.adjuster || '').trim();
  const rawNewValue = String(newValue || '').trim();
  const normalizedNewValue = /\bcall\s*offs?\b/i.test(rawNewValue)
    ? rawNewValue
    : ('Call Offs - ' + rawNewValue);
  const raw = String(reqSheet.getRange(rowNum, colNum).getValue() || '');
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowNum, adjuster);
  }
  const replaced = wfmReplaceCallOffTypeInCell_(adjuster, raw, entryIndex, normalizedNewValue);
  if (!replaced.ok) return { ok: false, message: replaced.message };
  if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
    ptoAssertIncomingCellMatchesAdjuster_(replaced.value, adjuster, wfmParseIncomingRequestCellDetailed_);
  }
  reqSheet.getRange(rowNum, colNum).setValue(replaced.value);
  const beforeEntries = wfmParseIncomingRequestCellDetailed_(raw, adjuster);
  const afterEntries = wfmParseIncomingRequestCellDetailed_(replaced.value, adjuster);
  const beforeEntry = beforeEntries[entryIndex] || {};
  const afterEntry = afterEntries[entryIndex] || {};
  ptoWriteAuditEvent_({
    action: 'calloff_override_updated',
    targetAdjuster: adjuster,
    targetDate: String(afterEntry.dateMdy || beforeEntry.dateMdy || ''),
    requestType: String(afterEntry.type || beforeEntry.type || ''),
    fromStatus: String(beforeEntry.type || ''),
    toStatus: String(afterEntry.type || ''),
    source: String(opts.source || 'manager.managerUpdateCallOffsOverride'),
    context: { rowNum: rowNum, colNum: colNum, entryIndex: entryIndex }
  });
  if (opts.invalidate !== false) {
    if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('managerApplyCallOffOverride_');
    else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  }
  return {
    ok: true,
    delta: {
      action: 'calloff_override_updated',
      rowIndex: String(rowIndex || ''),
      newValue: normalizedNewValue
    },
    invalidateKeys: ['incoming_requests', 'calloffs']
  };
}

function managerQueueBulkCallOffsOverride(payload) {
  const auth = ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const input = (payload && typeof payload === 'object') ? payload : {};
  const rowIndices = Array.isArray(input.rowIndices) ? input.rowIndices : [];
  const newValue = String(input.newValue || '').trim();
  const clientTxnId = String(input.clientTxnId || '').trim();
  if (!newValue) return { ok: false, message: 'Select a call-off reason first.' };
  const uniqueRowIndices = Array.from(new Set(rowIndices.map(v => String(v || '').trim()).filter(Boolean)));
  if (!uniqueRowIndices.length) return { ok: false, message: 'Select at least one call-off row first.' };

  const managerData = getManagerAppData() || {};
  const allowedAdjusters = (auth.role === 'MANAGER')
    ? new Set((managerData.teamAdjusters || []).map(v => String(v || '').trim()).filter(Boolean))
    : null;

  for (let i = 0; i < uniqueRowIndices.length; i++) {
    const preview = managerValidateCallOffOverrideRef_(uniqueRowIndices[i], { allowedAdjusters: allowedAdjusters });
    if (!preview || preview.ok === false) {
      return { ok: false, message: String((preview && preview.message) || 'Unable to queue call-off update.') };
    }
  }

  const ss = getConfiguredSpreadsheet_();
  if (typeof ptoFastRequestEnsureTriggers_ === 'function') {
    try { ptoFastRequestEnsureTriggers_(ss); } catch (_) {}
  }
  const queueRes = (typeof ptoFastRequestQueueJob_ === 'function')
    ? ptoFastRequestQueueJob_(ss, 'manager_bulk_calloff_override', {
      rowIndices: uniqueRowIndices.slice(),
      newValue: newValue,
      requestedAtIso: new Date().toISOString(),
      actorEmail: String((auth && auth.email) || '').trim().toLowerCase()
    }, {
      clientTxnId: clientTxnId
    })
    : { ok: false, message: 'Queue support is unavailable.' };

  if (!queueRes || queueRes.ok === false) {
    return { ok: false, message: String((queueRes && queueRes.message) || 'Unable to queue bulk call-off update.') };
  }
  return {
    ok: true,
    queued: true,
    jobId: String(queueRes.jobId || ''),
    rowCount: uniqueRowIndices.length,
    message: 'Bulk call-off update queued.'
  };
}

function managerProcessQueuedBulkCallOffsOverride_(payload) {
  const data = (payload && typeof payload === 'object') ? payload : {};
  const rowIndices = Array.isArray(data.rowIndices) ? data.rowIndices : [];
  const newValue = String(data.newValue || '').trim();
  if (!newValue) throw new Error('Queued bulk call-off update is missing a target reason.');
  const uniqueRowIndices = Array.from(new Set(rowIndices.map(v => String(v || '').trim()).filter(Boolean)))
    .sort((a, b) => a.localeCompare(b));
  if (!uniqueRowIndices.length) throw new Error('Queued bulk call-off update is missing row references.');

  const results = [];
  for (let i = 0; i < uniqueRowIndices.length; i++) {
    const res = managerApplyCallOffOverride_(uniqueRowIndices[i], newValue, {
      source: 'manager.managerProcessQueuedBulkCallOffsOverride_',
      invalidate: false
    });
    if (!res || res.ok === false) {
      throw new Error(String((res && res.message) || 'Queued bulk call-off update failed.'));
    }
    results.push(res);
  }
  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('managerProcessQueuedBulkCallOffsOverride_');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  return {
    ok: true,
    processed: results.length,
    newValue: newValue
  };
}

function managerFindIncomingAdjusterRowNum_(reqSheet, adjusterName, normalizedName) {
  const sh = reqSheet;
  const targetName = String(adjusterName || '').trim();
  const targetNorm = String(normalizedName || '').trim() || managerNormalizeRosterPersonKey_(targetName);
  if (!sh || !targetName) return -1;
  const lastRow = Number(sh.getLastRow() || 0);
  if (lastRow < 1) return -1;
  const colA = sh.getRange(1, 1, lastRow, 1).getValues();
  let normalizedHit = -1;
  for (let i = 0; i < colA.length; i++) {
    const rawName = String((colA[i] && colA[i][0]) || '').trim();
    if (!rawName) continue;
    const key = managerNormalizeRosterPersonKey_(rawName);
    if (key === managerNormalizeRosterPersonKey_('Adjuster')) continue;
    if (rawName === targetName) return i + 1;
    if (normalizedHit < 0 && key && key === targetNorm) normalizedHit = i + 1;
  }
  return normalizedHit;
}

function managerSubmitRequest(payload) {
  const auth = ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const requestStartedAt = Date.now();
  if (typeof ptoMaybeFastManagerSubmitRequest_ === 'function') {
    const fastResponse = ptoMaybeFastManagerSubmitRequest_(payload);
    if (fastResponse) return fastResponse;
  }
  const clientTxnId = ptoExtractClientTxnId_(payload, '');
  const ss = getConfiguredSpreadsheet_();
  const actorEmail = String((auth && auth.email) || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const actorName = ptoResolveManagerStatusActorName_(ss, actorEmail);
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const buildManagerWriteMeta = function(dataVersion, path) {
    return (typeof ptoBuildResponseMeta_ === 'function')
      ? ptoBuildResponseMeta_({
          partial: true,
          source: 'manager_write',
          dataVersion: String(dataVersion || ''),
          featureFlags: (typeof ptoGetFeatureFlags_ === 'function')
            ? ptoGetFeatureFlags_(ss)
            : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true },
          serverMs: Date.now() - requestStartedAt,
          path: String(path || 'fallback')
        })
      : {
          generatedAtIso: new Date().toISOString(),
          dataVersion: String(dataVersion || ''),
          partial: true,
          serverMs: Date.now() - requestStartedAt,
          path: String(path || 'fallback')
        };
  };

  const adjusterName = String(payload && payload.adjusterName || '').trim();
  const requestDate = String(payload && payload.date || '').trim();
  const type = String(payload && payload.type || '').trim();
  let subtype = String(payload && payload.subtype || '').trim();
  const requestedHalfDay = String(payload && payload.halfDay || '').trim().toUpperCase();
  const rawDates = Array.isArray(payload && payload.dates) ? payload.dates : [];
  const startDateRaw = String(payload && payload.startDate || '').trim();
  const endDateRaw = String(payload && payload.endDate || '').trim();

  if (!adjusterName || !type) {
    throw new Error('Adjuster and time off type are required.');
  }

  const normalizedDates = [];
  const pushDateIso = function(v) {
    const d = managerParseDateInput_(v);
    if (!d) return;
    normalizedDates.push(Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
  };
  if (rawDates.length) rawDates.forEach(pushDateIso);
  else if (startDateRaw) {
    const s = managerParseDateInput_(startDateRaw);
    const e = managerParseDateInput_(endDateRaw || startDateRaw);
    if (!s || !e) throw new Error('Invalid start or end date.');
    const from = new Date(Math.min(s.getTime(), e.getTime()));
    const to = new Date(Math.max(s.getTime(), e.getTime()));
    for (let d = new Date(from); d <= to; d.setDate(d.getDate() + 1)) {
      normalizedDates.push(Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
    }
  } else {
    pushDateIso(requestDate);
  }
  const uniqueDates = Array.from(new Set(normalizedDates)).sort();
  if (!uniqueDates.length) throw new Error('Invalid request date.');
  const holidayIsoSet = managerGetHolidayIsoSet_(ss);
  const businessDates = uniqueDates.filter(function(iso) {
    return managerIsBusinessIso_(iso, holidayIsoSet);
  });
  if (!businessDates.length) {
    throw new Error('No business days found in the selected date range.');
  }
  const skippedDates = uniqueDates.filter(function(iso) {
    return !managerIsBusinessIso_(iso, holidayIsoSet);
  });
  const reqDateFormatted = Utilities.formatDate(managerParseDateInput_(businessDates[0]), Session.getScriptTimeZone(), 'M/d/yyyy');
  const submittedDateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'M/d/yyyy');
  const submittedAtIso = new Date().toISOString();
  const isHalfDayType = /half|partial|0\.5/i.test(type);
  const explicitHalfDaySide = (requestedHalfDay === 'AM' || requestedHalfDay === 'PM') ? requestedHalfDay : '';
  if (explicitHalfDaySide && businessDates.length !== 1) {
    throw new Error('Half day AM/PM is only allowed when exactly one business day is selected.');
  }
  if (isHalfDayType) {
    const combined = (type + ' ' + subtype).toLowerCase();
    const hasAm = /\bam\b|\bmorning\b/.test(combined);
    const hasPm = /\bpm\b|\bafternoon\b/.test(combined);
    if (!hasAm && !hasPm && !explicitHalfDaySide) throw new Error('AM or PM is required for half-day requests.');
    if (!subtype) subtype = hasAm && !hasPm ? 'AM' : (hasPm && !hasAm ? 'PM' : subtype);
  }
  let typeValue = subtype ? `${type} - ${subtype}` : type;
  const inferredHalfSide = explicitHalfDaySide || ((/\bam\b|\bmorning\b/i.test(typeValue) && !/\bpm\b|\bafternoon\b/i.test(typeValue))
    ? 'AM'
    : ((/\bpm\b|\bafternoon\b/i.test(typeValue) && !/\bam\b|\bmorning\b/i.test(typeValue))
        ? 'PM'
        : ''));
  if (inferredHalfSide && !/half|partial|0\.5/i.test(typeValue)) {
    typeValue = `${typeValue} - Partial Day (${inferredHalfSide})`;
  }
  const isHalfDayRequest = !!inferredHalfSide || /half|partial|0\.5/i.test(typeValue);
  const dayPortion = isHalfDayRequest
    ? (inferredHalfSide === 'AM' ? 'Partial Day (AM)' : (inferredHalfSide === 'PM' ? 'Partial Day (PM)' : 'Partial Day'))
    : 'Full Day';
  const requestedDayCount = businessDates.length;
  const requestedUnits = Number(requestedDayCount * (isHalfDayRequest ? 0.5 : 1));
  const requestedHours = Number(requestedUnits * 8);
  const submittedIso = managerDateToIso_(submittedAtIso);
  const earliestRequestedIso = String(businessDates[0] || '');
  let noticeDaysToStart = '';
  try {
    const subDate = managerIsoToLocalDate_(submittedIso);
    const reqDate = managerIsoToLocalDate_(earliestRequestedIso);
    if (subDate && reqDate) {
      noticeDaysToStart = String(Math.round((reqDate.getTime() - subDate.getTime()) / 86400000));
    }
  } catch (_) {}
  const occurrenceImpact = managerEvaluateOccurrenceImpact_(ss, adjusterName, typeValue, businessDates);
  const parseEntriesDetailed = function(rawCell, defaultAdjuster) {
    if (typeof parseIncomingRequestCellDetailed_ === 'function') {
      return parseIncomingRequestCellDetailed_(rawCell, defaultAdjuster);
    }
    if (typeof wfmParseIncomingRequestCellDetailed_ === 'function') {
      return wfmParseIncomingRequestCellDetailed_(rawCell, defaultAdjuster);
    }
    return [];
  };
  const formatEntriesDetailed = function(entries, defaultAdjuster) {
    if (typeof formatIncomingRequestCellDetailed_ === 'function') {
      return formatIncomingRequestCellDetailed_(entries, defaultAdjuster);
    }
    if (typeof wfmFormatIncomingRequestCellDetailed_ === 'function') {
      return wfmFormatIncomingRequestCellDetailed_(entries, defaultAdjuster);
    }
    const name = String(defaultAdjuster || '').trim();
    return (entries || []).map(function(entry) {
      const row = entry || {};
      if (typeof ptoFormatIncomingRequestEntryForWrite_ === 'function') {
        return ptoFormatIncomingRequestEntryForWrite_(row, name);
      }
      return [
        name,
        String(row.dateMdy || '').trim(),
        String(row.type || 'PTO').trim() || 'PTO',
        String(row.submittedMdy || '').trim(),
        String(row.status || '').trim()
      ].join('.');
    }).join(' | ');
  };
  const parseHalfDaySide = function(rawType) {
    if (typeof adjusterParseHalfDaySide_ === 'function') return adjusterParseHalfDaySide_(rawType);
    const txt = String(rawType || '').toLowerCase();
    const hasAm = /\bam\b|\bmorning\b/.test(txt);
    const hasPm = /\bpm\b|\bafternoon\b/.test(txt);
    if (hasAm && !hasPm) return 'AM';
    if (hasPm && !hasAm) return 'PM';
    return '';
  };
  const inferAvailableHalfDaySide = function(sideState) {
    if (typeof adjusterInferAvailableHalfDaySide_ === 'function') return adjusterInferAvailableHalfDaySide_(sideState);
    const state = sideState || { AM: 0, PM: 0 };
    const am = Number(state.AM || 0);
    const pm = Number(state.PM || 0);
    if (am > pm) return 'PM';
    if (pm > am) return 'AM';
    return '';
  };
  const normalizeBucket = function(value) {
    return String(value || '').normalize('NFKC').toLowerCase().replace(/\s+/g, '').replace(/[._\-\/\\()]/g, '');
  };
  const normalizePersonName = function(value) {
    return String(value || '').toLowerCase().normalize('NFKC').replace(/\s+/g, ' ').trim();
  };
  const getWaitlistRank = function(status) {
    const m = String(status || '').trim().match(/^Waitlist(?:ed)?(\d+)?$/i);
    return m ? Number(m[1] || 1) : 0;
  };
  const replaceExisting = !!(payload && payload.replaceExisting);
  const activeRequestStatus = function(status) {
    const low = String(status || '').trim().toLowerCase();
    return !!low && low !== 'denied' && low !== 'cancelled' && low !== 'canceled';
  };
  const businessDateSet = new Set(businessDates);
  const summarizeConflict = function(entry, canonicalName) {
    const dateIso = String(entry.dateIso || managerDateToIso_(entry.dateMdy) || '').trim();
    const dateObj = managerParseDateInput_(dateIso || entry.dateMdy);
    return {
      adjuster: String(canonicalName || adjusterName || '').trim(),
      dateIso: dateIso,
      date: dateObj ? Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'M/d/yyyy') : String(entry.dateMdy || '').trim(),
      type: String(entry.type || 'PTO').trim() || 'PTO',
      status: String(entry.status || '').trim(),
      submittedMdy: String(entry.submittedMdy || '').trim()
    };
  };
  const rewriteRowWithoutConflicts = function(rowValues, canonicalName) {
    const baseRow = Array.isArray(rowValues) ? rowValues.slice() : [];
    if (!baseRow.length) baseRow.push(String(canonicalName || adjusterName || '').trim());
    const resolvedName = String(baseRow[0] || canonicalName || adjusterName || '').trim() || String(adjusterName || '').trim();
    baseRow[0] = resolvedName;
    const conflicts = [];
    for (let c = 1; c < baseRow.length; c++) {
      const raw = String(baseRow[c] || '');
      if (!raw || raw.indexOf('.') < 0) continue;
      const entries = parseEntriesDetailed(raw, resolvedName);
      if (!entries.length) continue;
      const kept = [];
      entries.forEach(function(entry) {
        const dateIso = String(entry.dateIso || managerDateToIso_(entry.dateMdy) || '').trim();
        if (dateIso && businessDateSet.has(dateIso) && activeRequestStatus(entry.status)) {
          conflicts.push(summarizeConflict(entry, resolvedName));
          return;
        }
        kept.push(entry);
      });
      baseRow[c] = kept.length ? formatEntriesDetailed(kept, resolvedName) : '';
    }
    return { rowValues: baseRow, conflicts: conflicts, canonicalName: resolvedName };
  };
  const buildConflictResponse = function(conflicts) {
    const uniqueDateCount = Array.from(new Set((conflicts || []).map(function(item) {
      return String((item && item.dateIso) || '').trim();
    }).filter(Boolean))).length;
    const message = uniqueDateCount > 1
      ? 'Existing time off was found on the selected dates. Edit those entries instead of adding duplicates.'
      : 'Existing time off was found on the selected date. Edit that entry instead of adding a duplicate.';
    const response = ptoBuildWriteResponse_({
      ok: false,
      requiresEdit: true,
      message: message,
      conflicts: Array.isArray(conflicts) ? conflicts : [],
      adjuster: adjusterName,
      type: typeValue,
      requestedDates: businessDates.slice(),
      requestedDateCount: requestedDayCount
    }, { clientTxnId: clientTxnId });
    response.meta = buildManagerWriteMeta(response.newDataVersion, 'fallback');
    return response;
  };
  const requestWeight = isHalfDayRequest ? 0.5 : 1;
  const requestBaseType = String(type || '').trim();
  const isPtoRequestType = /^pto$/i.test(requestBaseType);
  // Manager-entered PTO follows threshold/capacity routing.
  // Any non-PTO request type is auto-approved.
  const forceAutoApproveByType = !isPtoRequestType;
  const approvalCriteria = (typeof ptoGetApprovalCriteria_ === 'function')
    ? (ptoGetApprovalCriteria_(ss) || {})
    : {};
  const noRequestsAfterIso = String(approvalCriteria.noRequestsAfterIso || '').trim();
  if (noRequestsAfterIso) {
    const blockedAfter = businessDates.filter(function(iso) {
      if (!iso || iso <= noRequestsAfterIso) return false;
      const dateObj = managerParseDateInput_(iso);
      if (!dateObj || isNaN(dateObj)) return false;
      return !(typeof hbIsOpenHolidayBidDate_ === 'function' && hbIsOpenHolidayBidDate_(ss, dateObj));
    }).map(function(iso) {
      const dateObj = managerParseDateInput_(iso);
      return dateObj ? Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'M/d/yyyy') : String(iso || '');
    });
    if (blockedAfter.length) {
      throw new Error('Requests are not allowed after ' + noRequestsAfterIso + '. Remove: ' + Array.from(new Set(blockedAfter)).join(', '));
    }
  }
  const managerAutoApprovalLimit = Math.max(0, Number(approvalCriteria.autoApprovalDays || 12));
  let requestCountsAgainstAvailability = (typeof ptoIsPtoUsageType_ === 'function')
    ? ptoIsPtoUsageType_(typeValue)
    : /^pto$/i.test(requestBaseType);
  let requestCountsAgainstPto = (typeof ptoIsPtoUsageType_ === 'function')
    ? ptoIsPtoUsageType_(typeValue)
    : /^pto$/i.test(requestBaseType);
  try {
    const quickBucketMap = (typeof getAdjusterBucketMap_ === 'function') ? (getAdjusterBucketMap_(ss) || {}) : {};
    const quickAdjusterIndex = (typeof wfmBuildAdjusterIndex_ === 'function') ? (wfmBuildAdjusterIndex_(ss) || {}) : {};
    const quickAdjusterNorm = normalizePersonName(adjusterName);
    const quickBucket = String(
      quickBucketMap[adjusterName] ||
      quickBucketMap[quickAdjusterNorm] ||
      (((quickAdjusterIndex || {})[quickAdjusterNorm] || {}).bucket) ||
      ''
    ).trim();
    const quickDepartment = String((((quickAdjusterIndex || {})[quickAdjusterNorm] || {}).department) || '').trim();
    const quickRules = (typeof ptoGetAvailabilityCountingRules_ === 'function')
      ? ptoGetAvailabilityCountingRules_(ss)
      : { hasRules: false, rules: [], compiled: [] };
    if (typeof ptoCountsAgainstAvailability_ === 'function') {
      requestCountsAgainstAvailability = ptoCountsAgainstAvailability_({
        rawType: typeValue,
        bucket: quickBucket,
        department: quickDepartment
      }, { ss: ss, rulesData: quickRules });
    }
    requestCountsAgainstPto = managerCountsAgainstPto_(ss, typeValue, quickBucket, quickDepartment, {
      rulesData: quickRules,
      fallbackKind: managerNormalizeSummaryType_(typeValue)
    });
  } catch (_) {}

  if (forceAutoApproveByType) {
    const autoApprovedResults = [];
    let replacedExistingEntries = [];
    let replacedExistingCount = 0;
    let autoLock = null;
    let autoLockAcquired = false;
    try {
      autoLock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
        ? ptoGetIncomingRequestWriteLock_()
        : LockService.getScriptLock();
      if (autoLock && typeof autoLock.tryLock === 'function') {
        autoLockAcquired = autoLock.tryLock(30000);
      } else if (autoLock) {
        autoLock.waitLock(30000);
        autoLockAcquired = true;
      }
      if (!autoLockAcquired && autoLock && typeof autoLock.waitLock === 'function') {
        try {
          autoLock.waitLock(30000);
          autoLockAcquired = true;
        } catch (_) {}
      }

      const targetNorm = managerNormalizeRosterPersonKey_(adjusterName);
      let rowNum = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
        ? Number(ptoResolveVerifiedIncomingRowIndex_(ss, adjusterName, {
            reqSheet: reqSheet,
            lockAlreadyHeld: true
          }) || 0)
        : ((typeof ptoFindIncomingRowIndex_ === 'function')
            ? Number(ptoFindIncomingRowIndex_(ss, adjusterName))
            : managerFindIncomingAdjusterRowNum_(reqSheet, adjusterName, targetNorm));
      if (!(rowNum > 0)) {
        throw new Error('Unable to find adjuster row in Incoming Requests. Request writes to column A are blocked.');
      }

      const lastCol = Math.max(Number(reqSheet.getLastColumn() || 0), 2);
      const rowValues = reqSheet.getRange(rowNum, 1, 1, lastCol).getValues()[0] || [];
      const conflictRewrite = rewriteRowWithoutConflicts(rowValues, adjusterName);
      const canonicalName = String(conflictRewrite.canonicalName || adjusterName).trim() || adjusterName;
      replacedExistingEntries = conflictRewrite.conflicts.slice();
      replacedExistingCount = Array.from(new Set(replacedExistingEntries.map(function(entry) {
        return String((entry && entry.dateIso) || '').trim();
      }).filter(Boolean))).length;
      if (replacedExistingEntries.length && !replaceExisting) {
        return buildConflictResponse(replacedExistingEntries);
      }
      const workingRow = replacedExistingEntries.length ? conflictRewrite.rowValues.slice() : rowValues.slice();
      const newCells = businessDates.map(function(iso) {
        const d = managerParseDateInput_(iso);
        const mdy = d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'M/d/yyyy') : String(iso || '');
        autoApprovedResults.push({
          date: iso,
          status: 'Approved',
          type: typeValue,
          countsAgainstAvailability: !!requestCountsAgainstAvailability,
          countsAgainstPto: !!requestCountsAgainstPto
        });
        return canonicalName + '.' + mdy + '.' + typeValue + '.' + submittedDateStr + '.Approved';
      });

      workingRow[0] = canonicalName;
      const startCol = (typeof ptoFindIncomingAppendColumn_ === 'function')
        ? ptoFindIncomingAppendColumn_(workingRow)
        : Math.max(workingRow.length + 1, 2);
      const requiredLastCol = startCol + newCells.length - 1;
      if (typeof ptoEnsureIncomingRequestColumns_ === 'function') {
        ptoEnsureIncomingRequestColumns_(reqSheet, requiredLastCol);
      } else {
        const maxCols = Number(reqSheet.getMaxColumns() || 0);
        if (requiredLastCol > maxCols) {
          reqSheet.insertColumnsAfter(maxCols, requiredLastCol - maxCols);
        }
      }
      if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
        ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowNum, adjusterName);
      }
      if (replacedExistingEntries.length) {
        while (workingRow.length < requiredLastCol) workingRow.push('');
        newCells.forEach(function(cellValue, idx) {
          workingRow[(startCol - 1) + idx] = cellValue;
        });
        if (typeof ptoAssertIncomingRowChangedCellsMatchAdjuster_ === 'function') {
          ptoAssertIncomingRowChangedCellsMatchAdjuster_(rowValues, workingRow, canonicalName, parseEntriesDetailed);
        }
        reqSheet.getRange(rowNum, 1, 1, workingRow.length).setValues([workingRow]);
      } else {
        if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
          newCells.forEach(function(cellValue) {
            ptoAssertIncomingCellMatchesAdjuster_(cellValue, canonicalName, parseEntriesDetailed);
          });
        }
        reqSheet.getRange(rowNum, startCol, 1, newCells.length).setValues([newCells]);
      }
      if (typeof ptoVerifyIncomingCells_ === 'function') {
        ptoVerifyIncomingCells_(reqSheet, rowNum, startCol, newCells);
      }
    } finally {
      if (autoLock && autoLockAcquired) {
        try { autoLock.releaseLock(); } catch (_) {}
      }
    }

    if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('managerSubmitRequest_autoApprove');
    else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    ptoWriteAuditEvent_({
      action: 'manager_auto_approved_request',
      targetAdjuster: adjusterName,
      targetDate: reqDateFormatted,
      requestType: typeValue,
      fromStatus: 'Pending',
      toStatus: 'Approved',
      source: 'manager.managerSubmitRequest',
      context: {
        payload: payload || {},
        requestedDates: businessDates.slice(),
        skippedDates: skippedDates.slice(),
        requestedDayCount: requestedDayCount,
        requestedUnits: requestedUnits,
        requestedHours: requestedHours,
        dayPortion: dayPortion,
        submittedAtIso: submittedAtIso,
        submittedMdy: submittedDateStr,
        earliestRequestedDateIso: earliestRequestedIso,
        latestRequestedDateIso: String(businessDates[businessDates.length - 1] || ''),
        noticeDaysToStart: noticeDaysToStart,
        replacedExistingCount: replacedExistingCount,
        approvedDateCount: autoApprovedResults.length,
        waitlistedDateCount: 0,
        pendingDateCount: 0,
        results: autoApprovedResults
      }
    });

    if (autoApprovedResults.length) {
      const emailRes = ptoSendApprovalManagerEmail_({
        ss: ss,
        source: 'manager',
        actorEmail: actorEmail,
        actorName: actorName,
        adjusterName: adjusterName,
        leaveType: typeValue,
        leaveTypeDisplay: typeValue,
        dates: autoApprovedResults.map(function(result) { return result.date; }),
        requestDetails: autoApprovedResults.map(function(result) {
          return {
            date: result && result.date,
            leaveTypeDisplay: String((result && result.type) || typeValue).trim() || typeValue
          };
        })
      });
      if (!emailRes || !emailRes.ok) {
        Logger.log('[managerSubmitRequest] Manager approval email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
      }
    }

    const response = ptoBuildWriteResponse_({
      ok: true,
      status: 'Approved',
      adjuster: adjusterName,
      date: reqDateFormatted,
      type: typeValue,
      occurrenceCreated: !!(occurrenceImpact && occurrenceImpact.createsOccurrence),
      occurrenceDelta: Number((occurrenceImpact && occurrenceImpact.deltaOccurrences) || 0),
      occurrenceProjectedCount: Number((occurrenceImpact && occurrenceImpact.projectedCount) || 0),
      occurrenceWarning: String((occurrenceImpact && occurrenceImpact.warning) || ''),
      occurrenceWarningThreshold: (occurrenceImpact && occurrenceImpact.warningThreshold != null)
        ? Number(occurrenceImpact.warningThreshold)
        : null,
      savedDateCount: businessDates.length,
      approvedDateCount: autoApprovedResults.length,
      waitlistedDateCount: 0,
      pendingDateCount: 0,
      replacedExistingCount: replacedExistingCount,
      replacedExistingEntries: replacedExistingEntries,
      skippedDateCount: skippedDates.length,
      requestedDateCount: uniqueDates.length,
      results: autoApprovedResults,
      delta: {
        action: 'request_approved',
        adjuster: adjusterName,
        dateMdy: reqDateFormatted,
        type: typeValue,
        status: 'Approved'
      },
      invalidateKeys: ['incoming_requests', 'manager_data', 'wfm_calendar']
    }, { clientTxnId: clientTxnId });
    response.meta = buildManagerWriteMeta(response.newDataVersion, 'fallback');
    return response;
  }

  const capacities = managerGetBucketCapacities_(ss);
  const evalCapacity = function(bucket, iso) {
    const bExact = capacities && capacities[bucket];
    const bNorm = capacities && capacities.__norm && capacities.__norm[normalizeBucket(bucket)];
    const b = bExact || bNorm;
    const g = capacities && capacities._GLOBAL;
    const hasOwn = function(obj, key) { return !!(obj && Object.prototype.hasOwnProperty.call(obj, key)); };

    let dateVal = null;
    if (iso) {
      if (b && b.dates && hasOwn(b.dates, iso)) dateVal = b.dates[iso];
      else if (g && g.dates && hasOwn(g.dates, iso)) dateVal = g.dates[iso];
    }
    if (dateVal != null) {
      if (typeof dateVal === 'string') {
        const low = dateVal.toLowerCase();
        if (low === 'closed') return { kind: 'closed' };
        if (low === 'waitlist') return { kind: 'waitlist' };
      } else if (typeof dateVal === 'number') {
        return dateVal > 0 ? { kind: 'numeric', value: dateVal } : { kind: 'closed' };
      }
    }

    if (iso) {
      const dateObj = managerParseDateInput_(iso);
      if (dateObj && !isNaN(dateObj)) {
        const dayName = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][dateObj.getDay()];
        let dayVal = null;
        if (b && b.weekdays && hasOwn(b.weekdays, dayName)) dayVal = b.weekdays[dayName];
        else if (g && g.weekdays && hasOwn(g.weekdays, dayName)) dayVal = g.weekdays[dayName];
        if (dayVal != null) {
          if (typeof dayVal === 'string') {
            const low = dayVal.toLowerCase();
            if (low === 'closed') return { kind: 'closed' };
            if (low === 'waitlist') return { kind: 'waitlist' };
          } else if (typeof dayVal === 'number') {
            return dayVal > 0 ? { kind: 'numeric', value: dayVal } : { kind: 'closed' };
          }
        }
      }
    }

    if (b && typeof b.default === 'number') return b.default > 0 ? { kind: 'numeric', value: b.default } : { kind: 'closed' };
    if (g && typeof g.default === 'number') return g.default > 0 ? { kind: 'numeric', value: g.default } : { kind: 'closed' };
    return { kind: 'no_config' };
  };
  const bucketMap = (typeof getAdjusterBucketMap_ === 'function') ? (getAdjusterBucketMap_(ss) || {}) : {};
  const adjusterIndex = (typeof wfmBuildAdjusterIndex_ === 'function') ? (wfmBuildAdjusterIndex_(ss) || {}) : {};
  const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
    ? ptoGetAvailabilityCountingRules_(ss)
    : { hasRules: false, rules: [], compiled: [] };
  let adjusterBucket = String(bucketMap[adjusterName] || '').trim();
  let adjusterDepartment = String((((adjusterIndex || {})[normalizePersonName(adjusterName)] || {}).department) || '').trim();
  if (!adjusterBucket) {
    try {
      const mgrData = getManagerAppData() || {};
      const exact = String(((mgrData.adjusterBuckets || {})[adjusterName] || '')).trim();
      if (exact) adjusterBucket = exact;
      const deptExact = String(((mgrData.adjusterDepartments || {})[adjusterName] || '')).trim();
      if (deptExact) adjusterDepartment = deptExact;
      if (!adjusterBucket) {
        const normTarget = normalizePersonName(adjusterName);
        const keys = Object.keys(mgrData.adjusterBuckets || {});
        for (let i = 0; i < keys.length; i++) {
          if (normalizePersonName(keys[i]) !== normTarget) continue;
          adjusterBucket = String((mgrData.adjusterBuckets || {})[keys[i]] || '').trim();
          const dept = String((mgrData.adjusterDepartments || {})[keys[i]] || '').trim();
          if (dept && !adjusterDepartment) adjusterDepartment = dept;
          if (adjusterBucket) break;
        }
      }
    } catch (_) {}
  }
  requestCountsAgainstAvailability = (typeof ptoCountsAgainstAvailability_ === 'function')
    ? ptoCountsAgainstAvailability_({
        rawType: typeValue,
        bucket: adjusterBucket,
        department: adjusterDepartment
      }, { ss: ss, rulesData: availabilityRulesData })
    : ((typeof ptoIsPtoUsageType_ === 'function') ? ptoIsPtoUsageType_(typeValue) : /^pto$/i.test(requestBaseType));
  requestCountsAgainstPto = managerCountsAgainstPto_(ss, typeValue, adjusterBucket, adjusterDepartment, {
    rulesData: availabilityRulesData,
    fallbackKind: managerNormalizeSummaryType_(typeValue)
  });
  const canApplyCapacity = !!adjusterBucket;
  const legacyCells = [];
  const results = [];
  let approvedDateCount = 0;
  let waitlistedDateCount = 0;
  let pendingDateCount = 0;
  let rowIndex = -1;
  let canonicalName = String(adjusterName || '').trim();
  let replacedExistingEntries = [];
  let replacedExistingCount = 0;

  const lock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
    ? ptoGetIncomingRequestWriteLock_()
    : ((typeof LockService !== 'undefined' && typeof LockService.getScriptLock === 'function')
        ? LockService.getScriptLock()
        : null);
  let lockAcquired = false;
  try {
    if (!lock) throw new Error('Unable to acquire Incoming Requests write lock.');
    for (let attempt = 0; attempt < 12; attempt++) {
      if (typeof lock.tryLock === 'function') {
        lockAcquired = lock.tryLock(5000);
      } else {
        lock.waitLock(5000);
        lockAcquired = true;
      }
      if (lockAcquired) break;
      Utilities.sleep(150);
    }
    if (!lockAcquired && typeof lock.waitLock === 'function') {
      try {
        lock.waitLock(30000);
        lockAcquired = true;
      } catch (_) {}
    }
    if (!lockAcquired) {
      throw new Error('Another PTO update is still in progress. Please retry in a moment.');
    }

    let allData = reqSheet.getDataRange().getValues();
    rowIndex = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
      ? (Number(ptoResolveVerifiedIncomingRowIndex_(ss, adjusterName, {
          reqSheet: reqSheet,
          lockAlreadyHeld: true
        }) || 0) - 1)
      : ((typeof ptoFindIncomingRowIndex_ === 'function') ? (ptoFindIncomingRowIndex_(ss, adjusterName) - 1) : -1);
    const targetNorm = normalizePersonName(adjusterName);
    if (rowIndex < 0 || rowIndex >= allData.length) rowIndex = -1;
    if (rowIndex === -1) {
      for (let i = 0; i < allData.length; i++) {
        const rawName = String((allData[i] && allData[i][0]) || '').trim();
        if (!rawName) continue;
        if (rawName === adjusterName || normalizePersonName(rawName) === targetNorm) {
          rowIndex = i;
          break;
        }
      }
    }
    if (rowIndex === -1 && typeof ptoSyncIncomingRequestsNames_ === 'function') {
      try { ptoSyncIncomingRequestsNames_(ss, { skipInvalidate: true, lockAlreadyHeld: true }); } catch (_) {}
      allData = reqSheet.getDataRange().getValues();
      for (let i = 0; i < allData.length; i++) {
        const rawName = String((allData[i] && allData[i][0]) || '').trim();
        if (!rawName) continue;
        if (rawName === adjusterName || normalizePersonName(rawName) === targetNorm) {
          rowIndex = i;
          break;
        }
      }
    }
    if (rowIndex === -1) {
      throw new Error('Unable to find adjuster row in Incoming Requests. Request writes to column A are blocked.');
    }
    const conflictRewrite = rewriteRowWithoutConflicts(allData[rowIndex], adjusterName);
    canonicalName = String(conflictRewrite.canonicalName || adjusterName).trim() || adjusterName;
    replacedExistingEntries = conflictRewrite.conflicts.slice();
    replacedExistingCount = Array.from(new Set(replacedExistingEntries.map(function(entry) {
      return String((entry && entry.dateIso) || '').trim();
    }).filter(Boolean))).length;
    if (replacedExistingEntries.length && !replaceExisting) {
      return buildConflictResponse(replacedExistingEntries);
    }
    if (replacedExistingEntries.length) {
      allData[rowIndex] = conflictRewrite.rowValues.slice();
    }
    const heldByBucketDate = Object.create(null);
    const heldHalfDaySidesByBucketDate = Object.create(null);
    const waitlistSeqByBucketDate = Object.create(null);
    const approvedAnyByAdjusterDate = Object.create(null);
    const approvedPtoByAdjusterDate = Object.create(null);

    for (let r = 0; r < allData.length; r++) {
      const row = allData[r] || [];
      const rowAdjuster = String(row[0] || '').trim();
      if (!rowAdjuster) continue;
      const rowBucket = String(bucketMap[rowAdjuster] || '').trim();
      if (!rowBucket) continue;
      const rowDepartment = String((((adjusterIndex || {})[normalizePersonName(rowAdjuster)] || {}).department) || '').trim();
      for (let c = 1; c < row.length; c++) {
        const entries = parseEntriesDetailed(row[c], rowAdjuster);
        if (!entries.length) continue;
        entries.forEach(function(entry) {
          const iso = managerDateToIso_(entry.dateMdy);
          if (!iso) return;
          const key = `${rowBucket}|${iso}`;
          const statusText = String(entry.status || '').trim();
          const weightForEntry = /half|partial|0\.5/i.test(String(entry.type || '')) ? 0.5 : 1;
          const entryCountsAgainstAvailability = (typeof ptoCountsAgainstAvailability_ === 'function')
            ? ptoCountsAgainstAvailability_({
                rawType: String(entry.type || ''),
                bucket: rowBucket,
                department: rowDepartment
              }, { ss: ss, rulesData: availabilityRulesData })
            : ((typeof ptoIsPtoUsageType_ === 'function') ? ptoIsPtoUsageType_(entry.type) : /^pto$/i.test(String(entry.type || '')));
          if (/^(Approved|Pending)$/i.test(statusText) && entryCountsAgainstAvailability) {
            heldByBucketDate[key] = Number(heldByBucketDate[key] || 0) + weightForEntry;
            if (weightForEntry === 0.5) {
              if (!heldHalfDaySidesByBucketDate[key]) heldHalfDaySidesByBucketDate[key] = { AM: 0, PM: 0 };
              const side = parseHalfDaySide(entry.type || '');
              if (side === 'AM' || side === 'PM') {
                heldHalfDaySidesByBucketDate[key][side] = Number(heldHalfDaySidesByBucketDate[key][side] || 0) + 0.5;
              }
            }
          }
          if (/^Approved$/i.test(statusText) && normalizePersonName(rowAdjuster) === normalizePersonName(adjusterName)) {
            const approvedKey = String(iso || '');
            approvedAnyByAdjusterDate[approvedKey] = Math.max(Number(approvedAnyByAdjusterDate[approvedKey] || 0), Number(weightForEntry || 0));
            if (managerCountsAgainstPto_(ss, String(entry.type || ''), rowBucket, rowDepartment, {
              rulesData: availabilityRulesData,
              fallbackKind: managerNormalizeSummaryType_(entry.type)
            })) {
              approvedPtoByAdjusterDate[approvedKey] = Math.max(Number(approvedPtoByAdjusterDate[approvedKey] || 0), Number(weightForEntry || 0));
            }
          }
          const rank = getWaitlistRank(statusText);
          if (rank > 0 && entryCountsAgainstAvailability) {
            waitlistSeqByBucketDate[key] = Math.max(Number(waitlistSeqByBucketDate[key] || 0), rank);
          }
        });
      }
    }

    const approvedTotalsByYear = Object.create(null);
    Object.keys(approvedAnyByAdjusterDate).forEach(function(isoKey) {
      const yearKey = String(isoKey || '').slice(0, 4);
      if (!yearKey) return;
      approvedTotalsByYear[yearKey] = Number(approvedTotalsByYear[yearKey] || 0) + Number(approvedAnyByAdjusterDate[isoKey] || 0);
    });
    const approvedPtoTotalsByYear = Object.create(null);
    Object.keys(approvedPtoByAdjusterDate).forEach(function(isoKey) {
      const yearKey = String(isoKey || '').slice(0, 4);
      if (!yearKey) return;
      approvedPtoTotalsByYear[yearKey] = Number(approvedPtoTotalsByYear[yearKey] || 0) + Number(approvedPtoByAdjusterDate[isoKey] || 0);
    });
    const projectedPtoTotalsByYear = Object.create(null);
    Object.keys(approvedPtoTotalsByYear).forEach(function(yearKey) {
      projectedPtoTotalsByYear[yearKey] = Number(approvedPtoTotalsByYear[yearKey] || 0);
    });

    businessDates.forEach(function(iso) {
      const d = managerParseDateInput_(iso);
      const mdy = Utilities.formatDate(d, Session.getScriptTimeZone(), 'M/d/yyyy');
      let status = 'Approved';
      const requestYear = String(iso || '').slice(0, 4);
      if (!forceAutoApproveByType && requestCountsAgainstPto && requestYear &&
          ptoExceedsAutoApprovalLimit_(projectedPtoTotalsByYear[requestYear], requestWeight, managerAutoApprovalLimit)) {
        status = 'Pending';
        pendingDateCount++;
        const usedKey = `${adjusterBucket}|${iso}`;
        if (canApplyCapacity && requestCountsAgainstAvailability) {
          const used = Number(heldByBucketDate[usedKey] || 0);
          heldByBucketDate[usedKey] = used + requestWeight;
          if (requestWeight === 0.5) {
            if (!heldHalfDaySidesByBucketDate[usedKey]) heldHalfDaySidesByBucketDate[usedKey] = { AM: 0, PM: 0 };
            if (inferredHalfSide === 'AM' || inferredHalfSide === 'PM') {
              heldHalfDaySidesByBucketDate[usedKey][inferredHalfSide] = Number(heldHalfDaySidesByBucketDate[usedKey][inferredHalfSide] || 0) + 0.5;
            }
          }
        }
      }
      if (status === 'Pending') {
        legacyCells.push(`${adjusterName}.${mdy}.${typeValue}.${submittedDateStr}.${status}`);
        results.push({
          date: iso,
          status: status,
          type: typeValue,
          countsAgainstAvailability: !!requestCountsAgainstAvailability,
          countsAgainstPto: !!requestCountsAgainstPto
        });
        return;
      }
      if (forceAutoApproveByType) {
        status = 'Approved';
        approvedDateCount++;
        if (requestCountsAgainstPto && requestYear) {
          projectedPtoTotalsByYear[requestYear] = ptoProjectedApprovedUnits_(projectedPtoTotalsByYear[requestYear], requestWeight);
        }
        legacyCells.push(`${adjusterName}.${mdy}.${typeValue}.${submittedDateStr}.${status}`);
        results.push({
          date: iso,
          status: status,
          type: typeValue,
          countsAgainstAvailability: !!requestCountsAgainstAvailability,
          countsAgainstPto: !!requestCountsAgainstPto
        });
        return;
      }
      if (canApplyCapacity && requestCountsAgainstAvailability) {
        const usedKey = `${adjusterBucket}|${iso}`;
        const capInfo = evalCapacity(adjusterBucket, iso);
        const capValue = capInfo.kind === 'numeric' ? Number(capInfo.value || 0) : 0;
        const used = Number(heldByBucketDate[usedKey] || 0);
        const remaining = capValue - used;
        const hasWaitlistAhead = Number(waitlistSeqByBucketDate[usedKey] || 0) > 0;
        if (hasWaitlistAhead) {
          const nextRank = Number(waitlistSeqByBucketDate[usedKey] || 0) + 1;
          waitlistSeqByBucketDate[usedKey] = nextRank;
          status = `Waitlist${nextRank}`;
          waitlistedDateCount++;
        } else if (capInfo.kind === 'numeric' && remaining >= requestWeight) {
          if (requestWeight === 0.5) {
            const sideState = heldHalfDaySidesByBucketDate[usedKey] || { AM: 0, PM: 0 };
            const onlySide = inferAvailableHalfDaySide(sideState);
            if (onlySide && inferredHalfSide && inferredHalfSide !== onlySide) {
              throw new Error(`Only ${onlySide} is available for half-day time off on ${mdy}.`);
            }
          }
          status = 'Approved';
          approvedDateCount++;
          if (requestCountsAgainstPto && requestYear) {
            projectedPtoTotalsByYear[requestYear] = ptoProjectedApprovedUnits_(projectedPtoTotalsByYear[requestYear], requestWeight);
          }
          heldByBucketDate[usedKey] = used + requestWeight;
          if (requestWeight === 0.5) {
            if (!heldHalfDaySidesByBucketDate[usedKey]) heldHalfDaySidesByBucketDate[usedKey] = { AM: 0, PM: 0 };
            if (inferredHalfSide === 'AM' || inferredHalfSide === 'PM') {
              heldHalfDaySidesByBucketDate[usedKey][inferredHalfSide] = Number(heldHalfDaySidesByBucketDate[usedKey][inferredHalfSide] || 0) + 0.5;
            }
          }
        } else {
          const nextRank = Number(waitlistSeqByBucketDate[usedKey] || 0) + 1;
          waitlistSeqByBucketDate[usedKey] = nextRank;
          status = `Waitlist${nextRank}`;
          waitlistedDateCount++;
        }
      } else {
        status = 'Approved';
        approvedDateCount++;
        if (requestCountsAgainstPto && requestYear) {
          projectedPtoTotalsByYear[requestYear] = ptoProjectedApprovedUnits_(projectedPtoTotalsByYear[requestYear], requestWeight);
        }
      }
      legacyCells.push(`${adjusterName}.${mdy}.${typeValue}.${submittedDateStr}.${status}`);
      results.push({
        date: iso,
        status: status,
        type: typeValue,
        countsAgainstAvailability: !!requestCountsAgainstAvailability,
        countsAgainstPto: !!requestCountsAgainstPto
      });
    });

    {
      const originalRow = allData[rowIndex].slice();
      const rowData = originalRow.slice();
      rowData[0] = canonicalName;
      const canonicalCells = legacyCells.map(function(cellValue) {
        const cleanCellValue = (typeof ptoSanitizeIncomingRequestCellForWrite_ === 'function')
          ? ptoSanitizeIncomingRequestCellForWrite_(cellValue)
          : String(cellValue || '').trim();
        return (typeof ptoCanonicalizeIncomingRequestCellAdjuster_ === 'function')
          ? ptoCanonicalizeIncomingRequestCellAdjuster_(cleanCellValue, canonicalName)
          : cleanCellValue;
      });
      const startCol = (typeof ptoFindIncomingAppendColumn_ === 'function')
        ? ptoFindIncomingAppendColumn_(rowData)
        : Math.max(rowData.length + 1, 2);
      const requiredLastCol = startCol + canonicalCells.length - 1;
      if (typeof ptoEnsureIncomingRequestColumns_ === 'function') {
        ptoEnsureIncomingRequestColumns_(reqSheet, requiredLastCol);
      } else {
        const maxCols = Number(reqSheet.getMaxColumns() || 0);
        if (requiredLastCol > maxCols && typeof reqSheet.insertColumnsAfter === 'function') {
          reqSheet.insertColumnsAfter(maxCols, requiredLastCol - maxCols);
        }
      }
      if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
        ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowIndex + 1, adjusterName);
      }
      if (replacedExistingEntries.length) {
        while (rowData.length < requiredLastCol) rowData.push('');
        canonicalCells.forEach(function(cellValue, idx) {
          rowData[(startCol - 1) + idx] = cellValue;
        });
        if (typeof ptoAssertIncomingRowChangedCellsMatchAdjuster_ === 'function') {
          ptoAssertIncomingRowChangedCellsMatchAdjuster_(originalRow, rowData, canonicalName, parseEntriesDetailed);
        }
        reqSheet.getRange(rowIndex + 1, 1, 1, rowData.length).setValues([rowData]);
      } else {
        if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
          canonicalCells.forEach(function(cellValue) {
            ptoAssertIncomingCellMatchesAdjuster_(cellValue, canonicalName, parseEntriesDetailed);
          });
        }
        reqSheet.getRange(rowIndex + 1, startCol, 1, canonicalCells.length).setValues([canonicalCells]);
      }
      if (typeof ptoVerifyIncomingCells_ === 'function') {
        ptoVerifyIncomingCells_(reqSheet, rowIndex + 1, startCol, canonicalCells);
      }
    }
  } finally {
    if (lock && lockAcquired) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }

  const statusSet = Array.from(new Set(results.map(function(r) { return String((r && r.status) || '').trim(); }).filter(Boolean)));
  const overallStatus = statusSet.length === 1
    ? statusSet[0]
    : ((waitlistedDateCount > 0 || pendingDateCount > 0) ? 'Mixed' : 'Approved');
  const auditAction = (waitlistedDateCount > 0 || pendingDateCount > 0) ? 'manager_request_submitted' : 'manager_auto_approved_request';
  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('managerSubmitRequest');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  ptoWriteAuditEvent_({
    action: auditAction,
    targetAdjuster: adjusterName,
    targetDate: reqDateFormatted,
    requestType: typeValue,
    fromStatus: 'Pending',
    toStatus: overallStatus,
    source: 'manager.managerSubmitRequest',
    context: {
      payload: payload || {},
      requestedDates: businessDates.slice(),
      skippedDates: skippedDates.slice(),
      requestedDayCount: requestedDayCount,
      requestedUnits: requestedUnits,
      requestedHours: requestedHours,
      dayPortion: dayPortion,
      submittedAtIso: submittedAtIso,
      submittedMdy: submittedDateStr,
      earliestRequestedDateIso: earliestRequestedIso,
      latestRequestedDateIso: String(businessDates[businessDates.length - 1] || ''),
      noticeDaysToStart: noticeDaysToStart,
      replacedExistingCount: replacedExistingCount,
      approvedDateCount: approvedDateCount,
      waitlistedDateCount: waitlistedDateCount,
      pendingDateCount: pendingDateCount,
      results: results
    }
  });
  const approvedEmailDetails = results
    .filter(function(result) { return String((result && result.status) || '').trim() === 'Approved'; })
    .map(function(result) {
      return {
        date: String((result && result.date) || '').trim(),
        leaveTypeDisplay: String((result && result.type) || typeValue).trim() || typeValue
      };
    })
    .filter(function(detail) { return !!detail.date; });
  if (approvedEmailDetails.length) {
    const emailRes = ptoSendApprovalManagerEmail_({
      ss: ss,
      source: 'manager',
      actorEmail: actorEmail,
      actorName: actorName,
      adjusterName: adjusterName,
      leaveType: typeValue,
      leaveTypeDisplay: typeValue,
      dates: approvedEmailDetails.map(function(detail) { return detail.date; }),
      requestDetails: approvedEmailDetails
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[managerSubmitRequest] Manager approval email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
  }
  const waitlistedEmailDetails = results
    .filter(function(result) { return /^Waitlist(?:ed)?/i.test(String((result && result.status) || '').trim()); })
    .map(function(result) {
      return {
        date: String((result && result.date) || '').trim(),
        leaveTypeDisplay: String((result && result.type) || typeValue).trim() || typeValue
      };
    })
    .filter(function(detail) { return !!detail.date; });
  if (waitlistedEmailDetails.length) {
    const emailRes = ptoSendWaitlistedManagerEmail_({
      ss: ss,
      source: 'manager',
      actorEmail: actorEmail,
      actorName: actorName,
      adjusterName: adjusterName,
      leaveType: typeValue,
      leaveTypeDisplay: typeValue,
      dates: waitlistedEmailDetails.map(function(detail) { return detail.date; }),
      requestDetails: waitlistedEmailDetails
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[managerSubmitRequest] Manager waitlist email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
  }
  const response = ptoBuildWriteResponse_({
    ok: true,
    status: overallStatus,
    adjuster: adjusterName,
    date: reqDateFormatted,
    type: typeValue,
    occurrenceCreated: !!(occurrenceImpact && occurrenceImpact.createsOccurrence),
    occurrenceDelta: Number((occurrenceImpact && occurrenceImpact.deltaOccurrences) || 0),
    occurrenceProjectedCount: Number((occurrenceImpact && occurrenceImpact.projectedCount) || 0),
    occurrenceWarning: String((occurrenceImpact && occurrenceImpact.warning) || ''),
    occurrenceWarningThreshold: (occurrenceImpact && occurrenceImpact.warningThreshold != null)
      ? Number(occurrenceImpact.warningThreshold)
      : null,
    replacedExistingCount: replacedExistingCount,
    replacedExistingEntries: replacedExistingEntries,
    savedDateCount: businessDates.length,
    approvedDateCount: approvedDateCount,
    waitlistedDateCount: waitlistedDateCount,
    pendingDateCount: pendingDateCount,
    skippedDateCount: skippedDates.length,
    requestedDateCount: uniqueDates.length,
    results: results,
    delta: {
      action: (waitlistedDateCount > 0 || pendingDateCount > 0) ? 'request_submitted' : 'request_approved',
      adjuster: adjusterName,
      dateMdy: reqDateFormatted,
      type: typeValue,
      status: overallStatus
    },
    invalidateKeys: ['incoming_requests', 'manager_data', 'wfm_calendar']
  }, { clientTxnId: clientTxnId });
  response.meta = buildManagerWriteMeta(response.newDataVersion, 'fallback');
  return response;
}

function managerDenySummaryRequest(payload) {
  const auth = ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const ss = getConfiguredSpreadsheet_();
  const actorEmail = String((auth && auth.email) || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const actorName = ptoResolveManagerStatusActorName_(ss, actorEmail);
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');

  const adjusterName = String(payload && payload.adjusterName || '').trim();
  const dateIsoRaw = String(payload && payload.dateIso || '').trim();
  const rawType = String(payload && payload.type || '').trim();
  const reason = String(payload && payload.reason || '').trim();
  if (!adjusterName || !dateIsoRaw || !rawType) throw new Error('Adjuster, date, and type are required.');
  if (!reason) throw new Error('Denial reason is required.');

  const targetDate = managerParseDateInput_(dateIsoRaw);
  if (!targetDate || isNaN(targetDate)) throw new Error('Invalid request date.');
  targetDate.setHours(0, 0, 0, 0);
  const targetIso = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const targetAdjusterNorm = managerNormalizeRosterPersonKey_(adjusterName);
  const resolvedTypeMemo = Object.create(null);

  const parseEntries = (typeof wfmParseIncomingRequestCellDetailed_ === 'function')
    ? wfmParseIncomingRequestCellDetailed_
    : function(rawCell, defaultAdjuster) {
      const parsed = [];
      const raw = String(rawCell || '').trim();
      if (!raw || raw.indexOf('.') < 0) return parsed;
      const chunks = raw.split('|').map(function(s) { return String(s || '').trim(); }).filter(Boolean);
      const source = chunks.length ? chunks : [raw];
      const re = /^(?:([A-Za-z][A-Za-z'\-]*(?:\s+[A-Za-z][A-Za-z'\-]*)*)\.)?(\d{1,2}\/\d{1,2}\/\d{4})\.([^.]*)\.(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)(?:\.(.*))?$/i;
      source.forEach(function(chunk, idx) {
        const m = chunk.match(re);
        if (!m) return;
        parsed.push({
          entryIndex: idx,
          adjuster: String(m[1] || defaultAdjuster || '').trim(),
          dateMdy: String(m[2] || '').trim(),
          type: String(m[3] || '').trim() || 'PTO',
          submittedMdy: String(m[4] || '').trim(),
          status: String(m[5] || '').trim(),
          srDirectorName: String(m[6] || '').trim()
        });
      });
      return parsed;
    };
  const formatEntries = (typeof wfmFormatIncomingRequestCellDetailed_ === 'function')
    ? wfmFormatIncomingRequestCellDetailed_
    : function(entries, adjuster) {
      const name = String(adjuster || '').trim();
      return (entries || []).map(function(e) {
        const dateMdy = String((e && e.dateMdy) || '').trim();
        const type = String((e && e.type) || 'PTO').trim() || 'PTO';
        const submittedMdy = String((e && e.submittedMdy) || '').trim();
        const status = String((e && e.status) || '').trim();
        const srDirectorName = String((e && e.srDirectorName) || '').trim();
        const srSuffix = (status.toLowerCase() === 'approved' && srDirectorName) ? ('.' + srDirectorName) : '';
        return name + '.' + dateMdy + '.' + type + '.' + submittedMdy + '.' + status + srSuffix;
      }).join(' | ');
    };

  const allData = reqSheet.getDataRange().getValues();
  let rowIndex = -1;
  for (let r = 0; r < allData.length; r++) {
    const rowAdjuster = String((allData[r] && allData[r][0]) || '').trim();
    if (!rowAdjuster) continue;
    if (managerNormalizeRosterPersonKey_(rowAdjuster) === targetAdjusterNorm) {
      rowIndex = r;
      break;
    }
  }
  if (rowIndex < 0) throw new Error('Adjuster row not found in Incoming Requests.');
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowIndex + 1, adjusterName);
  }

  const row = allData[rowIndex] || [];
  const canonicalAdjuster = String(row[0] || adjusterName).trim() || adjusterName;
  let matched = null;
  for (let c = 1; c < row.length; c++) {
    const entries = parseEntries(row[c], canonicalAdjuster);
    if (!entries.length) continue;
    for (let i = 0; i < entries.length; i++) {
      const entry = entries[i] || {};
      const entryStatus = String(entry.status || '').trim();
      if (!/^(Approved|Pending|Waitlist(?:ed)?\d*)$/i.test(entryStatus)) continue;
      const entryDate = managerParseDateInput_(entry.dateMdy);
      if (!entryDate || isNaN(entryDate)) continue;
      entryDate.setHours(0, 0, 0, 0);
      const entryIso = Utilities.formatDate(entryDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (entryIso !== targetIso) continue;
      if (!managerSummaryTypeMatches_(ss, entry.type, rawType, resolvedTypeMemo)) continue;
      matched = { colIndex: c, entryIndex: i, entries: entries, entryIso: entryIso };
      break;
    }
    if (matched) break;
  }
  if (!matched) throw new Error('Matching approved/pending request entry was not found.');

  const current = matched.entries[matched.entryIndex] || {};
  const fromStatus = String(current.status || '').trim() || 'Approved';
  current.status = 'Denied';
  current.srDirectorName = '';
  const rebuilt = formatEntries(matched.entries, canonicalAdjuster);
  if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
    ptoAssertIncomingCellMatchesAdjuster_(rebuilt, canonicalAdjuster, parseEntries);
  }
  const targetRange = reqSheet.getRange(rowIndex + 1, matched.colIndex + 1);
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowIndex + 1, adjusterName);
  }
  targetRange.setValue(rebuilt);
  if (typeof wfmUpsertIncomingDecisionNote_ === 'function') {
    try {
      wfmUpsertIncomingDecisionNote_(targetRange, {
        adjuster: adjusterName,
        dateMdy: String(current.dateMdy || ''),
        type: String(current.type || rawType || 'PTO'),
        submittedMdy: String(current.submittedMdy || ''),
        decision: 'Denied',
        srDirectorName: '',
        reason: reason,
        decidedBy: String(Session.getActiveUser().getEmail() || '').trim(),
        decidedAtIso: new Date().toISOString()
      });
    } catch (_) {}
  }

  ptoWriteAuditEvent_({
    action: 'manager_summary_request_denied',
    targetAdjuster: adjusterName,
    targetDate: String(current.dateMdy || ''),
    requestType: String(current.type || ''),
    fromStatus: fromStatus,
    toStatus: 'Denied',
    reason: reason,
    source: 'manager.managerDenySummaryRequest',
    context: {
      reason: reason,
      dateIso: matched.entryIso,
      submittedMdy: String(current.submittedMdy || '')
    }
  });

  try {
    ptoSendDeniedManagerEmail_({
      ss: ss,
      source: 'manager',
      actorEmail: actorEmail,
      actorName: actorName,
      adjusterName: adjusterName,
      leaveType: String(current.type || rawType || 'PTO'),
      leaveTypeDisplay: String(current.type || rawType || 'PTO'),
      dates: [matched.entryIso]
    });
  } catch (_) {}

  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('managerDenyRequest');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  return {
    ok: true,
    adjuster: adjusterName,
    dateIso: matched.entryIso,
    type: String(current.type || rawType || 'PTO'),
    status: 'Denied',
    reason: reason
  };
}

function managerSummaryNormalizeType_(value) {
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/\s+/g, ' ')
    .replace(/\s*\(.*?\)\s*/g, ' ')
    .replace(/\s*-\s*previously waitlisted.*$/i, '')
    .trim();
}

function managerSummaryTypeMatches_(ss, entryType, targetType, memo) {
  const targetNorm = managerSummaryNormalizeType_(targetType);
  const entryNorm = managerSummaryNormalizeType_(entryType);
  if (!targetNorm) return !entryNorm;
  if (entryNorm === targetNorm) return true;
  const workbook = ss || getConfiguredSpreadsheet_();
  const callOffTypeSet = getCallOffTypeSet_(workbook);
  const resolvedEntryType = coerceIncomingTypeWithCallOffTypes_(entryType || 'PTO', callOffTypeSet, memo);
  return managerSummaryNormalizeType_(resolvedEntryType) === targetNorm;
}

function managerSummaryEntryHelpers_() {
  const parseEntries = (typeof wfmParseIncomingRequestCellDetailed_ === 'function')
    ? wfmParseIncomingRequestCellDetailed_
    : function(rawCell, defaultAdjuster) {
      const parsed = [];
      const raw = String(rawCell || '').trim();
      if (!raw || raw.indexOf('.') < 0) return parsed;
      const chunks = raw.split('|').map(function(s) { return String(s || '').trim(); }).filter(Boolean);
      const source = chunks.length ? chunks : [raw];
      const re = /^(?:([A-Za-z][A-Za-z'\-]*(?:\s+[A-Za-z][A-Za-z'\-]*)*)\.)?(\d{1,2}\/\d{1,2}\/\d{4})\.([^.]*)\.(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)(?:\.(.*))?$/i;
      source.forEach(function(chunk, idx) {
        const m = chunk.match(re);
        if (!m) return;
        parsed.push({
          entryIndex: idx,
          adjuster: String(m[1] || defaultAdjuster || '').trim(),
          dateMdy: String(m[2] || '').trim(),
          type: String(m[3] || '').trim() || 'PTO',
          submittedMdy: String(m[4] || '').trim(),
          status: String(m[5] || '').trim(),
          srDirectorName: String(m[6] || '').trim()
        });
      });
      return parsed;
    };
  const formatEntries = (typeof wfmFormatIncomingRequestCellDetailed_ === 'function')
    ? wfmFormatIncomingRequestCellDetailed_
    : function(entries, adjuster) {
      const name = String(adjuster || '').trim();
      return (entries || []).map(function(e) {
        const dateMdy = String((e && e.dateMdy) || '').trim();
        const type = String((e && e.type) || 'PTO').trim() || 'PTO';
        const submittedMdy = String((e && e.submittedMdy) || '').trim();
        const status = String((e && e.status) || '').trim();
        const srDirectorName = String((e && e.srDirectorName) || '').trim();
        const srSuffix = (status.toLowerCase() === 'approved' && srDirectorName) ? ('.' + srDirectorName) : '';
        return name + '.' + dateMdy + '.' + type + '.' + submittedMdy + '.' + status + srSuffix;
      }).join(' | ');
    };
  return { parseEntries: parseEntries, formatEntries: formatEntries };
}

function managerFindSummaryRequestMatch_(allData, adjusterName, dateIsoRaw, rawType, allowedStatuses) {
  const ss = getConfiguredSpreadsheet_();
  const data = Array.isArray(allData) ? allData : [];
  const targetDate = managerParseDateInput_(dateIsoRaw);
  if (!targetDate || isNaN(targetDate)) throw new Error('Invalid request date.');
  targetDate.setHours(0, 0, 0, 0);
  const targetIso = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const targetAdjusterNorm = managerNormalizeRosterPersonKey_(adjusterName);
  const helpers = managerSummaryEntryHelpers_();
  const allowed = Array.isArray(allowedStatuses) && allowedStatuses.length
    ? allowedStatuses.map(function(v) { return String(v || '').trim().toLowerCase(); })
    : null;
  const resolvedTypeMemo = Object.create(null);

  let rowIndex = -1;
  for (let r = 0; r < data.length; r++) {
    const rowAdjuster = String((data[r] && data[r][0]) || '').trim();
    if (!rowAdjuster) continue;
    if (managerNormalizeRosterPersonKey_(rowAdjuster) === targetAdjusterNorm) {
      rowIndex = r;
      break;
    }
  }
  if (rowIndex < 0) throw new Error('Adjuster row not found in Incoming Requests.');

  const row = data[rowIndex] || [];
  const canonicalAdjuster = String(row[0] || adjusterName).trim() || String(adjusterName || '').trim();
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(data, rowIndex + 1, adjusterName);
  }
  for (let c = 1; c < row.length; c++) {
    const entries = helpers.parseEntries(row[c], canonicalAdjuster);
    if (!entries.length) continue;
    for (let i = 0; i < entries.length; i++) {
      const entry = entries[i] || {};
      const status = String(entry.status || '').trim().toLowerCase();
      if (allowed && allowed.indexOf(status) < 0) {
        const allowWaitlistPrefix = allowed.indexOf('waitlist*') >= 0;
        if (!(allowWaitlistPrefix && status.indexOf('waitlist') === 0)) continue;
      }
      const entryDate = managerParseDateInput_(entry.dateMdy);
      if (!entryDate || isNaN(entryDate)) continue;
      entryDate.setHours(0, 0, 0, 0);
      const entryIso = Utilities.formatDate(entryDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (entryIso !== targetIso) continue;
      if (!managerSummaryTypeMatches_(ss, entry.type, rawType, resolvedTypeMemo)) continue;
      return {
        rowIndex: rowIndex,
        rowNum: rowIndex + 1,
        row: row,
        colIndex: c,
        colNum: c + 1,
        entryIndex: i,
        entryIso: entryIso,
        entries: entries,
        entry: entry,
        canonicalAdjuster: canonicalAdjuster
      };
    }
  }
  throw new Error('Matching request entry was not found.');
}

function managerCancelSummaryRequest(payload) {
  const auth = ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const ss = getConfiguredSpreadsheet_();
  const actorEmail = String((auth && auth.email) || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const actorName = ptoResolveManagerStatusActorName_(ss, actorEmail);
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');

  const adjusterName = String(payload && payload.adjusterName || '').trim();
  const dateIsoRaw = String(payload && payload.dateIso || '').trim();
  const rawType = String(payload && payload.type || '').trim();
  if (!adjusterName || !dateIsoRaw || !rawType) throw new Error('Adjuster, date, and type are required.');

  const allData = reqSheet.getDataRange().getValues();
  const matched = managerFindSummaryRequestMatch_(allData, adjusterName, dateIsoRaw, rawType, ['approved', 'pending', 'waitlisted', 'waitlist*']);
  const helpers = managerSummaryEntryHelpers_();
  const current = matched.entry || {};
  const fromStatus = String(current.status || '').trim() || 'Approved';
  current.status = 'Cancelled';
  current.srDirectorName = '';
  const rebuilt = helpers.formatEntries(matched.entries, matched.canonicalAdjuster);
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(reqSheet, matched.rowNum, adjusterName);
  }
  if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
    ptoAssertIncomingCellMatchesAdjuster_(rebuilt, matched.canonicalAdjuster, helpers.parseEntries);
  }
  reqSheet.getRange(matched.rowNum, matched.colNum).setValue(rebuilt);

  ptoWriteAuditEvent_({
    action: 'manager_summary_request_cancelled',
    targetAdjuster: matched.canonicalAdjuster,
    targetDate: String(current.dateMdy || ''),
    requestType: String(current.type || rawType || 'PTO'),
    fromStatus: fromStatus,
    toStatus: 'Cancelled',
    source: 'manager.managerCancelSummaryRequest',
    context: {
      dateIso: matched.entryIso,
      submittedMdy: String(current.submittedMdy || '')
    }
  });

  try {
    ptoSendCancelledManagerEmail_({
      ss: ss,
      source: 'manager',
      actorEmail: actorEmail,
      actorName: actorName,
      adjusterName: matched.canonicalAdjuster,
      leaveType: String(current.type || rawType || 'PTO'),
      leaveTypeDisplay: String(current.type || rawType || 'PTO'),
      dates: [matched.entryIso],
      requestDetails: [{
        date: matched.entryIso,
        leaveTypeDisplay: String(current.type || rawType || 'PTO')
      }]
    });
  } catch (_) {}

  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('managerCancelRequest');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  if (typeof wfmPromoteWaitlistedAfterCapacityChange_ === 'function') {
    try { wfmPromoteWaitlistedAfterCapacityChange_(ss); } catch (_) {}
  }
  return {
    ok: true,
    adjuster: matched.canonicalAdjuster,
    dateIso: matched.entryIso,
    type: String(current.type || rawType || 'PTO'),
    status: 'Cancelled'
  };
}

function managerEditSummaryRequest(payload) {
  ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const ss = getConfiguredSpreadsheet_();
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');

  const original = (payload && payload.original && typeof payload.original === 'object') ? payload.original : {};
  const updated = (payload && payload.updated && typeof payload.updated === 'object') ? payload.updated : {};
  const originalAdjuster = String(original.adjusterName || '').trim();
  const originalDateIso = String(original.dateIso || '').trim();
  const originalType = String(original.type || '').trim();
  const nextAdjuster = String(updated.adjusterName || '').trim();
  const nextDateIso = String(updated.dateIso || '').trim();
  const nextBaseType = String(updated.type || '').trim();
  let nextSubtype = String(updated.subtype || '').trim();
  const nextHalfDay = String(updated.halfDay || '').trim().toUpperCase();
  if (!originalAdjuster || !originalDateIso || !originalType) throw new Error('Original request details are required.');
  if (!nextAdjuster || !nextDateIso || !nextBaseType) throw new Error('Updated request details are required.');

  const nextDate = managerParseDateInput_(nextDateIso);
  if (!nextDate || isNaN(nextDate)) throw new Error('Updated request date is invalid.');
  const nextIso = Utilities.formatDate(nextDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const holidayIsoSet = managerGetHolidayIsoSet_(ss);
  if (!managerIsBusinessIso_(nextIso, holidayIsoSet)) throw new Error('Updated request date must be a business day.');
  const approvalCriteria = (typeof ptoGetApprovalCriteria_ === 'function')
    ? (ptoGetApprovalCriteria_(ss) || {})
    : {};
  const noRequestsAfterIso = String(approvalCriteria.noRequestsAfterIso || '').trim();
  if (noRequestsAfterIso && nextIso > noRequestsAfterIso) {
    const isOpenHolidayBidDate = (typeof hbIsOpenHolidayBidDate_ === 'function') && hbIsOpenHolidayBidDate_(ss, nextDate);
    if (!isOpenHolidayBidDate) {
      throw new Error(
        'Requests are not allowed after ' +
        noRequestsAfterIso +
        '. Remove: ' +
        Utilities.formatDate(nextDate, Session.getScriptTimeZone(), 'M/d/yyyy')
      );
    }
  }

  const isHalfDayType = /half|partial|0\.5/i.test(nextBaseType);
  if (nextHalfDay && !nextSubtype) nextSubtype = nextHalfDay;
  let nextTypeValue = nextSubtype ? (nextBaseType + ' - ' + nextSubtype) : nextBaseType;
  if (nextHalfDay && !/half|partial|0\.5/i.test(nextTypeValue)) {
    nextTypeValue = nextTypeValue + ' - Partial Day (' + nextHalfDay + ')';
  }

  const allData = reqSheet.getDataRange().getValues();
  const originalMatch = managerFindSummaryRequestMatch_(allData, originalAdjuster, originalDateIso, originalType, []);
  const helpers = managerSummaryEntryHelpers_();
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(reqSheet, originalMatch.rowNum, originalMatch.canonicalAdjuster);
  }
  const current = originalMatch.entry || {};
  const status = String(current.status || '').trim() || 'Approved';
  const submittedMdy = String(current.submittedMdy || '').trim();
  const srDirectorName = status.toLowerCase() === 'approved' ? String(current.srDirectorName || '').trim() : '';
  const nextDateMdy = Utilities.formatDate(nextDate, Session.getScriptTimeZone(), 'M/d/yyyy');

  const targetRowNum = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
    ? Number(ptoResolveVerifiedIncomingRowIndex_(ss, nextAdjuster, { reqSheet: reqSheet }) || 0)
    : managerFindIncomingAdjusterRowNum_(reqSheet, nextAdjuster, managerNormalizeRosterPersonKey_(nextAdjuster));
  if (!(targetRowNum > 0)) throw new Error('Unable to find adjuster row in Incoming Requests for the updated adjuster.');
  const lastCol = Math.max(Number(reqSheet.getLastColumn() || 0), 2);
  const originalRow = reqSheet.getRange(originalMatch.rowNum, 1, 1, lastCol).getValues()[0] || [];
  const targetRow = (targetRowNum === originalMatch.rowNum)
    ? originalRow.slice()
    : (reqSheet.getRange(targetRowNum, 1, 1, lastCol).getValues()[0] || []);
  const targetCanonicalAdjuster = String(targetRow[0] || nextAdjuster).trim() || nextAdjuster;

  const updatedEntry = {
    adjuster: targetCanonicalAdjuster,
    dateMdy: nextDateMdy,
    type: nextTypeValue,
    submittedMdy: submittedMdy,
    status: status,
    srDirectorName: srDirectorName
  };

  const sameRow = targetRowNum === originalMatch.rowNum;
  for (let c = 1; c < targetRow.length; c++) {
    const raw = String(targetRow[c] || '');
    if (!raw || raw.indexOf('.') < 0) continue;
    const entries = helpers.parseEntries(raw, targetCanonicalAdjuster);
    if (!entries.length) continue;
    for (let i = 0; i < entries.length; i++) {
      if (sameRow && c === originalMatch.colIndex && i === originalMatch.entryIndex) continue;
      const entry = entries[i] || {};
      const entryStatus = String(entry.status || '').trim().toLowerCase();
      if (entryStatus === 'denied' || entryStatus === 'cancelled' || entryStatus === 'canceled') continue;
      const entryIso = String(entry.dateIso || managerDateToIso_(entry.dateMdy) || '').trim();
      if (entryIso !== nextIso) continue;
      if (!managerSummaryTypeMatches_(ss, entry.type, nextTypeValue)) continue;
      throw new Error('Another active request already exists for the updated adjuster/date/type.');
    }
  }

  originalMatch.entries[originalMatch.entryIndex] = updatedEntry;
  const originalRebuilt = helpers.formatEntries(originalMatch.entries, sameRow ? targetCanonicalAdjuster : originalMatch.canonicalAdjuster);
  if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
    ptoAssertIncomingCellMatchesAdjuster_(originalRebuilt, sameRow ? targetCanonicalAdjuster : originalMatch.canonicalAdjuster, helpers.parseEntries);
  }

  if (sameRow) {
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, originalMatch.rowNum, targetCanonicalAdjuster);
    }
    reqSheet.getRange(originalMatch.rowNum, originalMatch.colNum).setValue(originalRebuilt);
  } else {
    const originalEntriesRemaining = originalMatch.entries.filter(function(entry, idx) {
      return idx !== originalMatch.entryIndex;
    });
    const originalRemainingValue = originalEntriesRemaining.length ? helpers.formatEntries(originalEntriesRemaining, originalMatch.canonicalAdjuster) : '';
    if (originalRemainingValue && typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(originalRemainingValue, originalMatch.canonicalAdjuster, helpers.parseEntries);
    }
    reqSheet.getRange(originalMatch.rowNum, originalMatch.colNum).setValue(originalRemainingValue);

    const targetWorking = targetRow.slice();
    const appendCol = (typeof ptoFindIncomingAppendColumn_ === 'function')
      ? ptoFindIncomingAppendColumn_(targetWorking)
      : Math.max(targetWorking.length + 1, 2);
    if (typeof ptoEnsureIncomingRequestColumns_ === 'function') {
      ptoEnsureIncomingRequestColumns_(reqSheet, appendCol);
    } else if (appendCol > reqSheet.getMaxColumns()) {
      reqSheet.insertColumnsAfter(reqSheet.getMaxColumns(), appendCol - reqSheet.getMaxColumns());
    }
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, targetRowNum, nextAdjuster);
    }
    const appendedValue = helpers.formatEntries([updatedEntry], targetCanonicalAdjuster);
    if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(appendedValue, targetCanonicalAdjuster, helpers.parseEntries);
    }
    reqSheet.getRange(targetRowNum, appendCol).setValue(appendedValue);
    if (typeof ptoVerifyIncomingCells_ === 'function') {
      ptoVerifyIncomingCells_(reqSheet, targetRowNum, appendCol, [appendedValue]);
    }
  }

  ptoWriteAuditEvent_({
    action: 'manager_summary_request_edited',
    targetAdjuster: targetCanonicalAdjuster,
    targetDate: nextDateMdy,
    requestType: nextTypeValue,
    fromStatus: status,
    toStatus: status,
    source: 'manager.managerEditSummaryRequest',
    context: {
      originalAdjuster: originalMatch.canonicalAdjuster,
      originalDateIso: originalMatch.entryIso,
      originalType: String(current.type || originalType || 'PTO'),
      updatedDateIso: nextIso
    }
  });

  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('managerUpdateRequest');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  return {
    ok: true,
    originalAdjuster: originalMatch.canonicalAdjuster,
    adjuster: targetCanonicalAdjuster,
    dateIso: nextIso,
    type: nextTypeValue,
    status: status
  };
}


function managerScoreDecodedCsvText_(text) {
  const raw = String(text || '');
  if (!raw) return -Infinity;
  const replacementCount = (raw.match(/\uFFFD/g) || []).length;
  const mojibakeCount = (raw.match(/â[\u0080-\u00bf]/g) || []).length;
  const nulCount = (raw.match(/\u0000/g) || []).length;
  let score = 0;
  score -= replacementCount * 100;
  score -= mojibakeCount * 25;
  score -= nulCount * 200;
  if (/[\u2018\u2019]/.test(raw)) score += 10;
  if (/[A-Za-z][\u2018\u2019'][A-Za-z]/.test(raw)) score += 25;
  if (/,/.test(raw) && /\n/.test(raw)) score += 10;
  return score;
}

function managerBase64DecodeToBytes_(base64) {
  const text = String(base64 || '').replace(/\s+/g, '');
  if (!text) return [];
  if (typeof Utilities !== 'undefined' && Utilities && typeof Utilities.base64Decode === 'function') {
    return Utilities.base64Decode(text);
  }
  if (typeof Buffer !== 'undefined') {
    return Array.from(Buffer.from(text, 'base64'));
  }
  const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/=';
  const out = [];
  let i = 0;
  while (i < text.length) {
    const enc1 = chars.indexOf(text.charAt(i++));
    const enc2 = chars.indexOf(text.charAt(i++));
    const enc3 = chars.indexOf(text.charAt(i++));
    const enc4 = chars.indexOf(text.charAt(i++));
    if (enc1 < 0 || enc2 < 0) break;
    const chr1 = (enc1 << 2) | (enc2 >> 4);
    out.push(chr1 & 255);
    if (enc3 >= 0 && enc3 !== 64) {
      const chr2 = ((enc2 & 15) << 4) | (enc3 >> 2);
      out.push(chr2 & 255);
    }
    if (enc4 >= 0 && enc4 !== 64) {
      const chr3 = ((enc3 & 3) << 6) | enc4;
      out.push(chr3 & 255);
    }
  }
  return out;
}

function managerDecodeUtf8Bytes_(bytes) {
  const src = Array.isArray(bytes) ? bytes : [];
  if (typeof TextDecoder !== 'undefined') {
    try { return new TextDecoder('utf-8', { fatal: false }).decode(new Uint8Array(src)); } catch (_) {}
  }
  let out = '';
  for (let i = 0; i < src.length; i++) {
    const b1 = Number(src[i] || 0) & 255;
    if (b1 < 128) {
      out += String.fromCharCode(b1);
      continue;
    }
    if (b1 >= 194 && b1 <= 223 && i + 1 < src.length) {
      const b2 = Number(src[++i] || 0) & 63;
      out += String.fromCharCode(((b1 & 31) << 6) | b2);
      continue;
    }
    if (b1 >= 224 && b1 <= 239 && i + 2 < src.length) {
      const b2 = Number(src[++i] || 0) & 63;
      const b3 = Number(src[++i] || 0) & 63;
      out += String.fromCharCode(((b1 & 15) << 12) | (b2 << 6) | b3);
      continue;
    }
    out += '\uFFFD';
  }
  return out;
}

function managerDecodeWindows1252Bytes_(bytes) {
  const src = Array.isArray(bytes) ? bytes : [];
  const table = {
    128: 8364,
    130: 8218,
    131: 402,
    132: 8222,
    133: 8230,
    134: 8224,
    135: 8225,
    136: 710,
    137: 8240,
    138: 352,
    139: 8249,
    140: 338,
    142: 381,
    145: 8216,
    146: 8217,
    147: 8220,
    148: 8221,
    149: 8226,
    150: 8211,
    151: 8212,
    152: 732,
    153: 8482,
    154: 353,
    155: 8250,
    156: 339,
    158: 382,
    159: 376
  };
  let out = '';
  for (let i = 0; i < src.length; i++) {
    const byte = Number(src[i] || 0) & 255;
    const codePoint = Object.prototype.hasOwnProperty.call(table, byte) ? table[byte] : byte;
    out += String.fromCharCode(codePoint);
  }
  return out;
}

function managerDecodeCsvBytesBestEffort_(bytes) {
  const src = Array.isArray(bytes) ? bytes.slice() : [];
  if (!src.length) return '';
  const decodeWithCharset = function(charset) {
    if (typeof Utilities !== 'undefined' && Utilities && typeof Utilities.newBlob === 'function') {
      return String(Utilities.newBlob(src).getDataAsString(charset) || '');
    }
    const key = String(charset || '').toLowerCase();
    if (key === 'utf-8' || key === 'utf8') return managerDecodeUtf8Bytes_(src);
    if (key === 'windows-1252') return managerDecodeWindows1252Bytes_(src);
    if (key === 'iso-8859-1') {
      return src.map(function(b) { return String.fromCharCode(Number(b || 0) & 255); }).join('');
    }
    return '';
  };
  const charsets = ['UTF-8', 'windows-1252', 'ISO-8859-1'];
  let bestText = '';
  let bestScore = -Infinity;
  charsets.forEach(function(charset) {
    try {
      const candidate = decodeWithCharset(charset);
      const score = managerScoreDecodedCsvText_(candidate);
      if (score > bestScore) {
        bestScore = score;
        bestText = candidate;
      }
    } catch (_) {}
  });
  if (bestText) return bestText;
  try { return decodeWithCharset('UTF-8'); } catch (_) {}
  return '';
}

function managerRepairCommonTextMojibake_(value) {
  let text = String(value == null ? '' : value);
  if (!text) return '';
  text = text
    .replace(/\u00e2\u20ac\u2122/g, '\u2019')
    .replace(/\u00e2\u20ac\u02dc/g, '\u2018')
    .replace(/\u00e2\u20ac\u201c/g, '\u201c')
    .replace(/\u00e2\u20ac\u009d/g, '\u201d')
    .replace(/\u00e2\u20ac\u2014/g, '\u2014')
    .replace(/\u00e2\u20ac\u2013/g, '\u2013');
  text = text.replace(/([A-Za-z])(?:\uFFFD|�){1,3}([A-Za-z])/g, '$1’$2');
  return text;
}

function managerDecodeOrgChartCsvInput_(input) {
  if (input && typeof input === 'object' && !Array.isArray(input)) {
    const base64 = String(input.base64 || '').trim();
    if (base64) {
      try {
        const bytes = managerBase64DecodeToBytes_(base64);
        const decoded = managerDecodeCsvBytesBestEffort_(bytes);
        if (decoded) return managerRepairCommonTextMojibake_(decoded);
      } catch (_) {}
    }
    if (Object.prototype.hasOwnProperty.call(input, 'csvText')) {
      return managerRepairCommonTextMojibake_(String(input.csvText || ''));
    }
  }
  return managerRepairCommonTextMojibake_(String(input || ''));
}

function parseCsvText_(csvText) {
  const text = String(csvText || '').replace(/^\ufeff/, '').trim();
  if (!text) return [];
  const rows = [];
  let row = [];
  let cell = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"') {
      if (inQuotes && text[i + 1] === '"') {
        cell += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === ',' && !inQuotes) {
      row.push(cell);
      cell = '';
    } else if ((ch === '\n' || ch === '\r') && !inQuotes) {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cell);
      rows.push(row);
      row = [];
      cell = '';
    } else {
      cell += ch;
    }
  }

  row.push(cell);
  rows.push(row);
  return rows;
}

function managerSheetWriteMemo_() {
  if (!managerSheetWriteMemo_._store) managerSheetWriteMemo_._store = Object.create(null);
  return managerSheetWriteMemo_._store;
}

function managerSheetWriteMemoKey_(sheet) {
  if (!sheet) return '';
  return String(sheet.getParent().getId() || '') + ':' + String(sheet.getSheetId() || '');
}

function managerGetSheetWriteMemo_(sheet) {
  if (!sheet) return null;
  const key = managerSheetWriteMemoKey_(sheet);
  if (!key) return null;
  const store = managerSheetWriteMemo_();
  if (store[key]) return store[key];

  const lastRow = Math.max(sheet.getLastRow(), 1);
  const rowWidth = Math.max(sheet.getLastColumn(), 1);
  const bodyRows = Math.max(lastRow - 1, 0);
  const body = bodyRows > 0 ? sheet.getRange(2, 1, bodyRows, rowWidth).getValues() : [];
  const valuesByRow = Object.create(null);
  for (let i = 0; i < body.length; i++) {
    valuesByRow[i + 2] = body[i].slice(0, rowWidth);
  }
  const memo = {
    rowWidth: rowWidth,
    initialLastRow: lastRow,
    maxRow: lastRow,
    valuesByRow: valuesByRow,
    dirtyRows: new Set()
  };
  store[key] = memo;
  return memo;
}

function managerMemoRowClone_(memo, rowNum) {
  const m = memo || {};
  const width = Math.max(Number(m.rowWidth || 1), 1);
  const row = (m.valuesByRow && m.valuesByRow[rowNum]) ? m.valuesByRow[rowNum].slice(0, width) : [];
  while (row.length < width) row.push('');
  return row;
}

function managerSetMemoRow_(memo, rowNum, rowValues) {
  const m = memo || {};
  if (!m.valuesByRow || !rowNum || rowNum < 1) return;
  const width = Math.max(Number(m.rowWidth || 1), 1);
  const next = Array.isArray(rowValues) ? rowValues.slice(0, width) : [];
  while (next.length < width) next.push('');
  m.valuesByRow[rowNum] = next;
  if (m.dirtyRows && typeof m.dirtyRows.add === 'function') m.dirtyRows.add(rowNum);
  m.maxRow = Math.max(Number(m.maxRow || 1), rowNum);
}

function managerFlushSheetWriteMemo_(sheet) {
  if (!sheet) return;
  const memo = managerGetSheetWriteMemo_(sheet);
  if (!memo || !memo.dirtyRows || memo.dirtyRows.size === 0) return;
  const rows = Array.from(memo.dirtyRows).map(Number).filter(n => n >= 1).sort((a, b) => a - b);
  if (!rows.length) return;

  const writeChunk = function(startRow, rowNums) {
    if (!rowNums.length) return;
    const payload = rowNums.map(function(rn) { return managerMemoRowClone_(memo, rn); });
    sheet.getRange(startRow, 1, payload.length, memo.rowWidth).setValues(payload);
  };

  let chunkStart = rows[0];
  let chunkNums = [rows[0]];
  for (let i = 1; i < rows.length; i++) {
    const current = rows[i];
    const prev = rows[i - 1];
    if (current === prev + 1) {
      chunkNums.push(current);
      continue;
    }
    writeChunk(chunkStart, chunkNums);
    chunkStart = current;
    chunkNums = [current];
  }
  writeChunk(chunkStart, chunkNums);
  memo.dirtyRows.clear();
}

function findOrCreateTargetRow_(sheet, name, email, nameColIndex, emailColIndex, memo) {
  const sheetMemo = (memo && typeof memo === 'object') ? memo : null;
  const cleanEmail = managerNormalizeRosterEmail_(email);
  const rowMatchesTarget_ = function(rowNameValue, rowEmailValue) {
    const rowEmail = managerNormalizeRosterEmail_(rowEmailValue);
    return !!(cleanEmail && rowEmail && rowEmail === cleanEmail);
  };

  if (!sheetMemo) {
    const lastRow = Math.max(sheet.getLastRow(), 1);
    const lastCol = Math.max(sheet.getLastColumn(), 1);
    const bodyRows = Math.max(lastRow - 1, 0);
    const values = bodyRows > 0 ? sheet.getRange(2, 1, bodyRows, lastCol).getValues() : [];
    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const rowName = row[nameColIndex];
      const rowEmail = emailColIndex >= 0 ? row[emailColIndex] : '';
      if (rowMatchesTarget_(rowName, rowEmail)) return i + 2;
    }
    for (let i = 0; i < values.length; i++) {
      const firstColVal = String(values[i][0] || '').trim();
      if (!firstColVal) return i + 2;
    }
    return lastRow + 1;
  }

  const lastRow = Math.max(Number(sheetMemo.maxRow || 1), Number(sheetMemo.initialLastRow || 1));
  for (let rowNum = 2; rowNum <= lastRow; rowNum++) {
    const row = managerMemoRowClone_(sheetMemo, rowNum);
    const rowName = row[nameColIndex];
    const rowEmail = emailColIndex >= 0 ? row[emailColIndex] : '';
    if (rowMatchesTarget_(rowName, rowEmail)) return rowNum;
  }

  for (let rowNum = 2; rowNum <= lastRow; rowNum++) {
    const row = managerMemoRowClone_(sheetMemo, rowNum);
    const firstColVal = String(row[0] || '').trim();
    if (!firstColVal) return rowNum;
  }

  return lastRow + 1;
}

function upsertPersonRow_(sheet, columns, person) {
  const nameCol = columns.name >= 0 ? columns.name : 0;
  const emailCol = columns.email >= 0 ? columns.email : -1;
  const memo = managerGetSheetWriteMemo_(sheet);
  const priorLastRow = memo
    ? Math.max(Number(memo.maxRow || 1), Number(memo.initialLastRow || 1))
    : sheet.getLastRow();
  const rowNum = findOrCreateTargetRow_(sheet, person.name, person.email, nameCol, emailCol, memo);
  const existed = rowNum <= priorLastRow;

  const rowWidth = memo ? memo.rowWidth : Math.max(sheet.getLastColumn(), 1);
  const rowValues = memo
    ? managerMemoRowClone_(memo, rowNum)
    : (existed ? sheet.getRange(rowNum, 1, 1, rowWidth).getValues()[0] : new Array(rowWidth).fill(''));

  function setIfPresent(col, value) {
    if (col >= 0 && value != null && String(value).trim() !== '') rowValues[col] = String(value).trim();
  }

  setIfPresent(columns.name, person.name);
  setIfPresent(columns.email, person.email);
  setIfPresent(columns.manager, person.manager);
  setIfPresent(columns.scm, person.scm);
  setIfPresent(columns.startDate, person.startDate);
  setIfPresent(columns.department, person.department);
  setIfPresent(columns.title, person.title);
  if (columns.bucket >= 0 && person && person.writeBlankBucket) {
    rowValues[columns.bucket] = String(person.bucket || '').trim();
  } else {
    setIfPresent(columns.bucket, person.bucket);
  }
  setIfPresent(columns.status, person.status || 'Active');

  // New roster entries default column G to FALSE for checkbox/admin flags.
  if (!existed && rowValues.length >= 7) rowValues[6] = false;

  if (memo) managerSetMemoRow_(memo, rowNum, rowValues);
  else sheet.getRange(rowNum, 1, 1, rowValues.length).setValues([rowValues]);
  return {
    action: existed ? 'updated' : 'added',
    rowNum: rowNum,
    existed: existed
  };
}

function managerNormalizeRosterPersonKey_(value) {
  if (typeof normalizePersonKey_ === 'function') return normalizePersonKey_(value);
  return String(value || '').toLowerCase().normalize('NFKC').replace(/\s+/g, ' ').trim();
}

function managerNormalizeRosterEmail_(value) {
  return String(value || '').trim().toLowerCase();
}

function managerResolveRosterStatusCol_(sheet, fallbackIdx) {
  const sh = sheet;
  const fallback = (typeof fallbackIdx === 'number' && fallbackIdx >= 0) ? fallbackIdx : 3;
  if (!sh) return fallback;
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h || '').trim(); });
  const idx = findColumnIndex_(headers, ['Status'], fallback);
  return idx >= 0 ? idx : fallback;
}

function managerResolveRosterEmailCol_(sheet, fallbackIdx) {
  const sh = sheet;
  const fallback = (typeof fallbackIdx === 'number' && fallbackIdx >= 0) ? fallbackIdx : 2;
  if (!sh) return fallback;
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h || '').trim(); });
  const idx = findColumnIndex_(headers, ['Work Email', 'Email', 'Email Address'], fallback);
  return idx >= 0 ? idx : fallback;
}

function managerMarkMissingAdjustersInactive_(adjusterSheet, csvAdjusterEmails, emailColIdx, statusColIdx) {
  const out = { updatedCount: 0, names: [] };
  if (!adjusterSheet) return out;
  const lastRow = Math.max(adjusterSheet.getLastRow(), 1);
  if (lastRow < 2) return out;
  const csvEmails = (csvAdjusterEmails instanceof Set) ? csvAdjusterEmails : new Set();
  if (!csvEmails.size) return out;
  const rowCount = lastRow - 1;
  const statusCol = managerResolveRosterStatusCol_(adjusterSheet, statusColIdx);
  const emailCol = managerResolveRosterEmailCol_(adjusterSheet, emailColIdx);
  const width = Math.max(adjusterSheet.getLastColumn(), statusCol + 1, emailCol + 1, 4);
  const values = adjusterSheet.getRange(2, 1, rowCount, width).getValues();
  const statusValues = values.map(function(row) { return [String((row && row[statusCol]) || '')]; });

  for (let i = 0; i < values.length; i++) {
    const row = values[i] || [];
    const name = String(row[0] || '').trim();
    if (!name) continue;
    const rowEmail = managerNormalizeRosterEmail_(row[emailCol]);
    if (rowEmail && csvEmails.has(rowEmail)) continue;
    const currentStatus = String(row[statusCol] || '').trim().toLowerCase();
    if (currentStatus === 'inactive') continue;
    statusValues[i][0] = 'Inactive';
    out.updatedCount++;
    out.names.push(name);
  }
  if (out.updatedCount > 0) {
    adjusterSheet.getRange(2, statusCol + 1, rowCount, 1).setValues(statusValues);
  }
  return out;
}

function managerGetInactiveAdjusterNames_(adjusterSheet, statusColIdx) {
  const out = [];
  if (!adjusterSheet) return out;
  const lastRow = Math.max(adjusterSheet.getLastRow(), 1);
  if (lastRow < 2) return out;
  const statusCol = managerResolveRosterStatusCol_(adjusterSheet, statusColIdx);
  const width = Math.max(adjusterSheet.getLastColumn(), statusCol + 1, 4);
  const values = adjusterSheet.getRange(2, 1, lastRow - 1, width).getValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i] || [];
    const name = String(row[0] || '').trim();
    const status = String(row[statusCol] || '').trim().toLowerCase();
    if (!name || status !== 'inactive') continue;
    out.push(name);
  }
  return out;
}

function managerMarkMissingManagersInactive_(managerSheet, csvManagerEmails, emailColIdx, statusColIdx) {
  const out = { updatedCount: 0, names: [] };
  if (!managerSheet) return out;
  const lastRow = Math.max(managerSheet.getLastRow(), 1);
  if (lastRow < 2) return out;
  const csvEmails = (csvManagerEmails instanceof Set) ? csvManagerEmails : new Set();
  if (!csvEmails.size) return out;
  const rowCount = lastRow - 1;
  const statusCol = managerResolveRosterStatusCol_(managerSheet, statusColIdx);
  const emailCol = managerResolveRosterEmailCol_(managerSheet, emailColIdx);
  const width = Math.max(managerSheet.getLastColumn(), statusCol + 1, emailCol + 1, 5);
  const values = managerSheet.getRange(2, 1, rowCount, width).getValues();
  const statusValues = values.map(function(row) { return [String((row && row[statusCol]) || '')]; });

  for (let i = 0; i < values.length; i++) {
    const row = values[i] || [];
    const name = String(row[0] || '').trim();
    if (!name) continue;
    const rowEmail = managerNormalizeRosterEmail_(row[emailCol]);
    if (rowEmail && csvEmails.has(rowEmail)) continue;
    const currentStatus = String(row[statusCol] || '').trim().toLowerCase();
    if (currentStatus === 'inactive') continue;
    statusValues[i][0] = 'Inactive';
    out.updatedCount++;
    out.names.push(name);
  }
  if (out.updatedCount > 0) {
    managerSheet.getRange(2, statusCol + 1, rowCount, 1).setValues(statusValues);
  }
  return out;
}

function managerOffboardPromotedAdjuster_(ss, personLike) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const person = (personLike && typeof personLike === 'object') ? personLike : {};
  const targetEmail = managerNormalizeRosterEmail_(person.email || person['Work email'] || person['Work Email'] || person['Email']);
  const result = {
    inactivatedCount: 0,
    cancelledCount: 0,
    affectedAdjusters: 0,
    changedCells: 0,
    names: []
  };
  if (!targetEmail) return result;

  const adjusterSheet = workbook.getSheetByName('Adjusters');
  if (!adjusterSheet) return result;
  const lastRow = Math.max(adjusterSheet.getLastRow(), 1);
  if (lastRow < 2) return result;

  const statusCol = managerResolveRosterStatusCol_(adjusterSheet, 3);
  const lastCol = Math.max(adjusterSheet.getLastColumn(), statusCol + 1, 4);
  const headers = adjusterSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h || '').trim(); });
  const nameCol = findColumnIndex_(headers, ['Adjuster', 'Name', 'Employee'], 0);
  const emailCol = findColumnIndex_(headers, ['Work Email', 'Email'], 2);
  const values = adjusterSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const matchedNames = [];
  const statusUpdates = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i] || [];
    const rowName = String(row[nameCol] || '').trim();
    const rowEmail = emailCol >= 0 ? managerNormalizeRosterEmail_(row[emailCol]) : '';
    if (!rowName) {
      statusUpdates.push([String((row[statusCol] || ''))]);
      continue;
    }
    if (!(targetEmail && rowEmail && rowEmail === targetEmail)) {
      statusUpdates.push([String((row[statusCol] || ''))]);
      continue;
    }
    matchedNames.push(rowName);
    const currentStatus = String(row[statusCol] || '').trim();
    if (!/^inactive$/i.test(currentStatus)) {
      statusUpdates.push(['Inactive']);
      result.inactivatedCount++;
    } else {
      statusUpdates.push([currentStatus]);
    }
  }

  result.names = Array.from(new Set(matchedNames));
  if (!result.names.length) return result;
  if (result.inactivatedCount > 0) {
    adjusterSheet.getRange(2, statusCol + 1, values.length, 1).setValues(statusUpdates);
  }
  const cancelled = managerCancelFutureTimeOffForAdjusters_(workbook, result.names);
  result.cancelledCount = Number((cancelled && cancelled.cancelledCount) || 0);
  result.affectedAdjusters = Number((cancelled && cancelled.affectedAdjusters) || 0);
  result.changedCells = Number((cancelled && cancelled.changedCells) || 0);
  return result;
}

function managerCancelFutureTimeOffForAdjusters_(ss, adjusterNames) {
  const result = {
    cancelledCount: 0,
    affectedAdjusters: 0,
    changedCells: 0
  };
  const names = Array.isArray(adjusterNames) ? adjusterNames : [];
  if (!names.length) return result;
  const inactiveKeys = new Set(names.map(managerNormalizeRosterPersonKey_).filter(Boolean));
  if (!inactiveKeys.size) return result;

  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) return result;
  const values = managerReadSheetValues_(ss, 'Incoming Requests');
  if (!values || !values.length) return result;
  const changedRows = Object.create(null);

  const parseEntries = (typeof wfmParseIncomingRequestCellDetailed_ === 'function')
    ? wfmParseIncomingRequestCellDetailed_
    : function(rawCell, defaultAdjuster) {
      const parsed = [];
      const raw = String(rawCell || '').trim();
      if (!raw || raw.indexOf('.') < 0) return parsed;
      const chunks = raw.split('|').map(function(s) { return String(s || '').trim(); }).filter(Boolean);
      const source = chunks.length ? chunks : [raw];
      const re = /^(?:([A-Za-z][A-Za-z'\-]*(?:\s+[A-Za-z][A-Za-z'\-]*)*)\.)?(\d{1,2}\/\d{1,2}\/\d{4})\.([^.]*)\.(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)(?:\.(.*))?$/i;
      source.forEach(function(chunk, idx) {
        const m = chunk.match(re);
        if (!m) return;
        parsed.push({
          entryIndex: idx,
          adjuster: String(m[1] || defaultAdjuster || '').trim(),
          dateMdy: String(m[2] || '').trim(),
          type: String(m[3] || '').trim() || 'PTO',
          submittedMdy: String(m[4] || '').trim(),
          status: String(m[5] || '').trim(),
          srDirectorName: String(m[6] || '').trim()
        });
      });
      return parsed;
    };
  const formatEntries = (typeof wfmFormatIncomingRequestCellDetailed_ === 'function')
    ? wfmFormatIncomingRequestCellDetailed_
    : function(entries, adjuster) {
      const name = String(adjuster || '').trim();
      return (entries || []).map(function(e) {
        const dateMdy = String((e && e.dateMdy) || '').trim();
        const type = String((e && e.type) || 'PTO').trim() || 'PTO';
        const submittedMdy = String((e && e.submittedMdy) || '').trim();
        const status = String((e && e.status) || '').trim();
        const srDirectorName = String((e && e.srDirectorName) || '').trim();
        const srSuffix = (status.toLowerCase() === 'approved' && srDirectorName) ? ('.' + srDirectorName) : '';
        return name + '.' + dateMdy + '.' + type + '.' + submittedMdy + '.' + status + srSuffix;
      }).join(' | ');
    };

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const cancelledDatesByAdjuster = {};
  const cancelledTypeByAdjuster = {};
  const cancelledDetailsByAdjuster = {};
  const originalRows = Object.create(null);

  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const originalRow = row.slice();
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;
    if (!inactiveKeys.has(managerNormalizeRosterPersonKey_(adjuster))) continue;

    let rowChanged = false;
    for (let c = 1; c < row.length; c++) {
      const raw = String(row[c] || '').trim();
      if (!raw || raw.indexOf('.') < 0) continue;
      const entries = parseEntries(raw, adjuster);
      if (!entries.length) continue;

      let changedCell = false;
      for (let i = 0; i < entries.length; i++) {
        const entry = entries[i] || {};
        const status = String(entry.status || '').trim();
        if (!/^(Approved|Pending|Waitlist(?:ed)?\d*)$/i.test(status)) continue;
        const dateObj = managerParseDateInput_(entry.dateMdy);
        if (!dateObj || dateObj < today) continue;
        entry.status = 'Cancelled';
        changedCell = true;
        result.cancelledCount++;
        if (!cancelledDatesByAdjuster[adjuster]) cancelledDatesByAdjuster[adjuster] = new Set();
        cancelledDatesByAdjuster[adjuster].add(dateObj.toDateString());
        if (!cancelledTypeByAdjuster[adjuster]) cancelledTypeByAdjuster[adjuster] = new Set();
        if (!cancelledDetailsByAdjuster[adjuster]) cancelledDetailsByAdjuster[adjuster] = [];
        const leaveTypeDisplay = String(entry.type || 'PTO').trim() || 'PTO';
        cancelledTypeByAdjuster[adjuster].add(leaveTypeDisplay);
        cancelledDetailsByAdjuster[adjuster].push({
          date: dateObj.toDateString(),
          leaveTypeDisplay: leaveTypeDisplay
        });
      }

      if (!changedCell) continue;
      row[c] = formatEntries(entries, adjuster);
      rowChanged = true;
      result.changedCells++;
    }

    if (rowChanged) {
      originalRows[r + 1] = originalRow;
      changedRows[r + 1] = row.slice();
    }
  }

  const changedRowNums = Object.keys(changedRows).map(Number).filter(n => n >= 1).sort((a, b) => a - b);
  if (changedRowNums.length) {
    let chunkStart = changedRowNums[0];
    let chunkRows = [changedRowNums[0]];
    const writeChunk = function(startRow, rowsInChunk) {
      if (!rowsInChunk.length) return;
      const payload = rowsInChunk.map(function(rn) { return changedRows[rn]; });
      rowsInChunk.forEach(function(rn) {
        const row = changedRows[rn] || [];
        const adjuster = String(row[0] || '').trim();
        if (!adjuster) throw new Error('Incoming Requests row is missing adjuster. Write blocked.');
        if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
          ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rn, adjuster);
        }
        if (typeof ptoAssertIncomingRowChangedCellsMatchAdjuster_ === 'function') {
          ptoAssertIncomingRowChangedCellsMatchAdjuster_(originalRows[rn] || [], row, adjuster, parseEntries);
        }
      });
      reqSheet.getRange(startRow, 1, payload.length, payload[0].length).setValues(payload);
    };
    for (let i = 1; i < changedRowNums.length; i++) {
      const current = changedRowNums[i];
      const prev = changedRowNums[i - 1];
      if (current === prev + 1) {
        chunkRows.push(current);
        continue;
      }
      writeChunk(chunkStart, chunkRows);
      chunkStart = current;
      chunkRows = [current];
    }
    writeChunk(chunkStart, chunkRows);
  }

  const affected = Object.keys(cancelledDatesByAdjuster);
  result.affectedAdjusters = affected.length;
  affected.forEach(function(adjuster) {
    const dateList = Array.from(cancelledDatesByAdjuster[adjuster] || []);
    dateList.sort(function(a, b) { return new Date(a) - new Date(b); });
    const typeList = Array.from(cancelledTypeByAdjuster[adjuster] || []);
    const typeDisplay = typeList.length ? typeList.join(', ') : 'All Types';
    const emailRes = ptoSendCancelledManagerEmail_({
      ss: ss,
      source: 'manager',
      adjusterName: adjuster,
      leaveType: typeList[0] || 'PTO',
      leaveTypeDisplay: typeDisplay,
      dates: dateList,
      requestDetails: cancelledDetailsByAdjuster[adjuster] || []
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[managerCancelFutureTimeOffForAdjusters_] Cancel email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
    ptoWriteAuditEvent_({
      action: 'csv_inactive_future_requests_cancelled',
      targetAdjuster: adjuster,
      targetDate: '',
      requestType: typeDisplay,
      fromStatus: 'Approved/Pending/Waitlist',
      toStatus: 'Cancelled',
      source: 'manager.managerCancelFutureTimeOffForAdjusters_',
      context: {
        cancelledDates: dateList,
        cancelledCount: dateList.length
      }
    });
  });

  if (result.cancelledCount > 0 && typeof wfmPromoteWaitlistedAfterCapacityChange_ === 'function') {
    try { wfmPromoteWaitlistedAfterCapacityChange_(ss); } catch (_) {}
  }
  return result;
}

function uploadOrgChartCsv(csvText) {
  ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  managerSheetWriteMemo_._store = Object.create(null);
  const decodedCsvText = managerDecodeOrgChartCsvInput_(csvText);
  const rows = parseCsvText_(decodedCsvText);
  if (!rows.length) throw new Error('CSV file is empty.');

  const headers = rows[0].map(h => String(h || '').trim());
  const nameIdx = findColumnIndex_(headers, ['Name', 'Employee', 'Adjuster'], 0);
  const emailIdx = findColumnIndex_(headers, ['Work Email', 'Email', 'Email Address'], -1);
  const managerIdx = findColumnIndex_(headers, ['Manager', 'Reports To'], -1);
  const scmIdx = findColumnIndex_(headers, ['SCM', 'Sr Manager', 'Sr. Manager', 'Senior Manager', 'Manager Manager', 'Managers Manager'], -1);
  const startDateIdx = findColumnIndex_(headers, ['Start Date', 'Start date', 'Start'], -1);
  const deptIdx = findColumnIndex_(headers, ['Department'], -1);
  const titleIdx = findColumnIndex_(headers, ['Business Title', 'Title', 'Job Title', 'Position'], -1);
  const bucketIdx = findColumnIndex_(headers, ['Bucket'], -1);
  const bucketOverrideIdx = findColumnIndex_(headers, ['Bucket Override', 'BucketOverride'], -1);
  const statusIdx = findColumnIndex_(headers, ['Status'], -1);
  if (emailIdx < 0) throw new Error('CSV must include a Work Email or Email column for org chart sync.');

  const ss = getConfiguredSpreadsheet_();
  const managerSheet = ss.getSheetByName('Managers');
  const adjusterSheet = ss.getSheetByName('Adjusters');
  if (!managerSheet || !adjusterSheet) throw new Error('Managers and/or Adjusters sheet not found.');
  if (typeof wfmEnsureAdjusterBucketOverrideColumn_ === 'function') {
    wfmEnsureAdjusterBucketOverrideColumn_(adjusterSheet);
  }

  const managerHeaders = managerSheet.getRange(1, 1, 1, Math.max(managerSheet.getLastColumn(), 1)).getValues()[0].map(h => String(h || '').trim());
  const adjusterHeaders = adjusterSheet.getRange(1, 1, 1, Math.max(adjusterSheet.getLastColumn(), 1)).getValues()[0].map(h => String(h || '').trim());

  const managerCols = {
    name: findColumnIndex_(managerHeaders, ['Manager', 'Name', 'Employee'], 0),
    email: findColumnIndex_(managerHeaders, ['Email', 'Work Email'], 4),
    title: findColumnIndex_(managerHeaders, ['Title', 'Business Title', 'Position'], -1),
    bucket: findColumnIndex_(managerHeaders, ['Bucket'], 3),
    department: findColumnIndex_(managerHeaders, ['Department'], -1),
    startDate: findColumnIndex_(managerHeaders, ['Start Date', 'Start date', 'Start'], -1),
    status: findColumnIndex_(managerHeaders, ['Status'], -1),
    scm: findColumnIndex_(managerHeaders, ['SCM', 'Sr Manager', 'Sr. Manager', 'Senior Manager', 'Manager Manager', 'Managers Manager'], -1),
    manager: -1
  };

  const adjusterCols = {
    name: findColumnIndex_(adjusterHeaders, ['Adjuster', 'Name', 'Employee'], 0),
    manager: findColumnIndex_(adjusterHeaders, ['Manager'], 1),
    email: findColumnIndex_(adjusterHeaders, ['Work Email', 'Email'], 2),
    title: findColumnIndex_(adjusterHeaders, ['Title', 'Business Title', 'Position'], -1),
    department: findColumnIndex_(adjusterHeaders, ['Department'], -1),
    startDate: findColumnIndex_(adjusterHeaders, ['Start Date', 'Start date', 'Start'], -1),
    bucket: findColumnIndex_(adjusterHeaders, ['Bucket Override', 'BucketOverride'], -1),
    status: findColumnIndex_(adjusterHeaders, ['Status'], -1),
    scm: -1
  };

  let managersAdded = 0;
  let managersUpdated = 0;
  let adjustersAdded = 0;
  let adjustersUpdated = 0;
  let skipped = 0;
  let promotedAdjustersMarkedInactive = 0;
  let promotedAdjusterFutureRequestsCancelled = 0;
  const csvAdjusterEmails = new Set();
  const csvManagerEmails = new Set();

  for (let r = 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const name = managerRepairCommonTextMojibake_(row[nameIdx]).trim();
    if (!name) { skipped++; continue; }

    const person = {
      name: name,
      email: emailIdx >= 0 ? managerNormalizeRosterEmail_(row[emailIdx]) : '',
      manager: managerIdx >= 0 ? managerRepairCommonTextMojibake_(row[managerIdx]).trim() : '',
      scm: scmIdx >= 0 ? managerRepairCommonTextMojibake_(row[scmIdx]).trim() : '',
      startDate: startDateIdx >= 0 ? String(row[startDateIdx] || '').trim() : '',
      department: deptIdx >= 0 ? managerRepairCommonTextMojibake_(row[deptIdx]).trim() : '',
      title: titleIdx >= 0 ? managerRepairCommonTextMojibake_(row[titleIdx]).trim() : '',
      bucket: '',
      status: statusIdx >= 0 ? String(row[statusIdx] || '').trim() : ''
    };
    if (!person.email) { skipped++; continue; }

    const isManager = /\b(manager|director)\b/i.test(person.title) || /^\s*vp\b/i.test(person.title);
    if (isManager) {
      // For manager rows, SCM should be the manager listed in the CSV.
      person.scm = String(person.manager || '').trim();
      person.bucket = bucketIdx >= 0 ? managerRepairCommonTextMojibake_(row[bucketIdx]).trim() : '';
      csvManagerEmails.add(person.email);
    } else {
      person.bucket = bucketOverrideIdx >= 0 ? managerRepairCommonTextMojibake_(row[bucketOverrideIdx]).trim() : '';
      person.writeBlankBucket = true;
      csvAdjusterEmails.add(person.email);
    }
    const targetSheet = isManager ? managerSheet : adjusterSheet;
    const targetCols = isManager ? managerCols : adjusterCols;
    const beforeLast = targetSheet.getLastRow();
    const result = upsertPersonRow_(targetSheet, targetCols, person);
    const afterLast = targetSheet.getLastRow();

    if (!isManager && /^inactive$/i.test(String(person.status || '').trim()) && result && result.rowNum) {
      const adjusterMemo = managerGetSheetWriteMemo_(adjusterSheet);
      if (adjusterMemo) {
        const rowValues = managerMemoRowClone_(adjusterMemo, Number(result.rowNum));
        if (rowValues.length >= 4) rowValues[3] = 'Inactive';
        managerSetMemoRow_(adjusterMemo, Number(result.rowNum), rowValues);
      } else {
        adjusterSheet.getRange(result.rowNum, 4).setValue('Inactive');
      }
    }

    const added = (result && result.action === 'added') || afterLast > beforeLast;
    if (isManager) {
      if (added) managersAdded++; else managersUpdated++;
      if (typeof managerOffboardPromotedAdjuster_ === 'function') {
        try {
          const promoted = managerOffboardPromotedAdjuster_(ss, person);
          promotedAdjustersMarkedInactive += Number((promoted && promoted.inactivatedCount) || 0);
          promotedAdjusterFutureRequestsCancelled += Number((promoted && promoted.cancelledCount) || 0);
        } catch (_) {}
      }
    } else {
      if (added) adjustersAdded++; else adjustersUpdated++;
    }
  }

  managerFlushSheetWriteMemo_(managerSheet);
  managerFlushSheetWriteMemo_(adjusterSheet);

  const managersInactivated = managerMarkMissingManagersInactive_(managerSheet, csvManagerEmails, managerCols.email, managerCols.status);
  const inactivated = managerMarkMissingAdjustersInactive_(adjusterSheet, csvAdjusterEmails, adjusterCols.email, adjusterCols.status);
  const inactiveAdjusters = managerGetInactiveAdjusterNames_(adjusterSheet, adjusterCols.status);
  const cancelled = managerCancelFutureTimeOffForAdjusters_(ss, inactiveAdjusters);

  if ((adjustersAdded > 0 || adjustersUpdated > 0) && typeof ptoSyncIncomingRequestsNames_ === 'function') {
    try { ptoSyncIncomingRequestsNames_(ss, { skipInvalidate: true }); } catch (_) {}
  }

  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('managerUploadRosterCsv');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  managerSheetWriteMemo_._store = Object.create(null);

  return {
    ok: true,
    managersAdded: managersAdded,
    managersUpdated: managersUpdated,
    managersMarkedInactive: Number(managersInactivated.updatedCount || 0),
    adjustersAdded: adjustersAdded,
    adjustersUpdated: adjustersUpdated,
    skipped: skipped,
    adjustersMarkedInactive: Number(inactivated.updatedCount || 0) + promotedAdjustersMarkedInactive,
    inactiveAdjusterCount: inactiveAdjusters.length,
    futureRequestsCancelled: Number(cancelled.cancelledCount || 0) + promotedAdjusterFutureRequestsCancelled,
    futureRequestCellsChanged: Number(cancelled.changedCells || 0),
    futureRequestAdjustersAffected: Number(cancelled.affectedAdjusters || 0)
  };
}

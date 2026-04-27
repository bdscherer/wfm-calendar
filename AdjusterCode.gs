/* CODE.GS - Row-Per-User Version */

function parseIncomingRequestCell(rawCell) {
  if (typeof ptoParseIncomingRequestEntries_ === 'function') {
    return ptoParseIncomingRequestEntries_(rawCell, '').map(function(entry) {
      return {
        date: String(entry.dateText || ''),
        dateIso: String(entry.dateIso || ''),
        type: String(entry.type || 'PTO'),
        status: String(entry.status || '')
      };
    });
  }
  if (!rawCell || typeof rawCell !== 'string' || !rawCell.includes('.')) return [];
  const text = String(rawCell).trim();
  const payload = text.replace(/^[^.|]+?\.(?=\d{1,2}\/\d{1,2}\/\d{4}\.)/, '');
  const entries = [];
  const newFmt = /(\d{1,2}\/\d{1,2}\/\d{4})\.([^.]*)\.(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)/gi;
  let match;
  while ((match = newFmt.exec(payload)) !== null) {
    const d = new Date(match[1]);
    if (isNaN(d)) continue;
    const dateIso = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    entries.push({
      date: d.toDateString(),
      dateIso: dateIso,
      type: String(match[2] || 'PTO'),
      status: String(match[4] || '')
    });
  }
  if (entries.length > 0) return entries;
  const parts = payload.split('.');
  if (parts.length >= 3) {
    const d = new Date(parts[0]);
    if (!isNaN(d)) {
      entries.push({
        date: d.toDateString(),
        dateIso: Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        type: 'PTO',
        status: String(parts[1] || '')
      });
    }
  }
  return entries;
}

function adjusterRequestWeight_(rawType) {
  return /half|partial|0\.5/i.test(String(rawType || '')) ? 0.5 : 1;
}

function isPtoUsageType_(rawType) {
  const norm = String(rawType || '').toLowerCase();
  if (norm.includes('call')) return false;
  if (norm.includes('protected')) return false;
  if (norm.includes('leave') || norm.includes('fmla') || norm.includes('ada')) return false;
  return true;
}

function adjusterOccurrenceNorm_(value) {
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function adjusterOccurrenceCompact_(value) {
  return adjusterOccurrenceNorm_(value).replace(/\s+/g, '');
}

function adjusterCountsAgainstPtoUsed_(rawType, occurrenceRules) {
  return isPtoUsageType_(rawType);
}

function adjusterParseHalfDaySide_(rawType) {
  const text = String(rawType || '').toLowerCase();
  const hasAm = /\bam\b|\bmorning\b/.test(text);
  const hasPm = /\bpm\b|\bafternoon\b/.test(text);
  if (hasAm && !hasPm) return 'AM';
  if (hasPm && !hasAm) return 'PM';
  return '';
}

function adjusterInferAvailableHalfDaySide_(state) {
  const s = state || { AM: 0, PM: 0 };
  if (Number(s.AM || 0) > Number(s.PM || 0)) return 'PM';
  if (Number(s.PM || 0) > Number(s.AM || 0)) return 'AM';
  return '';
}

function adjusterReadSheetValues_(ss, sheetName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  if (typeof ptoGetSheetValuesCached_ === 'function') {
    return ptoGetSheetValuesCached_(workbook, sheetName);
  }
  const sh = workbook.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getDataRange().getValues();
}

function adjusterReadSheetValuesDirect_(ss, sheetName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sh = workbook.getSheetByName(sheetName);
  if (!sh) return [];
  const lastRow = Number(sh.getLastRow() || 0);
  const lastCol = Math.max(Number(sh.getLastColumn() || 0), 1);
  if (lastRow < 1) return [];
  return sh.getRange(1, 1, lastRow, lastCol).getValues();
}

function adjusterGetIncomingIndex_(opts) {
  const options = (opts && typeof opts === 'object') ? opts : {};
  if (typeof ptoGetIncomingRequestsIndex_ === 'function') {
    return ptoGetIncomingRequestsIndex_(options);
  }
  const ss = getConfiguredSpreadsheet_();
  const values = adjusterReadSheetValuesDirect_(ss, 'Incoming Requests');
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
    scopedAdjustersNorm.add(adjusterNormalizePersonKey_(clean));
  });
  const scoped = scopedAdjusters.size > 0;
  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;
    if (scoped) {
      const norm = adjusterNormalizePersonKey_(adjuster);
      if (!scopedAdjusters.has(adjuster) && !scopedAdjustersNorm.has(norm)) continue;
    }
    for (let c = 1; c < row.length; c++) {
      const raw = row[c];
      const parsed = parseIncomingRequestCell(raw);
      if (!parsed.length) continue;
      parsed.forEach((entry, idx) => {
        const d = new Date(String(entry.date || entry.dateIso || ''));
        if (isNaN(d)) return;
        const dateIso = String(entry.dateIso || Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
        entries.push({
          adjuster: adjuster,
          row: r + 1,
          col: c + 1,
          entryIndex: Number(entry.entryIndex || idx),
          dateIso: dateIso,
          dateText: d.toDateString(),
          type: String(entry.type || 'PTO'),
          status: String(entry.status || ''),
          rawCell: String(raw || '')
        });
      });
    }
  }
  return { generatedAtIso: new Date().toISOString(), entries: entries };
}

function adjusterPerfNow_() {
  return (typeof ptoPerfNow_ === 'function') ? ptoPerfNow_() : Date.now();
}

function adjusterPerfLog_(label, meta) {
  if (typeof ptoLogPerf_ === 'function') ptoLogPerf_(label, meta);
}

function adjusterNormalizePersonKey_(value) {
  if (typeof ptoNormalizePersonKey_ === 'function') return ptoNormalizePersonKey_(value);
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/[^a-z0-9]+/g, '')
    .trim();
}

function adminResolveProxyAdjuster_(adjusterRows, adjusterNameIndex) {
  const rows = Array.isArray(adjusterRows) ? adjusterRows : [];
  if (!rows.length) return null;
  const normalize = (typeof adjusterNormalizePersonKey_ === 'function')
    ? adjusterNormalizePersonKey_
    : function(value) {
        return String(value || '').toLowerCase().normalize('NFKC').replace(/[^a-z0-9]+/g, '').trim();
      };
  const wanted = (typeof adminGetAdjusterContext_ === 'function')
    ? normalize(String(adminGetAdjusterContext_() || '').trim())
    : '';
  if (wanted) {
    const hit = rows.find(r => normalize(String((r && r[adjusterNameIndex]) || '').trim()) === wanted);
    if (hit) return hit;
  }
  return rows.find(r => String((r && r[adjusterNameIndex]) || '').trim() !== '') || null;
}

function adminHasAdjusterContext_() {
  if (typeof adminGetAdjusterContext_ !== 'function') return false;
  return !!String(adminGetAdjusterContext_() || '').trim();
}

function adjusterBootstrapCacheKey_(email, contextKey) {
  const userKey = String(email || '').toLowerCase().trim();
  const proxyKey = String(contextKey || '').trim().toLowerCase() || '__none';
  if (typeof ptoBuildVersionedCacheKey_ === 'function') {
    return ptoBuildVersionedCacheKey_('adjuster_bootstrap_v6:' + userKey + ':' + proxyKey, ['incoming', 'roster', 'config', 'holiday']);
  }
  return '';
}

function adjusterReadCachedObject_(cacheKey) {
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

function adjusterWriteCachedObject_(cacheKey, payload, ttlSeconds) {
  const key = String(cacheKey || '').trim();
  if (!key || !payload || typeof payload !== 'object') return;
  try {
    const raw = JSON.stringify(payload);
    try { CacheService.getScriptCache().put(key, raw, Number(ttlSeconds || 600)); } catch (_) {}
    if (typeof ptoCachePutLarge_ === 'function') {
      try { ptoCachePutLarge_(CacheService.getScriptCache(), key, raw, Number(ttlSeconds || 600)); } catch (_) {}
    }
  } catch (_) {}
}

function adjusterResolveCurrentUserLeaveOptions_(ss, user, rulesData) {
  const currentUser = (user && typeof user === 'object') ? user : {};
  if (typeof ptoResolveAdjusterLeaveRules_ !== 'function') {
    return { sheetName: '', hasRules: false, options: [] };
  }
  const resolved = ptoResolveAdjusterLeaveRules_({
    bucket: String(currentUser.bucket || '').trim(),
    department: String(currentUser.department || '').trim()
  }, {
    ss: ss,
    rulesData: rulesData
  });
  return {
    sheetName: String(resolved.sheetName || ''),
    hasRules: !!resolved.hasRules,
    options: Array.isArray(resolved.options)
      ? resolved.options.map(function(option) {
          return {
            rowIndex: Number(option.rowIndex || 0),
            scope: String(option.scope || ''),
            scopeValue: String(option.scopeValue || ''),
            type: String(option.type || ''),
            autoApprove: !!option.autoApprove
          };
        })
      : []
  };
}

function adjusterCountsTowardApprovedPto_(rawType, user, occurrenceRules, rulesData, ss) {
  const text = String(rawType || '').trim();
  if (!text) return false;
  const currentUser = (user && typeof user === 'object') ? user : {};
  if (typeof ptoResolveAdjusterLeaveType_ === 'function') {
    const resolved = ptoResolveAdjusterLeaveType_(text, {
      bucket: String(currentUser.bucket || '').trim(),
      department: String(currentUser.department || '').trim()
    }, {
      ss: ss || getConfiguredSpreadsheet_(),
      rulesData: rulesData
    });
    if (resolved && resolved.allowed && !resolved.isPto) return false;
  }
  if (typeof ptoCountsAgainstPto_ === 'function') {
    return ptoCountsAgainstPto_({
      rawType: text,
      bucket: String(currentUser.bucket || '').trim(),
      department: String(currentUser.department || '').trim()
    }, {
      ss: ss || getConfiguredSpreadsheet_()
    });
  }
  return adjusterCountsAgainstPtoUsed_(text, occurrenceRules);
}

function adjusterPtoCountCacheKey_(rawType, user) {
  const currentUser = (user && typeof user === 'object') ? user : {};
  return [
    String(rawType || '').trim(),
    String(currentUser.bucket || '').trim(),
    String(currentUser.department || '').trim()
  ].join('|');
}

function adjusterBuildBootstrapData_() {
  const t0 = adjusterPerfNow_();
  const ss = getConfiguredSpreadsheet_();
  const auth = (typeof ptoAdjusterRequireAccess_ === 'function')
    ? ptoAdjusterRequireAccess_()
    : ptoRequireRole_(['ADJUSTER', 'ADMIN']);
  const email = String((auth && auth.email) || Session.getActiveUser().getEmail() || '').trim();
  const role = String((auth && auth.role) || getUserRole(email).role || '').trim().toUpperCase();
  const selectedAdjusterContext = (role === 'ADMIN' && typeof adminGetAdjusterContext_ === 'function')
    ? String(adminGetAdjusterContext_() || '').trim().toLowerCase()
    : '__none';
  const cacheKey = (typeof ptoBuildVersionedCacheKey_ === 'function')
    ? ptoBuildVersionedCacheKey_('adjuster_bootstrap_v6:' + String(email || '').toLowerCase().trim() + ':' + selectedAdjusterContext)
    : adjusterBootstrapCacheKey_(email, selectedAdjusterContext);
  if (cacheKey) {
    const cached = adjusterReadCachedObject_(cacheKey);
    if (cached) {
      if (!cached.meta && typeof ptoBuildResponseMeta_ === 'function') {
        cached.meta = ptoBuildResponseMeta_({
          partial: false,
          cacheHit: true,
          serverMs: adjusterPerfNow_() - t0,
          featureFlags: (typeof ptoGetFeatureFlags_ === 'function')
            ? ptoGetFeatureFlags_(ss)
            : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true }
        });
      } else if (cached.meta && typeof cached.meta === 'object') {
        cached.meta.cacheHit = true;
        cached.meta.serverMs = adjusterPerfNow_() - t0;
      }
      adjusterPerfLog_('adjuster.getBootstrapData', { cached: true, tookMs: adjusterPerfNow_() - t0 });
      return cached;
    }
  }

  const output = {
    currentUser: { email: email, name: null, bucket: null, department: '', finalWritten: false },
    config: { autoApprovalLimit: 12, minimumDaysBefore: 1, noRequestsAfterIso: '' },
    currentCalendarYear: Number(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy')),
    holidays: [],
    companyHolidays: [],
    holidayBidDates: [],
    holidayBidOpenDates: [],
    holidayBidNotYetOpenDates: [],
    holidayBidCompletePendingDates: [],
    holidayBidBlockedDates: [],
    holidayBidOpenPeriods: [],
    capacityRules: [],
    requests: [],
    bucketDaySummary: [],
    occurrenceRules: {},
    availabilityCountingRules: { hasRules: false, rules: [] },
    adjusterLeaveOptions: { hasRules: false, options: [] },
    adjusterDepartments: {},
    error: null,
    featureFlags: (typeof ptoGetFeatureFlags_ === 'function')
      ? ptoGetFeatureFlags_(ss)
      : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true }
  };

  try {
    const criteria = (typeof ptoGetApprovalCriteria_ === 'function')
      ? ptoGetApprovalCriteria_(ss)
      : { autoApprovalDays: 12, srDirectorRequiredAfterDays: 25, minimumDaysBefore: 1, noRequestsAfterIso: '' };
    output.config.autoApprovalLimit = Number(criteria.autoApprovalDays || 12);
    output.config.srDirectorRequiredAfterDays = Number(criteria.srDirectorRequiredAfterDays || 25);
    output.config.minimumDaysBefore = Number(criteria.minimumDaysBefore || 1);
    output.config.noRequestsAfterIso = String(criteria.noRequestsAfterIso || '').trim();

    const holidayValues = adjusterReadSheetValues_(ss, 'Holidays');
    if (holidayValues && holidayValues.length > 1) {
      const data = holidayValues.slice(1).map(function(r) { return (r || []).slice(0, 2); });
      output.companyHolidays = data.filter(function(r) { return r[1]; }).map(function(r) { return new Date(r[1]).toDateString(); });
    }
    output.holidays = (output.companyHolidays || []).slice();
    output.holidayBidDates = (typeof getHolidayBidDateStrings_ === 'function') ? getHolidayBidDateStrings_(ss) : [];
    output.holidayBidOpenDates = (typeof getHolidayBidOpenDateStrings_ === 'function') ? getHolidayBidOpenDateStrings_(ss) : [];
    const tz = Session.getScriptTimeZone();
    const bidPeriods = (typeof hbGetPeriods_ === 'function') ? hbGetPeriods_(ss) : [];
    output.holidayBidOpenPeriods = bidPeriods
      .filter(function(p) { return p && p.open && !p.complete; })
      .map(function(p) {
        return {
          row: Number(p.row || 0),
          startIso: Utilities.formatDate(new Date(p.start), tz, 'yyyy-MM-dd'),
          endIso: Utilities.formatDate(new Date(p.end), tz, 'yyyy-MM-dd'),
          startText: String(p.startText || ''),
          endText: String(p.endText || '')
        };
      });
    const bidState = (typeof hbBuildDateStateSets_ === 'function')
      ? hbBuildDateStateSets_(ss)
      : { open: output.holidayBidOpenDates, completePending: [], notYetOpen: [], blocked: [] };
    output.holidayBidOpenDates = Array.isArray(bidState.open) ? bidState.open.slice() : output.holidayBidOpenDates;
    output.holidayBidNotYetOpenDates = Array.isArray(bidState.notYetOpen) ? bidState.notYetOpen.slice() : [];
    output.holidayBidCompletePendingDates = Array.isArray(bidState.completePending) ? bidState.completePending.slice() : [];
    output.holidayBidBlockedDates = Array.isArray(bidState.blocked) ? bidState.blocked.slice() : [];

    const capValues = adjusterReadSheetValues_(ss, 'Bucket Capacity');
    const capAltValues = (!capValues || capValues.length < 2) ? adjusterReadSheetValues_(ss, 'BucketCapacity') : capValues;
    if (capAltValues && capAltValues.length > 1) {
      const data = capAltValues.slice(1).map(function(r) { return (r || []).slice(0, 5); });
      output.capacityRules = data.filter(function(r) { return r[0] !== ''; });
    }

    const occData = adjusterReadSheetValues_(ss, 'Occurrences');
    if (occData && occData.length > 1) {
      for (let i = 1; i < occData.length; i++) {
        const row = occData[i];
        const type = String(row[0] || '').trim();
        if (!type) continue;
        if (!output.occurrenceRules[type]) output.occurrenceRules[type] = [];
        const subtypeSet = new Set(output.occurrenceRules[type]);
        for (let c = 1; c < row.length; c++) {
          const subtype = String(row[c] || '').trim();
          if (subtype) subtypeSet.add(subtype);
        }
        output.occurrenceRules[type] = Array.from(subtypeSet);
      }
    }

    const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
      ? ptoGetAvailabilityCountingRules_(ss)
      : { hasRules: false, rules: [], compiled: [] };
    const adjusterLeaveRulesData = (typeof ptoGetAdjusterLeaveRules_ === 'function')
      ? ptoGetAdjusterLeaveRules_(ss)
      : { hasRules: false, rules: [], compiled: [] };
    output.availabilityCountingRules = (typeof ptoGetAvailabilityCountingRulesForClient_ === 'function')
      ? ptoGetAvailabilityCountingRulesForClient_(ss)
      : {
          hasRules: !!availabilityRulesData.hasRules,
          rules: Array.isArray(availabilityRulesData.rules) ? availabilityRulesData.rules.slice() : []
        };
    const countsAgainstAvailabilityCache = Object.create(null);
    const countsTowardApprovedPtoCache = Object.create(null);
    const countsAgainstAvailability = function(rawType, bucket, department) {
      const lookupKey = [
        String(rawType || ''),
        String(bucket || ''),
        String(department || '')
      ].join('|');
      if (Object.prototype.hasOwnProperty.call(countsAgainstAvailabilityCache, lookupKey)) {
        return countsAgainstAvailabilityCache[lookupKey];
      }
      let out;
      if (typeof ptoCountsAgainstAvailability_ === 'function') {
        out = ptoCountsAgainstAvailability_({
          rawType: rawType,
          bucket: bucket,
          department: department
        }, { ss: ss, rulesData: availabilityRulesData });
      } else {
        out = isPtoUsageType_(rawType);
      }
      countsAgainstAvailabilityCache[lookupKey] = !!out;
      return !!out;
    };
    const countsTowardApprovedPto = function(rawType, userContext) {
      const lookupKey = adjusterPtoCountCacheKey_(rawType, userContext);
      if (Object.prototype.hasOwnProperty.call(countsTowardApprovedPtoCache, lookupKey)) {
        return countsTowardApprovedPtoCache[lookupKey];
      }
      const out = adjusterCountsTowardApprovedPto_(
        rawType,
        userContext,
        output.occurrenceRules || {},
        adjusterLeaveRulesData,
        ss
      );
      countsTowardApprovedPtoCache[lookupKey] = !!out;
      return !!out;
    };

    const mgrDataRaw = adjusterReadSheetValues_(ss, 'Managers');
    const adjData = adjusterReadSheetValues_(ss, 'Adjusters');
    const adjusterBucketMap = {};
    const adjustersByBucket = Object.create(null);

    if (mgrDataRaw && mgrDataRaw.length && adjData && adjData.length) {
      const mgrMap = {};
      if (mgrDataRaw.length > 1) {
        const mgrHeaders = (mgrDataRaw[0] || []).map(function(h) { return String(h || '').trim(); });
        const mgrNorm = mgrHeaders.map(function(h) { return String(h || '').toLowerCase().replace(/[^a-z0-9]/g, ''); });
        const findMgrIdx = function(candidates, fallback) {
          for (let i = 0; i < candidates.length; i++) {
            const token = String(candidates[i] || '').toLowerCase().replace(/[^a-z0-9]/g, '');
            const idx = mgrNorm.indexOf(token);
            if (idx >= 0) return idx;
          }
          return fallback;
        };
        const iMgrName = findMgrIdx(['Manager Name', 'Manager', 'Name'], 0);
        const iMgrBucket = findMgrIdx(['Bucket', 'Team', 'Bucket/Team'], 3);
        const mgrData = mgrDataRaw.slice(1);
        mgrData.forEach(function(r) {
          const managerName = String((r && r[iMgrName]) || '').trim();
          const managerBucket = String((r && r[iMgrBucket]) || '').trim();
          if (managerName) mgrMap[managerName] = managerBucket;
        });
      }

      const headers = (adjData[0] || []).map(function(h) { return String(h || '').trim(); });
      const normalizedHeaders = headers.map(function(h) { return String(h || '').toLowerCase().replace(/[^a-z0-9]/g, ''); });
      const findIdx = function(candidates, fallback) {
        for (let i = 0; i < candidates.length; i++) {
          const token = String(candidates[i] || '').toLowerCase().replace(/[^a-z0-9]/g, '');
          const idx = normalizedHeaders.indexOf(token);
          if (idx >= 0) return idx;
        }
        return fallback;
      };

      const iAdjuster = findIdx(['Adjuster', 'Employee', 'Name'], 0);
      const iManager = findIdx(['Manager'], 1);
      const iEmail = findIdx(['Work email', 'Work Email', 'Email'], 2);
      const iDepartment = findIdx(['Department', 'Dept'], -1);
      const iFinalWritten = findIdx(['Final Written', 'FinalWritten'], -1);
      const iBucket = findIdx(['Bucket', 'Team', 'Bucket/Team'], -1);
      const iBucketOverride = findIdx(['Bucket Override', 'BucketOverride'], -1);
      const iStatus = findIdx(['Status', 'Employment Status', 'Roster Status', 'Active'], -1);

      const adjRows = adjData.slice(1);
      adjRows.forEach(function(r) {
        const adjusterName = String((r && r[iAdjuster]) || '').trim();
        if (!adjusterName) return;
        const directBucket = String((iBucketOverride >= 0 ? r[iBucketOverride] : '') || String((iBucket >= 0 ? r[iBucket] : '') || '')).trim();
        const managerBucket = String(mgrMap[r[iManager]] || '').trim();
        const departmentValue = String((iDepartment >= 0 ? r[iDepartment] : '') || '').trim();
        const bucketValue = directBucket || managerBucket;
        adjusterBucketMap[adjusterName] = bucketValue;
        adjusterBucketMap[String(adjusterName).toLowerCase().replace(/[^a-z0-9]+/g, '')] = bucketValue;
        output.adjusterDepartments[adjusterName] = departmentValue;
        if (bucketValue) {
          if (!adjustersByBucket[bucketValue]) adjustersByBucket[bucketValue] = [];
          adjustersByBucket[bucketValue].push(adjusterName);
        }
      });

      let userRow = null;
      if (role === 'ADMIN' && adminHasAdjusterContext_()) {
        userRow = adminResolveProxyAdjuster_(adjRows, iAdjuster);
      }
      if (!userRow) {
        userRow = adjRows.find(function(r) {
          return r[iEmail] && r[iEmail].toString().toLowerCase() === email.toLowerCase();
        });
      }
      if (!userRow && role === 'ADMIN') {
        userRow = adminResolveProxyAdjuster_(adjRows, iAdjuster);
      }

      if (userRow) {
        if (typeof ptoRosterRowIsInactive_ === 'function' && ptoRosterRowIsInactive_(userRow, iStatus, headers[iStatus] || '')) {
          output.error = (typeof ptoAdjusterInactiveMessage_ === 'function')
            ? ptoAdjusterInactiveMessage_()
            : 'Adjuster is marked Inactive, please speak to your manager to obtain access.';
        }
        output.currentUser.name = userRow[iAdjuster];
        const directBucket = String((iBucketOverride >= 0 ? userRow[iBucketOverride] : '') || String((iBucket >= 0 ? userRow[iBucket] : '') || '')).trim();
        const managerBucket = String(mgrMap[userRow[iManager]] || '').trim();
        output.currentUser.bucket = directBucket || managerBucket;
        output.currentUser.department = String((iDepartment >= 0 ? userRow[iDepartment] : '') || '').trim();
        output.currentUser.adminProxy = (role === 'ADMIN');
        output.currentUser.myApprovedPtoCurrentYear = 0;
        if (iFinalWritten >= 0) {
          const val = userRow[iFinalWritten];
          const str = String(val == null ? '' : val).trim().toLowerCase();
          output.currentUser.finalWritten = (val === true || str === 'true' || str === 'yes' || str === 'y' || str === '1');
        }
        if (!output.error) {
          output.adjusterLeaveOptions = adjusterResolveCurrentUserLeaveOptions_(ss, output.currentUser, adjusterLeaveRulesData);
        }
      } else {
        output.error = (typeof ptoAdjusterNoAccessMessage_ === 'function')
          ? ptoAdjusterNoAccessMessage_()
          : 'No access. See your manager if needed.';
      }
    }

    const currentUserName = String((output.currentUser && output.currentUser.name) || '').trim();
    const currentUserKey = adjusterNormalizePersonKey_(currentUserName);
    const currentBucket = String((output.currentUser && output.currentUser.bucket) || '').trim();
    const resolveAdjusterBucket = function(name) {
      const adjuster = String(name || '').trim();
      if (!adjuster) return '';
      return adjusterBucketMap[adjuster] || adjusterBucketMap[String(adjuster).toLowerCase().replace(/[^a-z0-9]+/g, '')] || '';
    };

    if (currentUserName) {
      const currentUserIndex = adjusterGetIncomingIndex_({
        adjusters: [currentUserName],
        includeRawCell: false
      });
      const currentUserEntries = (currentUserIndex && currentUserIndex.entries) || [];
      currentUserEntries.forEach(function(entry) {
        const adjuster = String(entry.adjuster || '').trim();
        if (!adjuster || !currentUserKey || adjusterNormalizePersonKey_(adjuster) !== currentUserKey) return;
        const bucket = resolveAdjusterBucket(adjuster);
        const department = String((output.adjusterDepartments || {})[adjuster] || '').trim();
        const status = String(entry.status || '').trim();
        const countsAgainstPto = countsTowardApprovedPto(entry.type || 'PTO', {
          bucket: bucket,
          department: department
        });
        output.requests.push({
          date: String(entry.dateText || ''),
          dateIso: String(entry.dateIso || ''),
          adjuster: adjuster,
          bucket: bucket,
          department: department,
          type: String(entry.type || 'PTO'),
          status: status,
          countsAgainstAvailability: countsAgainstAvailability(entry.type || 'PTO', bucket, department),
          countsAgainstPto: countsAgainstPto,
          rawCell: ''
        });
        if (
          status === 'Approved' &&
          String(entry.dateIso || '').slice(0, 4) === String(output.currentCalendarYear || '') &&
          countsAgainstPto
        ) {
          output.currentUser.myApprovedPtoCurrentYear =
            Number(output.currentUser.myApprovedPtoCurrentYear || 0) + adjusterRequestWeight_(entry.type || 'PTO');
        }
      });

      const indexedBucketSummary = adjusterBuildBucketDaySummaryFromFastIndex_(ss, currentBucket);
      if (indexedBucketSummary) {
        output.bucketDaySummary = indexedBucketSummary;
      } else {
        const scopedAdjusters = new Set([currentUserName]);
        (adjustersByBucket[currentBucket] || []).forEach(function(name) {
          const clean = String(name || '').trim();
          if (clean) scopedAdjusters.add(clean);
        });
        const bucketSummaryByKey = Object.create(null);
        const scopedIndex = adjusterGetIncomingIndex_({
          adjusters: Array.from(scopedAdjusters),
          includeRawCell: false
        });
        const scopedEntries = (scopedIndex && scopedIndex.entries) || [];
        scopedEntries.forEach(function(entry) {
          const adjuster = String(entry.adjuster || '').trim();
          if (!adjuster) return;
          const bucket = resolveAdjusterBucket(adjuster);
          if (!bucket || (currentBucket && bucket !== currentBucket)) return;
          const dateIso = String(entry.dateIso || '').trim();
          if (!dateIso) return;
          const department = String((output.adjusterDepartments || {})[adjuster] || '').trim();
          const countsAvailability = countsAgainstAvailability(entry.type || 'PTO', bucket, department);
          const summaryKey = bucket + '|' + dateIso;
          if ((entry.status === 'Approved' || entry.status === 'Pending') && countsAvailability) {
            if (!bucketSummaryByKey[summaryKey]) {
              bucketSummaryByKey[summaryKey] = {
                bucket: bucket,
                dateIso: dateIso,
                date: String(entry.dateText || ''),
                heldCount: 0,
                waitlistedCount: 0,
                halfDayAmHeld: 0,
                halfDayPmHeld: 0
              };
            }
            const summary = bucketSummaryByKey[summaryKey];
            const weight = adjusterRequestWeight_(entry.type || 'PTO');
            summary.heldCount = Number(summary.heldCount || 0) + weight;
            if (weight === 0.5) {
              const side = adjusterParseHalfDaySide_(entry.type || 'PTO');
              if (side === 'AM') summary.halfDayAmHeld = Number(summary.halfDayAmHeld || 0) + 0.5;
              if (side === 'PM') summary.halfDayPmHeld = Number(summary.halfDayPmHeld || 0) + 0.5;
            }
          }
          if (/^Waitlist(?:ed)?\d*$/i.test(String(entry.status || '')) && countsAvailability) {
            if (!bucketSummaryByKey[summaryKey]) {
              bucketSummaryByKey[summaryKey] = {
                bucket: bucket,
                dateIso: dateIso,
                date: String(entry.dateText || ''),
                heldCount: 0,
                waitlistedCount: 0,
                halfDayAmHeld: 0,
                halfDayPmHeld: 0
              };
            }
            const summary = bucketSummaryByKey[summaryKey];
            summary.waitlistedCount = Number(summary.waitlistedCount || 0) + 1;
          }
        });
        output.bucketDaySummary = Object.keys(bucketSummaryByKey)
          .map(function(key) { return bucketSummaryByKey[key]; })
          .sort(function(a, b) {
            const bucketCmp = String(a.bucket || '').localeCompare(String(b.bucket || ''));
            if (bucketCmp !== 0) return bucketCmp;
            return String(a.dateIso || '').localeCompare(String(b.dateIso || ''));
          });
      }
    }
  } catch (e) {
    output.error = e.toString();
    Logger.log(e);
  }

  if (typeof ptoBuildResponseMeta_ === 'function') {
    output.meta = ptoBuildResponseMeta_({
      partial: false,
      cacheHit: false,
      serverMs: adjusterPerfNow_() - t0,
      featureFlags: output.featureFlags
    });
  } else {
    output.meta = {
      generatedAtIso: new Date().toISOString(),
      dataVersion: '',
      partial: false,
      featureFlags: output.featureFlags
    };
  }

  if (cacheKey && !output.error) adjusterWriteCachedObject_(cacheKey, output, 600);
  adjusterPerfLog_('adjuster.getBootstrapData', {
    adjuster: String((output.currentUser && output.currentUser.name) || ''),
    requests: Array.isArray(output.requests) ? output.requests.length : 0,
    bucketSummary: Array.isArray(output.bucketDaySummary) ? output.bucketDaySummary.length : 0,
    cached: false,
    tookMs: adjusterPerfNow_() - t0
  });
  return output;
}

function adjusterBuildBucketDaySummaryFromFastIndex_(ss, bucket) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const targetBucket = String(bucket || '').trim();
  if (!targetBucket) return null;
  try {
    const bucketKey = (typeof ptoFastRequestNormalizeBucketKey_ === 'function')
      ? ptoFastRequestNormalizeBucketKey_(targetBucket)
      : String(targetBucket || '').toLowerCase().replace(/\s+/g, '').replace(/[._\-\/\\()]/g, '');
    let dailyIndex = null;
    const canUseCleanDailyIndex = (typeof ptoFastRequestSupportsIndexedReads_ === 'function')
      && ptoFastRequestSupportsIndexedReads_(workbook)
      && (typeof ptoFastRequestReadDailyIndexMap_ === 'function');
    if (canUseCleanDailyIndex) {
      dailyIndex = ptoFastRequestReadDailyIndexMap_(workbook) || {};
    } else {
      const pathStatus = (typeof ptoFastRequestGetPathStatus_ === 'function')
        ? (ptoFastRequestGetPathStatus_(workbook) || {})
        : {};
      const canRecomputeFromEntryIndex = String(pathStatus.reason || '') === 'indexes_dirty'
        && !(typeof ptoFastRequestDirtyReasonTouchesIncoming_ === 'function' && ptoFastRequestDirtyReasonTouchesIncoming_(pathStatus.lastDirtyReason))
        && (typeof ptoFastRequestReadEntryIndexState_ === 'function')
        && (typeof ptoFastRequestComputeDailyRecordsFromEntryIndex_ === 'function');
      if (!canRecomputeFromEntryIndex) return null;
      const entryState = ptoFastRequestReadEntryIndexState_(workbook) || {};
      const isoDates = Array.from(new Set((Array.isArray(entryState.rows) ? entryState.rows : []).map(function(rec) {
        return String((rec && rec.dateIso) || '').trim();
      }).filter(Boolean))).sort();
      if (!isoDates.length) return [];
      dailyIndex = ptoFastRequestComputeDailyRecordsFromEntryIndex_(workbook, targetBucket, isoDates, null) || {};
    }
    const out = [];
    Object.keys(dailyIndex).forEach(function(key) {
      const rec = dailyIndex[key] || {};
      if (String(rec.bucketKey || '').trim() !== bucketKey) return;
      const dateIso = String(rec.dateIso || '').trim();
      if (!dateIso) return;
      const heldUnits = Number(rec.heldUnits || 0);
      const waitlistMaxRank = Number(rec.waitlistMaxRank || 0);
      const halfDayAmUnits = Number(rec.halfDayAmUnits || 0);
      const halfDayPmUnits = Number(rec.halfDayPmUnits || 0);
      if (!(heldUnits > 0 || waitlistMaxRank > 0 || halfDayAmUnits > 0 || halfDayPmUnits > 0)) return;
      const dateObj = new Date(dateIso + 'T00:00:00');
      out.push({
        bucket: targetBucket,
        dateIso: dateIso,
        date: isNaN(dateObj) ? dateIso : dateObj.toDateString(),
        heldCount: heldUnits,
        waitlistedCount: waitlistMaxRank,
        halfDayAmHeld: halfDayAmUnits,
        halfDayPmHeld: halfDayPmUnits
      });
    });
    out.sort(function(a, b) {
      return String(a.dateIso || '').localeCompare(String(b.dateIso || ''));
    });
    return out;
  } catch (_) {
    return null;
  }
}

function getAdjusterAppData() {
  return adjusterBuildBootstrapData_();
}

function adjusterBuildClientMeta_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const ss = getConfiguredSpreadsheet_();
  const featureFlags = (typeof ptoGetFeatureFlags_ === 'function')
    ? ptoGetFeatureFlags_(ss)
    : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true };
  if (typeof ptoBuildResponseMeta_ === 'function') {
    return ptoBuildResponseMeta_({
      partial: true,
      source: 'adjuster_write',
      featureFlags: featureFlags,
      dataVersion: String(opts.dataVersion || ''),
      path: String(opts.path || ''),
      serverMs: (opts.serverMs != null) ? Number(opts.serverMs) : null
    });
  }
  return {
    generatedAtIso: new Date().toISOString(),
    dataVersion: String(opts.dataVersion || ((typeof ptoGetDataVersion_ === 'function') ? ptoGetDataVersion_() : '')),
    partial: true,
    featureFlags: featureFlags,
    path: String(opts.path || ''),
    serverMs: (opts.serverMs != null) ? Number(opts.serverMs) : undefined
  };
}


/**
 * Main Data Fetcher
 */
function getAppData() {
  const t0 = adjusterPerfNow_();
  const ss = getConfiguredSpreadsheet_();
  const auth = (typeof ptoAdjusterRequireAccess_ === 'function')
    ? ptoAdjusterRequireAccess_()
    : ptoRequireRole_(['ADJUSTER', 'ADMIN']);
  const email = String((auth && auth.email) || Session.getActiveUser().getEmail() || '').trim();
  const role = String((auth && auth.role) || getUserRole(email).role || '').trim().toUpperCase();
  const selectedAdjusterContext = (role === 'ADMIN' && typeof adminGetAdjusterContext_ === 'function')
    ? String(adminGetAdjusterContext_() || '').trim().toLowerCase()
    : '__none';
  const cacheKey = (typeof ptoBuildVersionedCacheKey_ === 'function')
    ? ptoBuildVersionedCacheKey_('adjuster_app_data_v5:' + String(email || '').toLowerCase().trim() + ':' + selectedAdjusterContext)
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
          if (!parsed.meta && typeof ptoBuildResponseMeta_ === 'function') {
            parsed.meta = ptoBuildResponseMeta_({
              partial: false,
              cacheHit: true,
              serverMs: adjusterPerfNow_() - t0,
              featureFlags: (typeof ptoGetFeatureFlags_ === 'function')
                ? ptoGetFeatureFlags_(ss)
                : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true }
            });
          } else if (parsed.meta && typeof parsed.meta === 'object') {
            parsed.meta.cacheHit = true;
            parsed.meta.serverMs = adjusterPerfNow_() - t0;
          }
          adjusterPerfLog_('adjuster.getAppData', { cached: true, tookMs: adjusterPerfNow_() - t0 });
          return parsed;
        }
      }
    } catch (_) {}
  }
  
  const output = {
    currentUser: { email: email, name: null, bucket: null, department: '', finalWritten: false },
    config: { autoApprovalLimit: 12, minimumDaysBefore: 1, noRequestsAfterIso: '' },
    currentCalendarYear: Number(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy')),
    holidays: [],
    companyHolidays: [],
    holidayBidDates: [],
    holidayBidOpenDates: [],
    holidayBidNotYetOpenDates: [],
    holidayBidCompletePendingDates: [],
    holidayBidBlockedDates: [],
    holidayBidOpenPeriods: [],
    capacityRules: [],
    requests: [],
    occurrenceRules: {},
    availabilityCountingRules: { hasRules: false, rules: [] },
    adjusterLeaveOptions: { hasRules: false, options: [] },
    adjusterDepartments: {},
    error: null,
    featureFlags: (typeof ptoGetFeatureFlags_ === 'function')
      ? ptoGetFeatureFlags_(ss)
      : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true }
  };

  try {
    // 1. CONFIGURATION
    const criteria = (typeof ptoGetApprovalCriteria_ === 'function')
      ? ptoGetApprovalCriteria_(ss)
      : { autoApprovalDays: 12, srDirectorRequiredAfterDays: 25, minimumDaysBefore: 1, noRequestsAfterIso: '' };
    output.config.autoApprovalLimit = Number(criteria.autoApprovalDays || 12);
    output.config.srDirectorRequiredAfterDays = Number(criteria.srDirectorRequiredAfterDays || 25);
    output.config.minimumDaysBefore = Number(criteria.minimumDaysBefore || 1);
    output.config.noRequestsAfterIso = String(criteria.noRequestsAfterIso || '').trim();

    // 2. HOLIDAYS
    const holidayValues = adjusterReadSheetValues_(ss, 'Holidays');
    if (holidayValues && holidayValues.length > 1) {
      const data = holidayValues.slice(1).map(r => (r || []).slice(0, 2));
      output.companyHolidays = data.filter(r => r[1]).map(r => new Date(r[1]).toDateString());
    }
    output.holidays = (output.companyHolidays || []).slice();
    output.holidayBidDates = (typeof getHolidayBidDateStrings_ === 'function') ? getHolidayBidDateStrings_(ss) : [];
    output.holidayBidOpenDates = (typeof getHolidayBidOpenDateStrings_ === 'function') ? getHolidayBidOpenDateStrings_(ss) : [];
    const tz = Session.getScriptTimeZone();
    const bidPeriods = (typeof hbGetPeriods_ === 'function') ? hbGetPeriods_(ss) : [];
    const openPeriods = bidPeriods
      .filter(p => p && p.open && !p.complete)
      .map(p => ({
        row: Number(p.row || 0),
        startIso: Utilities.formatDate(new Date(p.start), tz, 'yyyy-MM-dd'),
        endIso: Utilities.formatDate(new Date(p.end), tz, 'yyyy-MM-dd'),
        startText: String(p.startText || ''),
        endText: String(p.endText || '')
      }));
    output.holidayBidOpenPeriods = openPeriods;
    const bidState = (typeof hbBuildDateStateSets_ === 'function')
      ? hbBuildDateStateSets_(ss)
      : { open: output.holidayBidOpenDates, completePending: [], notYetOpen: [], blocked: [] };
    output.holidayBidOpenDates = Array.isArray(bidState.open) ? bidState.open.slice() : output.holidayBidOpenDates;
    output.holidayBidNotYetOpenDates = Array.isArray(bidState.notYetOpen) ? bidState.notYetOpen.slice() : [];
    output.holidayBidCompletePendingDates = Array.isArray(bidState.completePending) ? bidState.completePending.slice() : [];
    output.holidayBidBlockedDates = Array.isArray(bidState.blocked) ? bidState.blocked.slice() : [];

    // 3. CAPACITY RULES
    const capValues = adjusterReadSheetValues_(ss, 'Bucket Capacity');
    const capAltValues = (!capValues || capValues.length < 2) ? adjusterReadSheetValues_(ss, 'BucketCapacity') : capValues;
    if (capAltValues && capAltValues.length > 1) {
      const data = capAltValues.slice(1).map(r => (r || []).slice(0, 5));
      output.capacityRules = data.filter(r => r[0] !== ""); 
    }

    // 3b. OCCURRENCE RULES (Type in column A, subtypes in columns B+)
    const occData = adjusterReadSheetValues_(ss, 'Occurrences');
    if (occData && occData.length > 1) {
      for (let i = 1; i < occData.length; i++) {
        const row = occData[i];
        const type = String(row[0] || '').trim();
        if (!type) continue;
        if (!output.occurrenceRules[type]) output.occurrenceRules[type] = [];
        const subtypeSet = new Set(output.occurrenceRules[type]);

        for (let c = 1; c < row.length; c++) {
          const subtype = String(row[c] || '').trim();
          if (subtype) subtypeSet.add(subtype);
        }
        output.occurrenceRules[type] = Array.from(subtypeSet);
      }
    }

    const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
      ? ptoGetAvailabilityCountingRules_(ss)
      : { hasRules: false, rules: [], compiled: [] };
    const adjusterLeaveRulesData = (typeof ptoGetAdjusterLeaveRules_ === 'function')
      ? ptoGetAdjusterLeaveRules_(ss)
      : { hasRules: false, rules: [], compiled: [] };
    output.availabilityCountingRules = (typeof ptoGetAvailabilityCountingRulesForClient_ === 'function')
      ? ptoGetAvailabilityCountingRulesForClient_(ss)
      : {
          hasRules: !!availabilityRulesData.hasRules,
          rules: Array.isArray(availabilityRulesData.rules) ? availabilityRulesData.rules.slice() : []
        };
    const countsAgainstAvailabilityCache = Object.create(null);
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
        out = isPtoUsageType_(rawType);
      }
      countsAgainstAvailabilityCache[cacheKey] = !!out;
      return !!out;
    };

    // 4. IDENTIFY USER
    const mgrDataRaw = adjusterReadSheetValues_(ss, 'Managers');
    const adjData = adjusterReadSheetValues_(ss, 'Adjusters');
    
    const adjusterBucketMap = {};
    const adjustersByBucket = Object.create(null);

    if (mgrDataRaw && mgrDataRaw.length && adjData && adjData.length) {
      const mgrMap = {};
      if (mgrDataRaw.length > 1) {
        const mgrHeaders = (mgrDataRaw[0] || []).map(h => String(h || '').trim());
        const mgrNorm = mgrHeaders.map(h => String(h || '').toLowerCase().replace(/[^a-z0-9]/g, ''));
        const findMgrIdx = (candidates, fallback) => {
          for (let i = 0; i < candidates.length; i++) {
            const token = String(candidates[i] || '').toLowerCase().replace(/[^a-z0-9]/g, '');
            const idx = mgrNorm.indexOf(token);
            if (idx >= 0) return idx;
          }
          return fallback;
        };
        const iMgrName = findMgrIdx(['Manager Name', 'Manager', 'Name'], 0);
        const iMgrBucket = findMgrIdx(['Bucket', 'Team', 'Bucket/Team'], 3);
        const mgrData = mgrDataRaw.slice(1);
        mgrData.forEach(r => {
          const managerName = String((r && r[iMgrName]) || '').trim();
          const managerBucket = String((r && r[iMgrBucket]) || '').trim();
          if (managerName) mgrMap[managerName] = managerBucket;
        });
      }

      const headers = (adjData[0] || []).map(h => String(h || '').trim());
      const normalizedHeaders = headers.map(h => String(h || '').toLowerCase().replace(/[^a-z0-9]/g, ''));
      const findIdx = (candidates, fallback) => {
        for (let i = 0; i < candidates.length; i++) {
          const token = String(candidates[i] || '').toLowerCase().replace(/[^a-z0-9]/g, '');
          const idx = normalizedHeaders.indexOf(token);
          if (idx >= 0) return idx;
        }
        return fallback;
      };

      const iAdjuster = findIdx(['Adjuster', 'Employee', 'Name'], 0);
      const iManager = findIdx(['Manager'], 1);
      const iEmail = findIdx(['Work email', 'Work Email', 'Email'], 2);
      const iDepartment = findIdx(['Department', 'Dept'], -1);
      const iFinalWritten = findIdx(['Final Written', 'FinalWritten'], -1);
      const iBucket = findIdx(['Bucket', 'Team', 'Bucket/Team'], -1);
      const iBucketOverride = findIdx(['Bucket Override', 'BucketOverride'], -1);
      const iStatus = findIdx(['Status', 'Employment Status', 'Roster Status', 'Active'], -1);

      const adjRows = adjData.slice(1);
      adjRows.forEach(r => {
        const adjusterName = String((r && r[iAdjuster]) || '').trim();
        if (!adjusterName) return;
        const directBucket = String((iBucketOverride >= 0 ? r[iBucketOverride] : '') || String((iBucket >= 0 ? r[iBucket] : '') || '')).trim();
        const managerBucket = String(mgrMap[r[iManager]] || '').trim();
        const departmentValue = String((iDepartment >= 0 ? r[iDepartment] : '') || '').trim();
        const bucketValue = directBucket || managerBucket;
        adjusterBucketMap[adjusterName] = bucketValue;
        adjusterBucketMap[String(adjusterName).toLowerCase().replace(/[^a-z0-9]+/g, '')] = bucketValue;
        output.adjusterDepartments[adjusterName] = departmentValue;
        if (bucketValue) {
          if (!adjustersByBucket[bucketValue]) adjustersByBucket[bucketValue] = [];
          adjustersByBucket[bucketValue].push(adjusterName);
        }
      });

      let userRow = null;
      if (role === 'ADMIN' && adminHasAdjusterContext_()) {
        userRow = adminResolveProxyAdjuster_(adjRows, iAdjuster);
      }
      if (!userRow) {
        userRow = adjRows.find(r => r[iEmail] && r[iEmail].toString().toLowerCase() === email.toLowerCase());
      }
      if (!userRow && role === 'ADMIN') {
        userRow = adminResolveProxyAdjuster_(adjRows, iAdjuster);
      }
      
      if (userRow) {
        if (typeof ptoRosterRowIsInactive_ === 'function' && ptoRosterRowIsInactive_(userRow, iStatus, headers[iStatus] || '')) {
          output.error = (typeof ptoAdjusterInactiveMessage_ === 'function')
            ? ptoAdjusterInactiveMessage_()
            : 'Adjuster is marked Inactive, please speak to your manager to obtain access.';
        }
        output.currentUser.name = userRow[iAdjuster];
        const directBucket = String((iBucketOverride >= 0 ? userRow[iBucketOverride] : '') || String((iBucket >= 0 ? userRow[iBucket] : '') || '')).trim();
        const managerBucket = String(mgrMap[userRow[iManager]] || '').trim();
        output.currentUser.bucket = directBucket || managerBucket;
        output.currentUser.department = String((iDepartment >= 0 ? userRow[iDepartment] : '') || '').trim();
        output.currentUser.adminProxy = (role === 'ADMIN');
        output.currentUser.myApprovedPtoCurrentYear = 0;
        if (iFinalWritten >= 0) {
          const val = userRow[iFinalWritten];
          const str = String(val == null ? '' : val).trim().toLowerCase();
          output.currentUser.finalWritten = (val === true || str === 'true' || str === 'yes' || str === 'y' || str === '1');
        }
        if (!output.error) {
          output.adjusterLeaveOptions = adjusterResolveCurrentUserLeaveOptions_(ss, output.currentUser, adjusterLeaveRulesData);
        }
      } else {
        output.error = (typeof ptoAdjusterNoAccessMessage_ === 'function')
          ? ptoAdjusterNoAccessMessage_()
          : 'No access. See your manager if needed.';
      }
    }

    // 5. INCOMING REQUESTS (shared parsed index)
    const currentUserName = String((output.currentUser && output.currentUser.name) || '').trim();
    const currentUserKey = adjusterNormalizePersonKey_(currentUserName);
    const currentBucket = String((output.currentUser && output.currentUser.bucket) || '').trim();
    const scopedAdjusters = new Set();
    if (currentUserName) scopedAdjusters.add(currentUserName);
    const peerAdjusters = adjustersByBucket[currentBucket] || [];
    peerAdjusters.forEach(name => scopedAdjusters.add(String(name || '').trim()));
    const incomingIndex = adjusterGetIncomingIndex_(
      scopedAdjusters.size
        ? { adjusters: Array.from(scopedAdjusters), includeRawCell: false }
        : { includeRawCell: false }
    );
    const incomingEntries = (incomingIndex && incomingIndex.entries) || [];
    const myRawCellByEntryKey = Object.create(null);
    if (currentUserName) {
      const mineIndex = adjusterGetIncomingIndex_({
        adjusters: [currentUserName],
        includeRawCell: true
      });
      const mineEntries = (mineIndex && mineIndex.entries) || [];
      mineEntries.forEach(entry => {
        const key = [
          String(entry.adjuster || '').trim(),
          String(entry.row || ''),
          String(entry.col || ''),
          String(entry.entryIndex || 0),
          String(entry.dateIso || ''),
          String(entry.type || ''),
          String(entry.status || '')
        ].join('|');
        myRawCellByEntryKey[key] = String(entry.rawCell || '');
      });
    }
    incomingEntries.forEach(entry => {
      const adjuster = String(entry.adjuster || '').trim();
      if (!adjuster) return;
      const adjusterKey = adjusterNormalizePersonKey_(adjuster);
      const bucket = adjusterBucketMap[adjuster] || adjusterBucketMap[String(adjuster).toLowerCase().replace(/[^a-z0-9]+/g, '')] || '';
      const department = String((output.adjusterDepartments || {})[adjuster] || '').trim();
      const isMine = !!currentUserKey && adjusterKey === currentUserKey;
      const isSameBucket = !!currentBucket && bucket === currentBucket;
      if (!isMine && !isSameBucket) return;
      const entryKey = [
        adjuster,
        String(entry.row || ''),
        String(entry.col || ''),
        String(entry.entryIndex || 0),
        String(entry.dateIso || ''),
        String(entry.type || ''),
        String(entry.status || '')
      ].join('|');
      output.requests.push({
        date: String(entry.dateText || ''),
        dateIso: String(entry.dateIso || ''),
        adjuster: adjuster,
        bucket: bucket,
        department: department,
        type: String(entry.type || 'PTO'),
        status: String(entry.status || ''),
        countsAgainstAvailability: countsAgainstAvailability(entry.type || 'PTO', bucket, department),
        countsAgainstPto: adjusterCountsTowardApprovedPto_(entry.type || 'PTO', { bucket: bucket, department: department }, output.occurrenceRules || {}, adjusterLeaveRulesData, ss),
        rawCell: isMine
          ? String(myRawCellByEntryKey[entryKey] || entry.rawCell || '')
          : ''
      });
      if (isMine && String(entry.status || '').trim() === 'Approved') {
        const d = new Date(entry.dateText);
        if (!isNaN(d) &&
            d.getFullYear() === Number(output.currentCalendarYear || 0) &&
            adjusterCountsTowardApprovedPto_(entry.type || 'PTO', output.currentUser, output.occurrenceRules, adjusterLeaveRulesData, ss)) {
          output.currentUser.myApprovedPtoCurrentYear =
            Number(output.currentUser.myApprovedPtoCurrentYear || 0) + adjusterRequestWeight_(entry.type || 'PTO');
        }
      }
    });

  } catch (e) {
    output.error = e.toString();
    Logger.log(e);
  }

  if (typeof ptoBuildResponseMeta_ === 'function') {
    output.meta = ptoBuildResponseMeta_({
      partial: false,
      cacheHit: false,
      serverMs: adjusterPerfNow_() - t0,
      featureFlags: output.featureFlags
    });
  } else {
    output.meta = {
      generatedAtIso: new Date().toISOString(),
      dataVersion: '',
      partial: false,
      featureFlags: output.featureFlags
    };
  }

  if (cacheKey && !output.error) {
    try {
      const raw = JSON.stringify(output);
      try { CacheService.getScriptCache().put(cacheKey, raw, 600); } catch (_) {}
      if (typeof ptoCachePutLarge_ === 'function') {
        try { ptoCachePutLarge_(CacheService.getScriptCache(), cacheKey, raw, 600); } catch (_) {}
      }
    } catch (_) {}
  }
  adjusterPerfLog_('adjuster.getAppData', {
    adjuster: String((output.currentUser && output.currentUser.name) || ''),
    requests: Array.isArray(output.requests) ? output.requests.length : 0,
    cached: false,
    tookMs: adjusterPerfNow_() - t0
  });
  return output;
}

function submitHolidayBidRequest(payload) {
  return submitHolidayBidRequests([payload || {}]);
}

function adjusterNormalizeHolidayBidReplacementPeriods_(periods) {
  const out = [];
  const seen = Object.create(null);
  (Array.isArray(periods) ? periods : []).forEach(function(period) {
    if (!period) return;
    const row = Number(period.row || 0);
    const start = new Date(period.start);
    const end = new Date(period.end);
    if (!row || isNaN(start) || isNaN(end)) return;
    start.setHours(0, 0, 0, 0);
    end.setHours(0, 0, 0, 0);
    const key = `${row}|${start.getTime()}|${end.getTime()}`;
    if (seen[key]) return;
    seen[key] = true;
    out.push({
      row: row,
      start: start,
      end: end
    });
  });
  return out;
}

function adjusterHolidayBidEntryDateObj_(entry) {
  const source = entry || {};
  const candidates = [source.dateIso, source.dateMdy, source.date];
  for (let i = 0; i < candidates.length; i++) {
    const raw = String(candidates[i] || '').trim();
    if (!raw) continue;
    const parsed = (typeof adjusterParseDateInputLocal_ === 'function')
      ? adjusterParseDateInputLocal_(raw)
      : new Date(raw);
    if (isNaN(parsed)) continue;
    parsed.setHours(0, 0, 0, 0);
    return parsed;
  }
  return null;
}

function adjusterIsReplaceableHolidayBidEntry_(entry, periods) {
  const targetPeriods = Array.isArray(periods) ? periods : [];
  if (!entry || !targetPeriods.length) return false;
  const type = String(entry.type || '').trim();
  const status = String(entry.status || '').trim();
  if (!/^holiday\s*bid\b/i.test(type)) return false;
  if (!/^(Pending|Waitlist(?:ed)?\d*)$/i.test(status)) return false;
  const dateObj = adjusterHolidayBidEntryDateObj_(entry);
  if (!dateObj) return false;
  for (let i = 0; i < targetPeriods.length; i++) {
    const period = targetPeriods[i];
    if (dateObj >= period.start && dateObj <= period.end) return true;
  }
  return false;
}

function adjusterCancelPendingHolidayBidEntriesForPeriods_(ss, adjusterName, periods) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const targetPeriods = adjusterNormalizeHolidayBidReplacementPeriods_(periods);
  if (!String(adjusterName || '').trim() || !targetPeriods.length) {
    return { ok: true, changed: false, cancelledCount: 0, cancelledDates: [] };
  }
  let cancelledCount = 0;
  const cancelledDates = new Set();
  const mutateRes = (typeof ptoMutateIncomingRequestRow_ === 'function')
    ? ptoMutateIncomingRequestRow_({
        ss: workbook,
        adjusterName: adjusterName,
        updater: function(ctx) {
          const row = (ctx && Array.isArray(ctx.rowData)) ? ctx.rowData.slice() : [];
          let changedAny = false;
          for (let c = 1; c < row.length; c++) {
            const cell = row[c];
            if (typeof cell !== 'string' || !cell.includes('.')) continue;
            const entries = parseIncomingRequestCellDetailed_(cell, ctx.canonicalName || adjusterName);
            if (!entries.length) continue;
            let changed = false;
            entries.forEach(function(entry) {
              if (!adjusterIsReplaceableHolidayBidEntry_(entry, targetPeriods)) return;
              const dateObj = adjusterHolidayBidEntryDateObj_(entry);
              if (!dateObj) return;
              entry.status = 'Cancelled';
              changed = true;
              changedAny = true;
              cancelledCount++;
              cancelledDates.add(dateObj.toDateString());
            });
            if (!changed) continue;
            row[c] = formatIncomingRequestCellDetailed_(entries, ctx.canonicalName || adjusterName);
          }
          return {
            changed: changedAny,
            rowData: row
          };
        }
      })
    : { ok: true, changed: false };
  if (mutateRes && mutateRes.ok === false) {
    return mutateRes;
  }
  return {
    ok: true,
    changed: !!(mutateRes && mutateRes.changed),
    cancelledCount: cancelledCount,
    cancelledDates: Array.from(cancelledDates).sort(function(a, b) { return new Date(a) - new Date(b); })
  };
}

function adjusterExtractHolidayBidPreference_(typeText) {
  if (typeof hbExtractPreferenceFromType_ === 'function') {
    const pref = Number(hbExtractPreferenceFromType_(typeText));
    if (Number.isFinite(pref) && pref > 0) return pref;
  }
  const text = String(typeText || '');
  let match = text.match(/\b(?:preference|pref)\s*#?\s*(\d+)\b/i);
  if (!match) match = text.match(/\bP(?:ref(?:erence)?)?\s*(\d+)\b/i);
  const pref = match ? Number(match[1]) : NaN;
  return Number.isFinite(pref) && pref > 0 ? pref : NaN;
}

function adjusterFindOpenHolidayBidPeriodForDate_(periods, dateObj) {
  const target = new Date(dateObj);
  if (isNaN(target)) return null;
  target.setHours(0, 0, 0, 0);
  const normalized = adjusterNormalizeHolidayBidReplacementPeriods_(periods);
  for (let i = 0; i < normalized.length; i++) {
    const period = normalized[i];
    if (target >= period.start && target <= period.end) return period;
  }
  return null;
}

function adjusterMatchesEditableHolidayBidEntry_(entry, originalDateObj, originalPreference) {
  if (!entry) return false;
  const type = String(entry.type || '').trim();
  const status = String(entry.status || '').trim();
  if (!/^holiday\s*bid\b/i.test(type)) return false;
  if (!/^(Pending|Waitlist(?:ed)?\d*)$/i.test(status)) return false;
  const entryDate = adjusterHolidayBidEntryDateObj_(entry);
  if (!entryDate || !originalDateObj || isNaN(originalDateObj)) return false;
  if (entryDate.getTime() !== originalDateObj.getTime()) return false;
  const targetPreference = Number(originalPreference);
  if (!Number.isFinite(targetPreference) || targetPreference <= 0) return true;
  return adjusterExtractHolidayBidPreference_(type) === targetPreference;
}

function submitHolidayBidRequests(payloads) {
  if (typeof ptoAdjusterRequireAccess_ === 'function') ptoAdjusterRequireAccess_();
  const ss = getConfiguredSpreadsheet_();
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');

  const data = getAdjusterAppData();
  const user = data.currentUser || {};
  if (!user.name || !user.bucket) throw new Error('Unauthorized: User not recognized.');
  const items = Array.isArray(payloads) ? payloads : [];
  if (!items.length) throw new Error('No Holiday Bid requests to submit.');

  const periods = (typeof hbGetPeriods_ === 'function') ? hbGetPeriods_(ss) : [];
  const periodByRow = {};
  periods.forEach(p => { periodByRow[Number(p.row || 0)] = p; });
  const holidaySet = new Set((data.holidays || []).map(h => String(h || '')));
  const replaceablePeriods = adjusterNormalizeHolidayBidReplacementPeriods_(
    items
      .map(function(payload) {
        const periodRow = Number((payload || {}).periodRow);
        const period = periodByRow[periodRow];
        return (period && period.open && !period.complete) ? period : null;
      })
      .filter(Boolean)
  );
  const liveEntries = (typeof adjusterGetLiveIncomingEntriesForAdjuster_ === 'function')
    ? adjusterGetLiveIncomingEntriesForAdjuster_(ss, user.name)
    : [];
  const existingByDate = new Set(
    liveEntries
      .filter(r => {
        if (!r) return false;
        const status = String(r.status || '').trim();
        if (!/^(Approved|Pending|Waitlist(?:ed)?\d*)$/i.test(status)) return false;
        if (adjusterIsReplaceableHolidayBidEntry_(r, replaceablePeriods)) return false;
        return true;
      })
      .map(r => String(r.date || ''))
  );
  const reservedByDate = new Set(Array.from(existingByDate));

  const requestedRows = [];
  const skippedDates = [];
  const rejectedRows = [];
  const acceptedPeriodRows = new Set();
  const submittedDateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'M/d/yyyy');

  for (let i = 0; i < items.length; i++) {
    const payload = items[i] || {};
    const periodRow = Number(payload.periodRow);
    const preference = Number(payload.preference);
    const start = adjusterParseDateInputLocal_(payload.startDate);
    const endRaw = payload.endDate ? adjusterParseDateInputLocal_(payload.endDate) : new Date(start);
    if (!periodRow || !Number.isFinite(preference) || preference <= 0) {
      rejectedRows.push({ row: i + 1, reason: 'Preference must be a positive number.' });
      continue;
    }
    if (isNaN(start) || isNaN(endRaw)) {
      rejectedRows.push({ row: i + 1, reason: 'Invalid start or end date.' });
      continue;
    }

    const period = periodByRow[periodRow];
    if (!period || !(period.open && !period.complete)) {
      rejectedRows.push({ row: i + 1, reason: 'Selected Holiday Bid period is not open.' });
      continue;
    }

    const from = new Date(Math.min(start.getTime(), endRaw.getTime()));
    const to = new Date(Math.max(start.getTime(), endRaw.getTime()));
    from.setHours(0, 0, 0, 0);
    to.setHours(0, 0, 0, 0);
    if (from < period.start || to > period.end) {
      rejectedRows.push({ row: i + 1, reason: 'Selected dates must be inside the open period.' });
      continue;
    }

    const typeValue = (typeof hbBuildHolidayBidType_ === 'function')
      ? hbBuildHolidayBidType_(preference, '')
      : `Holiday Bid - Pref ${preference}`;
    let acceptedForRow = 0;

    for (let d = new Date(from); d <= to; d.setDate(d.getDate() + 1)) {
      const day = d.getDay();
      if (day === 0 || day === 6) continue;
      const ds = new Date(d).toDateString();
      if (holidaySet.has(ds)) { skippedDates.push(ds); continue; }
      if (reservedByDate.has(ds)) { skippedDates.push(ds); continue; }
      if (typeof hbCanAdjusterRequestDate_ === 'function' && !hbCanAdjusterRequestDate_(ss, d)) { skippedDates.push(ds); continue; }
      reservedByDate.add(ds);
      acceptedForRow++;
      requestedRows.push({
        dateObj: new Date(d),
        periodRow: periodRow,
        typeValue: typeValue
      });
    }
    if (!acceptedForRow) {
      rejectedRows.push({ row: i + 1, reason: 'No eligible business days found for this option.' });
    } else {
      acceptedPeriodRows.add(periodRow);
    }
  }
  if (!requestedRows.length) {
    return {
      ok: false,
      created: 0,
      skippedDates: Array.from(new Set(skippedDates)),
      rejectedRows: rejectedRows
    };
  }

  const periodsToReplace = adjusterNormalizeHolidayBidReplacementPeriods_(
    Array.from(acceptedPeriodRows).map(function(rowNum) { return periodByRow[Number(rowNum)]; }).filter(Boolean)
  );
  if (periodsToReplace.length) {
    const replaceRes = adjusterCancelPendingHolidayBidEntriesForPeriods_(ss, user.name, periodsToReplace);
    if (!replaceRes || replaceRes.ok === false) {
      throw new Error((replaceRes && replaceRes.message) || 'Unable to refresh existing Holiday Bid requests.');
    }
  }

  const newCells = requestedRows.map(row => {
    const dateObj = row.dateObj;
    const reqDateFormatted = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'M/d/yyyy');
    const requestPayload = `${reqDateFormatted}.${row.typeValue}.${submittedDateStr}.Pending`;
    return `${user.name}.${requestPayload}`;
  });
  if (typeof ptoAppendIncomingRequestCells_ === 'function') {
    const writeRes = ptoAppendIncomingRequestCells_({
      ss: ss,
      adjusterName: user.name,
      newCells: newCells,
      clientTxnId: ptoExtractClientTxnId_(items[0], '')
    });
    if (!writeRes || writeRes.ok === false) {
      throw new Error((writeRes && writeRes.message) || 'Unable to write Holiday Bid requests.');
    }
  }
  return {
    ok: true,
    created: newCells.length,
    skippedDates: Array.from(new Set(skippedDates)),
    rejectedRows: rejectedRows
  };
}

function deleteHolidayBidRequest(payload) {
  if (typeof ptoAdjusterRequireAccess_ === 'function') ptoAdjusterRequireAccess_();
  const request = (payload && typeof payload === 'object') ? payload : {};
  const ss = getConfiguredSpreadsheet_();
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');

  const data = getAdjusterAppData();
  const user = data.currentUser || {};
  if (!user.name) throw new Error('User not found.');

  const originalDate = adjusterParseDateInputLocal_(request.dateIso || request.date || request.originalDateIso || '');
  const originalPreference = Number(request.preference || request.originalPreference);
  if (!originalDate || isNaN(originalDate)) throw new Error('Holiday Bid date is required.');
  originalDate.setHours(0, 0, 0, 0);

  let deleted = false;
  const mutateRes = (typeof ptoMutateIncomingRequestRow_ === 'function')
    ? ptoMutateIncomingRequestRow_({
        ss: ss,
        adjusterName: user.name,
        clientTxnId: ptoExtractClientTxnId_(request, ''),
        updater: function(ctx) {
          const row = (ctx && Array.isArray(ctx.rowData)) ? ctx.rowData.slice() : [];
          let changedAny = false;
          for (let c = 1; c < row.length; c++) {
            const cell = row[c];
            if (typeof cell !== 'string' || !cell.includes('.')) continue;
            const entries = parseIncomingRequestCellDetailed_(cell, ctx.canonicalName || user.name);
            if (!entries.length) continue;
            let changed = false;
            entries.forEach(function(entry) {
              if (!adjusterMatchesEditableHolidayBidEntry_(entry, originalDate, originalPreference)) return;
              entry.status = 'Cancelled';
              changed = true;
              changedAny = true;
              deleted = true;
            });
            if (!changed) continue;
            row[c] = formatIncomingRequestCellDetailed_(entries, ctx.canonicalName || user.name);
          }
          return { changed: changedAny, rowData: row };
        }
      })
    : { ok: false, message: 'Holiday Bid editing is not available in this environment.' };
  if (mutateRes && mutateRes.ok === false) {
    throw new Error(String(mutateRes.message || 'Unable to delete Holiday Bid request.'));
  }
  if (!deleted) throw new Error('Holiday Bid request not found.');

  const promotionBucket = adjusterResolveBucket_(ss, user.name, user.bucket);
  if (promotionBucket) {
    promoteWaitlistedRequestsForBucketDate_(ss, reqSheet, promotionBucket, originalDate, data.capacityRules || []);
  } else if (typeof promoteAllWaitlistedRequests_ === 'function') {
    promoteAllWaitlistedRequests_(ss, data.capacityRules || []);
  }

  const originalIso = Utilities.formatDate(originalDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  ptoWriteAuditEvent_({
    action: 'adjuster_holiday_bid_deleted',
    targetAdjuster: user.name,
    targetDate: originalIso,
    requestType: 'Holiday Bid',
    fromStatus: 'Pending/Waitlist',
    toStatus: 'Cancelled',
    source: 'adjuster.deleteHolidayBidRequest',
    context: {
      preference: Number.isFinite(originalPreference) ? originalPreference : null,
      requestedDates: [originalIso],
      requestedDayCount: 1,
      requestedUnits: 1,
      requestedHours: 8
    }
  });
  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('adjusterDeleteHolidayBidRequest');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  return {
    ok: true,
    deletedDateIso: originalIso,
    meta: adjusterBuildClientMeta_({ path: 'fallback' })
  };
}

function editHolidayBidRequest(payload) {
  if (typeof ptoAdjusterRequireAccess_ === 'function') ptoAdjusterRequireAccess_();
  const request = (payload && typeof payload === 'object') ? payload : {};
  const ss = getConfiguredSpreadsheet_();
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');

  const data = getAdjusterAppData();
  const user = data.currentUser || {};
  if (!user.name || !user.bucket) throw new Error('Unauthorized: User not recognized.');

  const originalDate = adjusterParseDateInputLocal_(request.originalDateIso || request.originalDate || request.dateIso || '');
  const newDate = adjusterParseDateInputLocal_(request.dateIso || request.newDateIso || request.date || '');
  const originalPreference = Number(request.originalPreference || request.preference);
  const newPreference = Number(request.preference || request.newPreference);
  if (!originalDate || isNaN(originalDate)) throw new Error('Original Holiday Bid date is required.');
  if (!newDate || isNaN(newDate)) throw new Error('Updated Holiday Bid date is required.');
  if (!Number.isFinite(newPreference) || newPreference <= 0) throw new Error('Holiday Bid preference must be a positive number.');
  originalDate.setHours(0, 0, 0, 0);
  newDate.setHours(0, 0, 0, 0);
  if (newDate.getDay() === 0 || newDate.getDay() === 6) throw new Error('Holiday Bid dates must be business days.');

  const openPeriods = (typeof hbGetPeriods_ === 'function')
    ? hbGetPeriods_(ss).filter(function(period) { return period && period.open && !period.complete; })
    : [];
  if (!adjusterFindOpenHolidayBidPeriodForDate_(openPeriods, newDate)) {
    throw new Error('Selected Holiday Bid date must be inside an open Holiday Bid period.');
  }

  const newDateStr = newDate.toDateString();
  const holidaySet = new Set((data.holidays || []).map(function(v) { return String(v || ''); }));
  if (holidaySet.has(newDateStr)) throw new Error('Holiday Bid requests cannot be placed on holidays.');
  if (typeof hbCanAdjusterRequestDate_ === 'function' && !hbCanAdjusterRequestDate_(ss, newDate)) {
    throw new Error('Selected Holiday Bid date is not currently open for requests.');
  }

  const originalIso = Utilities.formatDate(originalDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const liveEntries = (typeof adjusterGetLiveIncomingEntriesForAdjuster_ === 'function')
    ? adjusterGetLiveIncomingEntriesForAdjuster_(ss, user.name)
    : [];
  const existingByDate = new Set(
    liveEntries
      .filter(function(entry) {
        if (!entry) return false;
        const status = String(entry.status || '').trim();
        if (!/^(Approved|Pending|Waitlist(?:ed)?\d*)$/i.test(status)) return false;
        const entryIso = String(entry.dateIso || '').trim();
        if (entryIso === originalIso && adjusterMatchesEditableHolidayBidEntry_(entry, originalDate, originalPreference)) return false;
        return true;
      })
      .map(function(entry) { return String(entry.date || ''); })
      .filter(Boolean)
  );
  if (newDate.getTime() !== originalDate.getTime() && existingByDate.has(newDateStr)) {
    throw new Error('Another active request already exists for the selected date.');
  }

  const nextType = (typeof hbBuildHolidayBidType_ === 'function')
    ? hbBuildHolidayBidType_(newPreference, '')
    : `Holiday Bid - Pref ${newPreference}`;
  const submittedMdy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'M/d/yyyy');
  let updated = false;
  const mutateRes = (typeof ptoMutateIncomingRequestRow_ === 'function')
    ? ptoMutateIncomingRequestRow_({
        ss: ss,
        adjusterName: user.name,
        clientTxnId: ptoExtractClientTxnId_(request, ''),
        updater: function(ctx) {
          const row = (ctx && Array.isArray(ctx.rowData)) ? ctx.rowData.slice() : [];
          let changedAny = false;
          for (let c = 1; c < row.length; c++) {
            const cell = row[c];
            if (typeof cell !== 'string' || !cell.includes('.')) continue;
            const entries = parseIncomingRequestCellDetailed_(cell, ctx.canonicalName || user.name);
            if (!entries.length) continue;
            let changed = false;
            entries.forEach(function(entry) {
              if (!adjusterMatchesEditableHolidayBidEntry_(entry, originalDate, originalPreference)) return;
              entry.dateMdy = toMdy_(newDate);
              entry.type = nextType;
              entry.submittedMdy = submittedMdy;
              changed = true;
              changedAny = true;
              updated = true;
            });
            if (!changed) continue;
            row[c] = formatIncomingRequestCellDetailed_(entries, ctx.canonicalName || user.name);
          }
          return { changed: changedAny, rowData: row };
        }
      })
    : { ok: false, message: 'Holiday Bid editing is not available in this environment.' };
  if (mutateRes && mutateRes.ok === false) {
    throw new Error(String(mutateRes.message || 'Unable to edit Holiday Bid request.'));
  }
  if (!updated) throw new Error('Holiday Bid request not found.');

  if (newDate.getTime() !== originalDate.getTime()) {
    const promotionBucket = adjusterResolveBucket_(ss, user.name, user.bucket);
    if (promotionBucket) {
      promoteWaitlistedRequestsForBucketDate_(ss, reqSheet, promotionBucket, originalDate, data.capacityRules || []);
    } else if (typeof promoteAllWaitlistedRequests_ === 'function') {
      promoteAllWaitlistedRequests_(ss, data.capacityRules || []);
    }
  }

  const newIso = Utilities.formatDate(newDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  ptoWriteAuditEvent_({
    action: 'adjuster_holiday_bid_edited',
    targetAdjuster: user.name,
    targetDate: newIso,
    requestType: nextType,
    fromStatus: 'Pending/Waitlist',
    toStatus: 'Pending/Waitlist',
    source: 'adjuster.editHolidayBidRequest',
    context: {
      originalDateIso: originalIso,
      updatedDateIso: newIso,
      originalPreference: Number.isFinite(originalPreference) ? originalPreference : null,
      updatedPreference: newPreference,
      requestedDates: [newIso],
      requestedDayCount: 1,
      requestedUnits: 1,
      requestedHours: 8
    }
  });
  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('adjusterEditHolidayBidRequest');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  return {
    ok: true,
    dateIso: newIso,
    preference: newPreference,
    type: nextType,
    status: 'Pending',
    meta: adjusterBuildClientMeta_({ path: 'fallback' })
  };
}

/**
 * Handle New Requests (NEW SCHEMA WRITER)
 */
function submitRequest(payload) {
  if (typeof ptoAdjusterRequireAccess_ === 'function') ptoAdjusterRequireAccess_();
  const requestStartedAt = adjusterPerfNow_();
  if (typeof ptoMaybeFastAdjusterSubmitRequest_ === 'function') {
    const fastResponse = ptoMaybeFastAdjusterSubmitRequest_(payload);
    if (fastResponse) return fastResponse;
  }
  const ss = getConfiguredSpreadsheet_();
  const reqSheet = ss.getSheetByName('Incoming Requests');
  
  // Re-fetch data to check limits and finding existing user row
  const data = getAdjusterAppData(); 
  const user = data.currentUser;
  const actorEmail = String((user && user.email) || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const request = Array.isArray(payload) ? { dates: payload } : (payload || {});
  const dates = Array.isArray(request.dates) ? request.dates : [];
  const duration = String(request.duration || 'full').toLowerCase() === 'half' ? 'half' : 'full';
  let halfDaySide = String(request.halfDaySide || '').trim().toUpperCase();
  if (duration === 'half' && halfDaySide !== 'AM' && halfDaySide !== 'PM') {
    throw new Error('AM or PM is required for half-day requests.');
  }
  const selectedLeaveTypeRaw = String(request.leaveType || 'PTO').trim() || 'PTO';
  const adjusterLeaveRulesData = (typeof ptoGetAdjusterLeaveRules_ === 'function')
    ? ptoGetAdjusterLeaveRules_(ss)
    : { hasRules: false, rules: [], compiled: [] };
  const selectedLeave = (typeof ptoResolveAdjusterLeaveType_ === 'function')
    ? ptoResolveAdjusterLeaveType_(selectedLeaveTypeRaw, {
        bucket: String((((data || {}).currentUser || {}).bucket) || '').trim(),
        department: String((((data || {}).currentUser || {}).department) || '').trim()
      }, {
        ss: ss,
        rulesData: adjusterLeaveRulesData
      })
    : {
        allowed: /^pto$/i.test(selectedLeaveTypeRaw),
        type: /^pto$/i.test(selectedLeaveTypeRaw) ? 'PTO' : selectedLeaveTypeRaw,
        autoApprove: false,
        isPto: /^pto$/i.test(selectedLeaveTypeRaw)
      };
  if (!selectedLeave.allowed) {
    throw new Error('Selected leave type is not available for your department or bucket.');
  }
  const leaveType = String(selectedLeave.type || 'PTO').trim() || 'PTO';
  const requestWeight = duration === 'half' ? 0.5 : 1;
  const requestType = duration === 'half'
    ? (leaveType === 'PTO' ? ('PTO - Half Day ' + halfDaySide) : (leaveType + ' - Half Day ' + halfDaySide))
    : leaveType;
  const isPtoRequestType = !!selectedLeave.isPto;
  const forceAutoApproveByType = !!selectedLeave.autoApprove;
  
  if (!user.name || !user.bucket) throw new Error("Unauthorized: User not recognized.");
  const blockedDates = (dates || [])
    .map(v => new Date(v))
    .filter(d => !isNaN(d))
    .map(d => {
      d.setHours(0, 0, 0, 0);
      return d;
    })
    .filter(d => {
      if (typeof hbCanAdjusterRequestDate_ === 'function') return !hbCanAdjusterRequestDate_(ss, d);
      return false;
    })
    .map(d => d.toDateString());
  if (blockedDates.length) {
    const uniq = Array.from(new Set(blockedDates)).sort((a, b) => new Date(a) - new Date(b));
    throw new Error('Holiday Bid dates are not currently open for requests: ' + uniq.join(', '));
  }
  const finalWrittenMessage = leaveType === 'PTO'
    ? 'Unable to review any PTO requests at this time, please see your manager.'
    : ('Unable to review any ' + leaveType + ' requests at this time, please see your manager.');

  const results = [];
  const submittedDateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "M/d/yyyy");
  const submittedAtIso = new Date().toISOString();
  const duplicateApprovedReason = (typeof ptoAutoDenyApprovedDuplicateReason_ === 'function')
    ? ptoAutoDenyApprovedDuplicateReason_()
    : 'Adjuster is already off this date. Please cancel if time-off needs to be resubmitted differently.';
  const requestedDatesIso = (dates || [])
    .map(function(v) {
      const d = new Date(v);
      return isNaN(d) ? '' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    })
    .filter(Boolean);
  const requestedDayCount = requestedDatesIso.length;
  const requestedUnits = Number(requestedDayCount * requestWeight);
  const requestedHours = Number(requestedUnits * 8);
  const dayPortion = duration === 'half'
    ? ('Partial Day' + (halfDaySide ? (' (' + halfDaySide + ')') : ''))
    : 'Full Day';

  if (user.finalWritten) {
    const deniedDatesIso = [];
    const deniedCells = [];
    dates.forEach(dateStr => {
      const dateObj = new Date(dateStr);
      const reqDateFormatted = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "M/d/yyyy");
      const deniedType = duration === 'half'
        ? (`${requestType} - Final Written`)
        : (leaveType + ' - Final Written');
      const requestPayload = `${reqDateFormatted}.${deniedType}.${submittedDateStr}.Denied`;
      deniedCells.push(`${user.name}.${requestPayload}`);
      results.push({ date: dateStr, status: 'Denied', type: deniedType, reason: 'Final Written' });
    });

    if (typeof ptoAppendIncomingRequestCells_ === 'function') {
      const writeRes = ptoAppendIncomingRequestCells_({
        ss: ss,
        adjusterName: user.name,
        newCells: deniedCells,
        clientTxnId: ptoExtractClientTxnId_(request, '')
      });
      if (!writeRes || writeRes.ok === false) {
        throw new Error((writeRes && writeRes.message) || 'Unable to write denied requests.');
      }
    }

    const deniedDates = results.map(r => String(r && r.date || '')).filter(Boolean);
    if (deniedDates.length) {
      const emailRes = ptoSendDeniedManagerEmail_({
        ss: ss,
        source: 'auto',
        actorEmail: actorEmail,
        actorName: user.name,
        adjusterName: user.name,
        leaveType: leaveType,
        leaveTypeDisplay: duration === 'half' ? (`${requestType} - Final Written`) : (leaveType + ' - Final Written'),
        dates: deniedDates,
        requestDetails: results.map(function(result) {
          return {
            date: result && result.date,
            leaveTypeDisplay: result && result.type
          };
        })
      });
      if (!emailRes || !emailRes.ok) {
        Logger.log('[submitRequest] Final-written denial email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
      }
    }
    ptoWriteAuditEvent_({
      action: 'adjuster_request_submitted',
      targetAdjuster: user.name,
      targetDate: String((requestedDatesIso[0] || '') || ''),
      requestType: String(requestType || 'PTO'),
      fromStatus: 'Pending',
      toStatus: 'Denied',
      reason: finalWrittenMessage,
      source: 'adjuster.submitRequest',
      context: {
        payload: request || {},
        requestedDates: requestedDatesIso,
        requestedDayCount: requestedDayCount,
        requestedUnits: requestedUnits,
        requestedHours: requestedHours,
        dayPortion: dayPortion,
        submittedAtIso: submittedAtIso,
        submittedMdy: submittedDateStr,
        policyBasis: 'Final Written',
        results: results
      }
    });

    return {
      blocked: true,
      message: finalWrittenMessage,
      results: results,
      meta: adjusterBuildClientMeta_({
        path: 'fallback',
        serverMs: adjusterPerfNow_() - requestStartedAt
      })
    };
  }
  
  const liveApprovalCriteria = (typeof ptoGetApprovalCriteria_ === 'function')
    ? (ptoGetApprovalCriteria_(ss) || {})
    : {};

  // Count APPROVED days and per-day held slots (Approved + Pending).
  // Auto-approval limit applies only to request dates in the current calendar year.
  const currentYear = new Date().getFullYear();
  const now = new Date();
  const minimumDaysBefore = Math.max(0, Number(
    (liveApprovalCriteria && liveApprovalCriteria.minimumDaysBefore) ||
    (data && data.config && data.config.minimumDaysBefore) ||
    1
  ));
  const holidaySet = new Set((data.holidays || []).map(h => String(h || '').trim()));
  const isBusinessDay = function(dateObj) {
    const d = new Date(dateObj);
    d.setHours(0, 0, 0, 0);
    const dow = d.getDay();
    if (dow === 0 || dow === 6) return false;
    return !holidaySet.has(d.toDateString());
  };
  const businessHoursBetween = function(startDate, endDate) {
    const start = new Date(startDate);
    const end = new Date(endDate);
    if (isNaN(start) || isNaN(end) || end <= start) return 0;
    let totalMs = 0;
    let cursor = new Date(start);
    while (cursor < end) {
      const dayStart = new Date(cursor);
      dayStart.setHours(0, 0, 0, 0);
      const nextDay = new Date(dayStart);
      nextDay.setDate(nextDay.getDate() + 1);
      const segEnd = (nextDay < end) ? nextDay : end;
      if (isBusinessDay(dayStart)) {
        totalMs += Math.max(0, segEnd.getTime() - cursor.getTime());
      }
      cursor = new Date(segEnd);
    }
    return totalMs / 3600000;
  };
  const sameDayDates = [];
  dates.forEach(dateStr => {
    const d = new Date(dateStr);
    if (isNaN(d)) return;
    d.setHours(0, 0, 0, 0);
    const today = new Date(now);
    today.setHours(0, 0, 0, 0);
    if (d.getTime() === today.getTime()) sameDayDates.push(toMdy_(d));
  });
  if (sameDayDates.length) {
    throw new Error('Same-day PTO requests are not allowed. Remove: ' + Array.from(new Set(sameDayDates)).join(', '));
  }
  let approvedCount = data.requests
    .filter(r => {
      if (!r || r.adjuster !== user.name) return false;
      if (String(r.status || '').trim().toLowerCase() !== 'approved') return false;
      if (!adjusterCountsTowardApprovedPto_(r.type || 'PTO', user, data.occurrenceRules || {}, adjusterLeaveRulesData, ss)) return false;
      const d = new Date(r.date);
      return !isNaN(d) && d.getFullYear() === currentYear;
    })
    .reduce((sum, r) => sum + adjusterRequestWeight_(String((r && r.type) || '')), 0);
  const limit = Math.max(0, Number(
    (liveApprovalCriteria && liveApprovalCriteria.autoApprovalDays) ||
    (data && data.config && data.config.autoApprovalLimit) ||
    12
  ));
  const requestCountsTowardApprovedPto = adjusterCountsTowardApprovedPto_(
    requestType,
    user,
    data.occurrenceRules || {},
    adjusterLeaveRulesData,
    ss
  );
  const noRequestsAfterIso = String(
    (liveApprovalCriteria && liveApprovalCriteria.noRequestsAfterIso) ||
    (data && data.config && data.config.noRequestsAfterIso) ||
    ''
  ).trim();
  if (noRequestsAfterIso) {
    const blockedDates = dates.filter(function(dateStr) {
      const d = new Date(dateStr);
      if (isNaN(d)) return false;
      if (typeof hbIsOpenHolidayBidDate_ === 'function' && hbIsOpenHolidayBidDate_(ss, d)) return false;
      const iso = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      return iso > noRequestsAfterIso;
    }).map(function(dateStr) {
      return toMdy_(new Date(dateStr));
    });
    if (blockedDates.length) {
      throw new Error('Requests are not allowed after ' + noRequestsAfterIso + '. Remove: ' + Array.from(new Set(blockedDates)).join(', '));
    }
  }
  const resolvedUserBucket = adjusterResolveBucket_(ss, user.name, user.bucket);
  const toBucketDateKey_ = function(bucketName, iso) {
    return `${String(bucketName || '').trim()}|${String(iso || '').trim()}`;
  };
  const toRequestIso_ = function(row) {
    const rec = (row && typeof row === 'object') ? row : {};
    const isoRaw = String(rec.dateIso || '').trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(isoRaw)) return isoRaw;
    const d = new Date(String(rec.date || '').trim());
    if (isNaN(d)) return '';
    d.setHours(0, 0, 0, 0);
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  };
  const heldByBucketDate = {};
  const heldHalfDaySidesByBucketDate = {};
  const waitlistSeqByBucketDate = {};
  data.requests.forEach(r => {
    if (!r) return;
    const iso = toRequestIso_(r);
    if (!iso) return;
    const sourceBucket = String(r.bucket || '').trim();
    const bucket = sourceBucket || String(resolvedUserBucket || '').trim();
    if (!bucket) return;
    const k = toBucketDateKey_(bucket, iso);
    const status = String(r.status || '').trim();
    const countsAgainstAvailability = (typeof r.countsAgainstAvailability === 'boolean')
      ? r.countsAgainstAvailability
      : ((typeof ptoCountsAgainstAvailability_ === 'function')
          ? ptoCountsAgainstAvailability_({
              rawType: String(r.type || ''),
              bucket: bucket,
              department: String(r.department || '')
            }, { ss: ss })
          : isPtoUsageType_(r.type));
    if ((status === 'Approved' || status === 'Pending') && countsAgainstAvailability) {
      const wt = adjusterRequestWeight_(r.type);
      heldByBucketDate[k] = Number(heldByBucketDate[k] || 0) + wt;
      if (wt === 0.5) {
        if (!heldHalfDaySidesByBucketDate[k]) heldHalfDaySidesByBucketDate[k] = { AM: 0, PM: 0 };
        const side = adjusterParseHalfDaySide_(r.type);
        if (side === 'AM' || side === 'PM') heldHalfDaySidesByBucketDate[k][side] = Number(heldHalfDaySidesByBucketDate[k][side] || 0) + 0.5;
      }
    }
    const wm = status.match(/^Waitlist(?:ed)?(\d+)?$/i);
    if (wm && countsAgainstAvailability) {
      const rank = Number(wm[1] || 1);
      waitlistSeqByBucketDate[k] = Math.max(Number(waitlistSeqByBucketDate[k] || 0), rank);
    }
  });
  const capacityRules = (data.capacityRules || []);
  const getCapFast = function(dateObj) {
    return Number(getCap(resolvedUserBucket, dateObj, capacityRules)) || 0;
  };
  const existingRowContext = (typeof ptoCollectIncomingRowEntriesForAdjuster_ === 'function')
    ? ptoCollectIncomingRowEntriesForAdjuster_(ss, user.name)
    : { canonicalName: user.name, entries: [] };
  const existingEntries = Array.isArray(existingRowContext.entries) ? existingRowContext.entries.slice() : [];

  // 1. Prepare Strings to Write / Range Rows
  const newCells = [];
  
  dates.forEach(dateStr => {
    const dateObj = new Date(dateStr);
    dateObj.setHours(0, 0, 0, 0);
    const reqDateFormatted = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "M/d/yyyy");
    const duplicateDateKey = (typeof ptoNormalizeRequestDateKey_ === 'function')
      ? ptoNormalizeRequestDateKey_(dateStr)
      : reqDateFormatted;
    const requestIso = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (noRequestsAfterIso && requestIso > noRequestsAfterIso && !(typeof hbIsOpenHolidayBidDate_ === 'function' && hbIsOpenHolidayBidDate_(ss, dateObj))) {
      throw new Error('Requests are not allowed after ' + noRequestsAfterIso + '. Remove: ' + reqDateFormatted);
    }
    const bidPeriod = (typeof hbGetPeriodForDate_ === 'function') ? hbGetPeriodForDate_(ss, dateObj) : null;
    const holidayBidNeedsAdmin = !!(bidPeriod && !bidPeriod.approved);
    const blocksImmediateApprovalForHolidayBid = !!bidPeriod;
    
    // Check Capacity
    const cap = getCapFast(dateObj);
    const usedKey = toBucketDateKey_(resolvedUserBucket, requestIso);
    const used = Number(heldByBucketDate[usedKey] || 0);

    const remaining = Number(cap || 0) - used;
    let status = 'Pending';
    let resultReason = '';
    const hasWaitlistAhead = Number(waitlistSeqByBucketDate[usedKey] || 0) > 0;

    const leadHours = businessHoursBetween(now, dateObj);
    const minRequiredHours = minimumDaysBefore * 24;
    const meetsLeadTime = leadHours >= minRequiredHours;
    if (duration === 'half' && remaining >= 0.5) {
      const sideState = heldHalfDaySidesByBucketDate[usedKey] || { AM: 0, PM: 0 };
      const onlySide = adjusterInferAvailableHalfDaySide_(sideState);
      if (onlySide && halfDaySide && halfDaySide !== onlySide) {
        throw new Error(`Only ${onlySide} is available for half-day PTO on ${reqDateFormatted}.`);
      }
      if (onlySide && !halfDaySide) halfDaySide = onlySide;
    }

    if (typeof ptoHasApprovedRequestOnDate_ === 'function' && ptoHasApprovedRequestOnDate_(existingEntries, duplicateDateKey)) {
      status = 'Denied';
      resultReason = duplicateApprovedReason;
    } else if (holidayBidNeedsAdmin) {
      status = 'Pending';
      heldByBucketDate[usedKey] = used + requestWeight;
      if (requestWeight === 0.5) {
        if (!heldHalfDaySidesByBucketDate[usedKey]) heldHalfDaySidesByBucketDate[usedKey] = { AM: 0, PM: 0 };
        heldHalfDaySidesByBucketDate[usedKey][halfDaySide] = Number(heldHalfDaySidesByBucketDate[usedKey][halfDaySide] || 0) + 0.5;
      }
    } else if (!blocksImmediateApprovalForHolidayBid && forceAutoApproveByType) {
      status = 'Approved';
      heldByBucketDate[usedKey] = used + requestWeight;
      if (requestWeight === 0.5) {
        if (!heldHalfDaySidesByBucketDate[usedKey]) heldHalfDaySidesByBucketDate[usedKey] = { AM: 0, PM: 0 };
        heldHalfDaySidesByBucketDate[usedKey][halfDaySide] = Number(heldHalfDaySidesByBucketDate[usedKey][halfDaySide] || 0) + 0.5;
      }
    } else if (
      !blocksImmediateApprovalForHolidayBid &&
      requestCountsTowardApprovedPto &&
      dateObj.getFullYear() === currentYear &&
      meetsLeadTime &&
      ptoExceedsAutoApprovalLimit_(approvedCount, requestWeight, limit)
    ) {
      status = 'Pending';
      heldByBucketDate[usedKey] = used + requestWeight;
      if (requestWeight === 0.5) {
        if (!heldHalfDaySidesByBucketDate[usedKey]) heldHalfDaySidesByBucketDate[usedKey] = { AM: 0, PM: 0 };
        heldHalfDaySidesByBucketDate[usedKey][halfDaySide] = Number(heldHalfDaySidesByBucketDate[usedKey][halfDaySide] || 0) + 0.5;
      }
    } else if (hasWaitlistAhead) {
      const nextRank = Number(waitlistSeqByBucketDate[usedKey] || 0) + 1;
      waitlistSeqByBucketDate[usedKey] = nextRank;
      status = `Waitlist${nextRank}`;
    } else if (
      !blocksImmediateApprovalForHolidayBid &&
      requestCountsTowardApprovedPto &&
      remaining >= requestWeight &&
      dateObj.getFullYear() === currentYear &&
      meetsLeadTime &&
      ptoWithinAutoApprovalLimit_(approvedCount, requestWeight, limit)
    ) {
      status = 'Approved';
      approvedCount = ptoProjectedApprovedUnits_(approvedCount, requestWeight);
      heldByBucketDate[usedKey] = used + requestWeight;
      if (requestWeight === 0.5) {
        if (!heldHalfDaySidesByBucketDate[usedKey]) heldHalfDaySidesByBucketDate[usedKey] = { AM: 0, PM: 0 };
        heldHalfDaySidesByBucketDate[usedKey][halfDaySide] = Number(heldHalfDaySidesByBucketDate[usedKey][halfDaySide] || 0) + 0.5;
      }
    } else if (remaining >= requestWeight) {
      status = 'Pending';
      heldByBucketDate[usedKey] = used + requestWeight;
      if (requestWeight === 0.5) {
        if (!heldHalfDaySidesByBucketDate[usedKey]) heldHalfDaySidesByBucketDate[usedKey] = { AM: 0, PM: 0 };
        heldHalfDaySidesByBucketDate[usedKey][halfDaySide] = Number(heldHalfDaySidesByBucketDate[usedKey][halfDaySide] || 0) + 0.5;
      }
    } else {
      const nextRank = Number(waitlistSeqByBucketDate[usedKey] || 0) + 1;
      waitlistSeqByBucketDate[usedKey] = nextRank;
      status = `Waitlist${nextRank}`;
    }

    // Format: "2/18/2026.PTO - Half Day AM.2/13/2026.Pending"
    const requestPayload = `${reqDateFormatted}.${requestType}.${submittedDateStr}.${status}`;
    const cellValue = `${user.name}.${requestPayload}`;
    newCells.push(cellValue);
    results.push({ date: dateStr, status: status, type: requestType, reason: resultReason });
    existingEntries.push({
      adjuster: user.name,
      dateMdy: duplicateDateKey,
      type: requestType,
      submittedMdy: submittedDateStr,
      status: status
    });
  });

  // 2. Write to legacy Incoming Requests cell ledger.
  if (typeof ptoAppendIncomingRequestCells_ === 'function') {
    const writeRes = ptoAppendIncomingRequestCells_({
      ss: ss,
      adjusterName: user.name,
      newCells: newCells,
      clientTxnId: ptoExtractClientTxnId_(request, '')
    });
    if (!writeRes || writeRes.ok === false) {
      throw new Error((writeRes && writeRes.message) || 'Unable to write requests.');
    }
  }

  const autoApprovedDetails = results
    .filter(function(r) { return String(r && r.status || '').trim() === 'Approved'; })
    .map(function(r) {
      return {
        date: String(r && r.date || '').trim(),
        leaveTypeDisplay: String(r && r.type || requestType).trim() || requestType
      };
    })
    .filter(function(detail) { return !!detail.date; });
  if (autoApprovedDetails.length) {
    const emailRes = ptoSendApprovalManagerEmail_({
      ss: ss,
      source: 'auto',
      actorEmail: actorEmail,
      actorName: user.name,
      adjusterName: user.name,
      leaveType: leaveType,
      leaveTypeDisplay: requestType,
      dates: autoApprovedDetails.map(function(detail) { return detail.date; }),
      requestDetails: autoApprovedDetails
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[submitRequest] Auto-approval email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
  }
  const waitlistedDetails = results
    .filter(function(r) { return /^Waitlist(?:ed)?/i.test(String((r && r.status) || '').trim()); })
    .map(function(r) {
      return {
        date: String(r && r.date || '').trim(),
        leaveTypeDisplay: String(r && r.type || requestType).trim() || requestType
      };
    })
    .filter(function(detail) { return !!detail.date; });
  if (waitlistedDetails.length) {
    const emailRes = ptoSendWaitlistedManagerEmail_({
      ss: ss,
      source: 'adjuster',
      actorEmail: actorEmail,
      actorName: user.name,
      adjusterName: user.name,
      leaveType: leaveType,
      leaveTypeDisplay: requestType,
      dates: waitlistedDetails.map(function(detail) { return detail.date; }),
      requestDetails: waitlistedDetails
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[submitRequest] Waitlist email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
  }
  const deniedDetails = results
    .filter(function(r) { return String(r && r.status || '').trim() === 'Denied'; })
    .map(function(r) {
      return {
        date: String(r && r.date || '').trim(),
        leaveTypeDisplay: String(r && r.type || requestType).trim() || requestType
      };
    })
    .filter(function(detail) { return !!detail.date; });
  if (deniedDetails.length) {
    const emailRes = ptoSendDeniedManagerEmail_({
      ss: ss,
      source: 'auto',
      actorEmail: actorEmail,
      actorName: user.name,
      adjusterName: user.name,
      leaveType: leaveType,
      leaveTypeDisplay: requestType,
      dates: deniedDetails.map(function(detail) { return detail.date; }),
      requestDetails: deniedDetails
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[submitRequest] Duplicate denial email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
  }
  const statusSet = Array.from(new Set((results || []).map(r => String((r && r.status) || '').trim()).filter(Boolean)));
  ptoWriteAuditEvent_({
    action: 'adjuster_request_submitted',
    targetAdjuster: user.name,
    targetDate: String((requestedDatesIso[0] || '') || ''),
    requestType: String(requestType || 'PTO'),
    fromStatus: 'Pending',
    toStatus: statusSet.length === 1 ? statusSet[0] : 'Mixed',
    reason: '',
    source: 'adjuster.submitRequest',
    context: {
      payload: request || {},
      requestedDates: requestedDatesIso,
      requestedDayCount: requestedDayCount,
      requestedUnits: requestedUnits,
      requestedHours: requestedHours,
      dayPortion: dayPortion,
      submittedAtIso: submittedAtIso,
      submittedMdy: submittedDateStr,
      results: results
    }
  });
  
  return {
    blocked: false,
    results: results,
    meta: adjusterBuildClientMeta_({
      path: 'fallback',
      serverMs: adjusterPerfNow_() - requestStartedAt
    })
  };
}

function ptoAutoDenyApprovedDuplicateReason_() {
  return 'Adjuster is already off this date. Please cancel if time-off needs to be resubmitted differently.';
}

function ptoNormalizeRequestDateKey_(value) {
  const raw = String(value || '').trim();
  if (!raw) return '';
  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(raw)) {
    const direct = new Date(raw);
    if (!isNaN(direct)) return Utilities.formatDate(direct, Session.getScriptTimeZone(), 'M/d/yyyy');
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(raw) && typeof ptoDateIsoToMdy_ === 'function') {
    return String(ptoDateIsoToMdy_(raw) || '').trim();
  }
  const direct = new Date(raw);
  if (!isNaN(direct)) return Utilities.formatDate(direct, Session.getScriptTimeZone(), 'M/d/yyyy');
  return raw;
}

function ptoIncomingEntryDateIso_(entry) {
  const row = (entry && typeof entry === 'object') ? entry : {};
  const iso = String(row.dateIso || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso;
  if (typeof wfmDateToISO_ === 'function') {
    const converted = String(wfmDateToISO_(row.dateMdy || row.date || '') || '').trim();
    if (converted) return converted;
  }
  const raw = String(row.dateMdy || row.date || '').trim();
  const direct = raw ? new Date(raw) : null;
  if (!direct || isNaN(direct)) return '';
  direct.setHours(0, 0, 0, 0);
  return Utilities.formatDate(direct, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function ptoHasApprovedRequestOnDate_(entries, dateIso) {
  const targetKey = ptoNormalizeRequestDateKey_(dateIso);
  if (!targetKey) return false;
  const rows = Array.isArray(entries) ? entries : [];
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i] || {};
    const status = String(row.status || row.rawStatus || '').trim();
    if (!/^approved$/i.test(status)) continue;
    if (ptoNormalizeRequestDateKey_(row.dateMdy || row.dateIso || row.date || '') === targetKey) return true;
  }
  return false;
}

function ptoCollectIncomingRowEntriesForAdjuster_(ss, adjusterName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const values = (typeof adjusterReadSheetValuesDirect_ === 'function')
    ? adjusterReadSheetValuesDirect_(workbook, 'Incoming Requests')
    : ((function() {
        const sh = workbook.getSheetByName('Incoming Requests');
        return sh ? sh.getDataRange().getValues() : [];
      })());
  const rowIndex = (typeof adjusterFindIncomingRowIndex_ === 'function')
    ? adjusterFindIncomingRowIndex_(values, adjusterName)
    : -1;
  if (rowIndex < 0) return { canonicalName: String(adjusterName || '').trim(), entries: [] };
  const row = Array.isArray(values[rowIndex]) ? values[rowIndex] : [];
  const canonicalName = String(row[0] || adjusterName || '').trim() || String(adjusterName || '').trim();
  const out = [];
  for (let c = 1; c < row.length; c++) {
    const raw = String(row[c] || '').trim();
    if (!raw) continue;
    const entries = parseIncomingRequestCellDetailed_(raw, canonicalName);
    for (let i = 0; i < entries.length; i++) out.push(entries[i]);
  }
  return { canonicalName: canonicalName, entries: out };
}

/**
 * Handle Cancellations (NEW SCHEMA UPDATE)
 */
function cancelRequests(datesToCancel) {
  if (typeof ptoAdjusterRequireAccess_ === 'function') ptoAdjusterRequireAccess_();
  const cancelPayload = (datesToCancel && typeof datesToCancel === 'object' && !Array.isArray(datesToCancel))
    ? datesToCancel
    : { dates: Array.isArray(datesToCancel) ? datesToCancel : [] };
  const cancelMode = String(cancelPayload.mode || 'selected').trim().toLowerCase();
  const rawDates = Array.isArray(cancelPayload.dates) ? cancelPayload.dates : [];
  const ss = getConfiguredSpreadsheet_();
  const sheet = ss.getSheetByName('Incoming Requests');
  if (!sheet) throw new Error('Incoming Requests sheet not found.');
  
  const appData = getAdjusterAppData();
  const user = appData.currentUser;
  const actorEmail = String((user && user.email) || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!user.name) throw new Error("User not found");
  const cancelSet = new Set((rawDates || []).map(d => new Date(d).toDateString()).filter(Boolean));
  
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const cancelledDateSet = new Set();
  const cancelledTypeSet = new Set();
  const cancelledDetails = [];
  const mutateRes = (typeof ptoMutateIncomingRequestRow_ === 'function')
    ? ptoMutateIncomingRequestRow_({
        ss: ss,
        adjusterName: user.name,
        clientTxnId: ptoExtractClientTxnId_(cancelPayload, ''),
        updater: function(ctx) {
          const row = (ctx && Array.isArray(ctx.rowData)) ? ctx.rowData.slice() : [];
          let changedAny = false;
          for (let c = 1; c < row.length; c++) {
            const cell = row[c];
            if (typeof cell !== 'string' || !cell.includes('.')) continue;
            const entries = parseIncomingRequestCellDetailed_(cell, ctx.canonicalName || user.name);
            if (!entries.length) continue;
            let changed = false;
            entries.forEach(function(e) {
              const dt = new Date(e.dateMdy);
              if (isNaN(dt)) return;
              dt.setHours(0, 0, 0, 0);
              const dstr = dt.toDateString();
              if (!cancelSet.has(dstr)) return;
              if (dt < today) return;
              const status = String(e.status || '').trim().toLowerCase();
              if (status !== 'approved' && status !== 'pending' && !/^waitlist\d+$/i.test(status) && status !== 'waitlisted') return;
              const leaveTypeDisplay = String(e.type || 'PTO').trim() || 'PTO';
              e.status = 'Cancelled';
              changed = true;
              cancelledDateSet.add(dstr);
              cancelledTypeSet.add(leaveTypeDisplay);
              cancelledDetails.push({
                date: dstr,
                leaveTypeDisplay: leaveTypeDisplay
              });
            });
            if (!changed) continue;
            row[c] = formatIncomingRequestCellDetailed_(entries, ctx.canonicalName || user.name);
            changedAny = true;
          }
          return {
            changed: changedAny,
            rowData: row
          };
        }
      })
    : { ok: true };
  if (mutateRes && mutateRes.ok === false) {
    throw new Error(String(mutateRes.message || 'Unable to cancel requests.'));
  }

  // Capacity may have opened up, promote waitlisted requests in this bucket/date.
  const promotionBucket = adjusterResolveBucket_(ss, user.name, user.bucket);
  cancelledDateSet.forEach(dateStr => {
    const d = new Date(dateStr);
    if (isNaN(d)) return;
    if (promotionBucket) promoteWaitlistedRequestsForBucketDate_(ss, sheet, promotionBucket, d, appData.capacityRules || []);
    else if (typeof promoteAllWaitlistedRequests_ === 'function') promoteAllWaitlistedRequests_(ss, appData.capacityRules || []);
  });

  const cancelledDates = Array.from(cancelledDateSet).sort((a, b) => new Date(a) - new Date(b));
  if (cancelledDates.length) {
    const emailRes = ptoSendCancelledManagerEmail_({
      ss: ss,
      source: 'adjuster',
      actorEmail: actorEmail,
      actorName: user.name,
      adjusterName: user.name,
      leaveType: Array.from(cancelledTypeSet)[0] || 'PTO',
      leaveTypeDisplay: Array.from(cancelledTypeSet).join(', ') || 'PTO',
      dates: cancelledDates,
      requestDetails: cancelledDetails
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[cancelRequests] Cancel email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
  }
  const cancelledIsoDates = cancelledDates
    .map(function(v) {
      const d = new Date(v);
      return isNaN(d) ? '' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    })
    .filter(Boolean);
  ptoWriteAuditEvent_({
    action: 'adjuster_request_cancelled',
    targetAdjuster: user.name,
    targetDate: String(cancelledIsoDates[0] || ''),
    requestType: Array.from(cancelledTypeSet).join(', ') || 'PTO',
    fromStatus: 'Approved/Pending/Waitlist',
    toStatus: 'Cancelled',
    source: 'adjuster.cancelRequests',
    context: {
      mode: cancelMode,
      requestedDates: cancelledIsoDates,
      requestedDayCount: cancelledIsoDates.length,
      requestedUnits: cancelledIsoDates.length,
      requestedHours: cancelledIsoDates.length * 8
    }
  });
  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('adjusterCancelRequests');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  return {
    cancelledDates: cancelledDates,
    meta: adjusterBuildClientMeta_({ path: 'fallback' })
  };
}


function parseIncomingRequestCellDetailed_(rawCell, defaultAdjuster) {
  if (typeof ptoParseIncomingRequestEntries_ === 'function') {
    return ptoParseIncomingRequestEntries_(rawCell, defaultAdjuster).map(function(entry) {
      return {
        entryIndex: Number(entry.entryIndex || 0),
        adjuster: String(entry.adjuster || defaultAdjuster || '').trim(),
        dateMdy: String(entry.dateMdy || '').trim(),
        dateIso: String(entry.dateIso || '').trim(),
        type: String(entry.type || 'PTO').trim() || 'PTO',
        submittedMdy: String(entry.submittedMdy || '').trim(),
        status: String(entry.rawStatus || entry.status || '').trim()
      };
    });
  }
  const out = [];
  const raw = String(rawCell || '').trim();
  if (!raw || !raw.includes('.')) return out;
  const parts = raw.split('|').map(s => String(s || '').trim()).filter(Boolean);
  const chunks = parts.length ? parts : [raw];
  const re = /^(?:([^.|]+?)\.)?(\d{1,2}\/\d{1,2}\/\d{4})\.([^.]*)\.(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)$/i;
  chunks.forEach(chunk => {
    const m = chunk.match(re);
    if (!m) return;
    out.push({
      adjuster: String(m[1] || defaultAdjuster || '').trim(),
      dateMdy: String(m[2] || '').trim(),
      type: String(m[3] || '').trim() || 'PTO',
      submittedMdy: String(m[4] || '').trim(),
      status: String(m[5] || '').trim()
    });
  });
  return out;
}

function adjusterGetLiveIncomingEntriesForAdjuster_(ss, adjusterName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const targetNorm = adjusterNormalizePersonKey_(adjusterName);
  if (!targetNorm) return [];
  const values = adjusterReadSheetValuesDirect_(workbook, 'Incoming Requests');
  const out = [];

  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const rowAdjuster = String(row[0] || '').trim();
    if (!rowAdjuster && row.length < 2) continue;
    for (let c = 1; c < row.length; c++) {
      const raw = row[c];
      if (raw == null || raw === '') continue;
      const parsed = parseIncomingRequestCellDetailed_(raw, rowAdjuster);
      parsed.forEach(function(entry, idx) {
        const owner = String((entry && entry.adjuster) || rowAdjuster || '').trim();
        if (adjusterNormalizePersonKey_(owner) !== targetNorm) return;
        const dateText = String((entry && (entry.dateMdy || entry.dateIso)) || '').trim();
        const dateObj = new Date(dateText);
        if (isNaN(dateObj)) return;
        dateObj.setHours(0, 0, 0, 0);
        out.push({
          adjuster: owner,
          row: r + 1,
          col: c + 1,
          entryIndex: Number((entry && entry.entryIndex) || idx || 0),
          date: dateObj.toDateString(),
          dateIso: Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
          type: String((entry && entry.type) || 'PTO'),
          status: String((entry && entry.status) || '').trim()
        });
      });
    }
  }

  return out;
}

function formatIncomingRequestCellDetailed_(entries, adjuster) {
  const name = String(adjuster || '').trim();
  return (entries || []).map(e => {
    if (typeof ptoFormatIncomingRequestEntryForWrite_ === 'function') {
      return ptoFormatIncomingRequestEntryForWrite_(e, name);
    }
    const dateMdy = String(e.dateMdy || '').trim();
    const type = String(e.type || 'PTO').trim() || 'PTO';
    const submittedMdy = String(e.submittedMdy || '').trim();
    const status = String(e.status || '').trim();
    return `${name}.${dateMdy}.${type}.${submittedMdy}.${status}`;
  }).join(' | ');
}

function adjusterNormalizeHeader_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function adjusterHeaderIndex_(headers, candidates, fallback) {
  const normalized = (headers || []).map(adjusterNormalizeHeader_);
  for (let i = 0; i < (candidates || []).length; i++) {
    const token = adjusterNormalizeHeader_(candidates[i]);
    const idx = normalized.indexOf(token);
    if (idx >= 0) return idx;
  }
  return Number(fallback || 0);
}

function adjusterNormalizeBucketKey_(value) {
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/\s+/g, '')
    .replace(/[._\-\/\\()]/g, '');
}

function getAdjusterBucketMap_(ss) {
  const out = {};
  const mgrValuesRaw = adjusterReadSheetValues_(ss, 'Managers');
  const adjData = adjusterReadSheetValues_(ss, 'Adjusters');
  if (!mgrValuesRaw || !mgrValuesRaw.length || !adjData || !adjData.length) return out;

  const mgrMap = {};
  if (mgrValuesRaw.length > 1) {
    const mgrHeaders = (mgrValuesRaw[0] || []).map(h => String(h || '').trim());
    const iMgrName = adjusterHeaderIndex_(mgrHeaders, ['Manager Name', 'Manager', 'Name', 'Employee'], 0);
    const iMgrBucket = adjusterHeaderIndex_(mgrHeaders, ['Bucket', 'Team', 'Bucket/Team'], 3);
    mgrValuesRaw.slice(1).forEach(r => {
      const row = r || [];
      const managerName = String(row[iMgrName] || '').trim();
      if (!managerName) return;
      const bucket = String(row[iMgrBucket] || '').trim();
      mgrMap[managerName] = bucket;
      mgrMap[adjusterNormalizePersonKey_(managerName)] = bucket;
    });
  }

  const headers = (adjData[0] || []).map(h => String(h || '').trim());
  const iAdjuster = adjusterHeaderIndex_(headers, ['Adjuster', 'Employee', 'Name'], 0);
  const iManager = adjusterHeaderIndex_(headers, ['Manager'], 1);
  const iBucket = adjusterHeaderIndex_(headers, ['Bucket', 'Team', 'Bucket/Team'], -1);
  const iBucketOverride = adjusterHeaderIndex_(headers, ['Bucket Override', 'BucketOverride'], -1);
  adjData.slice(1).forEach(r => {
    const row = r || [];
    const adjusterName = String(row[iAdjuster] || '').trim();
    const managerName = String(row[iManager] || '').trim();
    if (!adjusterName) return;
    const directBucket = String((iBucketOverride >= 0 ? row[iBucketOverride] : '') || String((iBucket >= 0 ? row[iBucket] : '') || '')).trim();
    const managerBucket = String(
      mgrMap[managerName] ||
      mgrMap[adjusterNormalizePersonKey_(managerName)] ||
      ''
    ).trim();
    const resolvedBucket = String(directBucket || managerBucket || '').trim();
    out[adjusterName] = resolvedBucket;
    out[adjusterNormalizePersonKey_(adjusterName)] = resolvedBucket;
  });
  return out;
}

function getAdjusterDepartmentMap_(ss) {
  const out = {};
  const adjData = adjusterReadSheetValues_(ss, 'Adjusters');
  if (!adjData || adjData.length < 2) return out;
  const headers = (adjData[0] || []).map(h => String(h || '').trim());
  const iAdjuster = adjusterHeaderIndex_(headers, ['Adjuster', 'Employee', 'Name'], 0);
  const iDepartment = adjusterHeaderIndex_(headers, ['Department', 'Dept'], -1);
  if (iAdjuster < 0 || iDepartment < 0) return out;
  adjData.slice(1).forEach(function(r) {
    const row = r || [];
    const adjusterName = String(row[iAdjuster] || '').trim();
    if (!adjusterName) return;
    const department = String(row[iDepartment] || '').trim();
    out[adjusterName] = department;
    out[adjusterNormalizePersonKey_(adjusterName)] = department;
  });
  return out;
}

function adjusterFindIncomingRowIndex_(values, personName) {
  const rows = Array.isArray(values) ? values : [];
  const target = String(personName || '').trim();
  if (!target) return -1;
  const targetNorm = adjusterNormalizePersonKey_(target);
  for (let i = 0; i < rows.length; i++) {
    const raw = String((rows[i] && rows[i][0]) || '').trim();
    if (!raw) continue;
    if (raw === target) return i;
    if (adjusterNormalizePersonKey_(raw) === targetNorm) return i;
  }
  return -1;
}

function ptoMutateIncomingRequestRow_(params) {
  const p = (params && typeof params === 'object') ? params : {};
  const ss = p.ss || getConfiguredSpreadsheet_();
  const adjusterName = String(p.adjusterName || '').trim();
  const updater = typeof p.updater === 'function' ? p.updater : null;
  if (!adjusterName || !updater) {
    return { ok: false, message: 'Missing adjusterName or updater.' };
  }

  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) return { ok: false, message: 'Incoming Requests sheet not found.' };
  const lock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
    ? ptoGetIncomingRequestWriteLock_()
    : ((typeof LockService !== 'undefined' && typeof LockService.getScriptLock === 'function')
        ? LockService.getScriptLock()
        : null);
  let lockAcquired = false;
  try {
    if (!lock) return { ok: false, message: 'Unable to acquire Incoming Requests write lock.' };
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
      return { ok: false, message: 'Another PTO update is still in progress. Please retry in a moment.' };
    }

    const values = adjusterReadSheetValuesDirect_(ss, 'Incoming Requests');
    const rowNum = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
      ? Number(ptoResolveVerifiedIncomingRowIndex_(ss, adjusterName, {
          reqSheet: reqSheet,
          lockAlreadyHeld: true
        }) || 0)
      : (adjusterFindIncomingRowIndex_(values, adjusterName) + 1);
    const rowIndex = Number(rowNum || 0) - 1;
    if (rowIndex < 0 || rowIndex >= values.length) {
      return { ok: false, message: 'Adjuster row not found in Incoming Requests.' };
    }
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowIndex + 1, adjusterName);
    }

    const currentRow = Array.isArray(values[rowIndex]) ? values[rowIndex].slice() : [];
    const canonicalName = String(currentRow[0] || adjusterName).trim() || adjusterName;
    const updateRes = updater({
      rowIndex: rowIndex,
      rowNum: rowIndex + 1,
      canonicalName: canonicalName,
      rowData: currentRow.slice()
    }) || {};

    if (!updateRes.changed) {
      return { ok: true, changed: false, rowNum: rowIndex + 1, canonicalName: canonicalName };
    }

    const nextRow = Array.isArray(updateRes.rowData) ? updateRes.rowData.slice() : currentRow.slice();
    nextRow[0] = canonicalName;
    const width = Math.max(currentRow.length, nextRow.length, reqSheet.getLastColumn(), 1);
    const rowOut = new Array(width).fill('');
    for (let c = 0; c < width; c++) {
      rowOut[c] = nextRow[c] == null ? '' : nextRow[c];
    }
    if (typeof ptoAssertIncomingRowChangedCellsMatchAdjuster_ === 'function') {
      ptoAssertIncomingRowChangedCellsMatchAdjuster_(currentRow, rowOut, canonicalName, parseIncomingRequestCellDetailed_);
    }
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowIndex + 1, canonicalName);
    }
    reqSheet.getRange(rowIndex + 1, 1, 1, width).setValues([rowOut]);
    if (typeof ptoFastRequestIncomingLayoutIsPacked_ === 'function' && ptoFastRequestIncomingLayoutIsPacked_(ss)) {
      try {
        ptoFastRequestMarkDirty_('legacy_mutate_incoming_requests', { ss: ss, queueRebuild: true });
      } catch (_) {}
    }
    if (typeof ptoInvalidateAllCaches_ === 'function') {
      try { ptoInvalidateAllCaches_(); } catch (_) {}
    }

    return {
      ok: true,
      changed: true,
      rowNum: rowIndex + 1,
      canonicalName: canonicalName
    };
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function ptoAppendIncomingRequestCells_(params) {
  const p = (params && typeof params === 'object') ? params : {};
  const ss = p.ss || getConfiguredSpreadsheet_();
  const adjusterName = String(p.adjusterName || '').trim();
  const newCells = Array.isArray(p.newCells)
    ? p.newCells.map(function(cell) { return String(cell || '').trim(); }).filter(Boolean)
    : [];
  if (!adjusterName) return { ok: false, message: 'Missing adjusterName.' };
  if (!newCells.length) return { ok: true, changed: false, rowNum: 0, canonicalName: adjusterName };

  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) return { ok: false, message: 'Incoming Requests sheet not found.' };

  const lock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
    ? ptoGetIncomingRequestWriteLock_()
    : ((typeof LockService !== 'undefined' && typeof LockService.getScriptLock === 'function')
        ? LockService.getScriptLock()
        : null);
  let lockAcquired = false;
  try {
    if (!lock) return { ok: false, message: 'Unable to acquire Incoming Requests write lock.' };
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
      return { ok: false, message: 'Another PTO update is still in progress. Please retry in a moment.' };
    }

    let rowNum = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
      ? Number(ptoResolveVerifiedIncomingRowIndex_(ss, adjusterName, {
          reqSheet: reqSheet,
          lockAlreadyHeld: true
        }) || 0)
      : 0;
    if (!(rowNum > 0)) {
      reqSheet.appendRow([adjusterName]);
      rowNum = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
        ? Number(ptoResolveVerifiedIncomingRowIndex_(ss, adjusterName, {
            reqSheet: reqSheet,
            skipSync: true,
            lockAlreadyHeld: true
          }) || 0)
        : Number(reqSheet.getLastRow() || 0);
    }
    if (!(rowNum > 0)) return { ok: false, message: 'Unable to find or create adjuster row in Incoming Requests.' };
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowNum, adjusterName);
    }

    const lastCol = Math.max(Number(reqSheet.getLastColumn() || 0), 1);
    const currentRow = reqSheet.getRange(rowNum, 1, 1, lastCol).getValues()[0] || [];
    const canonicalName = String(currentRow[0] || adjusterName).trim() || adjusterName;
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowNum, canonicalName);
    }

    const canonicalCells = newCells.map(function(cellValue) {
      const cleanCellValue = (typeof ptoSanitizeIncomingRequestCellForWrite_ === 'function')
        ? ptoSanitizeIncomingRequestCellForWrite_(cellValue)
        : String(cellValue || '').trim();
      const rawCell = (typeof ptoCanonicalizeIncomingRequestCellAdjuster_ === 'function')
        ? ptoCanonicalizeIncomingRequestCellAdjuster_(cleanCellValue, canonicalName)
        : cleanCellValue;
      let parsedEntry = null;
      if (typeof ptoAssertValidIncomingRequestCell_ === 'function') {
        parsedEntry = ptoAssertValidIncomingRequestCell_(rawCell, canonicalName);
      }
      const canonicalCell = (parsedEntry && typeof ptoFormatIncomingRequestEntryForWrite_ === 'function')
        ? ptoFormatIncomingRequestEntryForWrite_(parsedEntry, canonicalName)
        : rawCell;
      if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
        ptoAssertIncomingCellMatchesAdjuster_(canonicalCell, canonicalName, parseIncomingRequestCellDetailed_);
      }
      return canonicalCell;
    });
    if (typeof ptoFastRequestIncomingLayoutIsPacked_ === 'function'
      && ptoFastRequestIncomingLayoutIsPacked_(ss)
      && typeof ptoFastRequestAppendCellsToIncomingRow_ === 'function'
      && typeof ptoFastRequestReadTailMetaFromRow_ === 'function') {
      const tail = ptoFastRequestReadTailMetaFromRow_(currentRow);
      ptoFastRequestAppendCellsToIncomingRow_(ss, rowNum, currentRow, canonicalCells, {
        adjusterName: canonicalName,
        rowNum: rowNum,
        nextFreeCol: Number(tail.nextFreeCol || 2),
        tailCol: Number(tail.tailCol || 0),
        tailEntryCount: Number(tail.tailEntryCount || 0),
        tailLength: Number(tail.tailLength || 0)
      });
      try {
        ptoFastRequestMarkDirty_('legacy_append_incoming_requests', { ss: ss, queueRebuild: true });
      } catch (_) {}
      if (typeof ptoInvalidateAllCaches_ === 'function') {
        try { ptoInvalidateAllCaches_(); } catch (_) {}
      }
      return {
        ok: true,
        changed: true,
        rowNum: rowNum,
        canonicalName: canonicalName,
        addedCount: canonicalCells.length
      };
    }

    const nextCol = (typeof ptoFindIncomingAppendColumn_ === 'function')
      ? ptoFindIncomingAppendColumn_(currentRow)
      : Math.max(currentRow.length + 1, 2);
    const requiredLastCol = nextCol + canonicalCells.length - 1;
    if (typeof ptoEnsureIncomingRequestColumns_ === 'function') {
      ptoEnsureIncomingRequestColumns_(reqSheet, requiredLastCol);
    } else if (requiredLastCol > Number(reqSheet.getMaxColumns() || 0) && typeof reqSheet.insertColumnsAfter === 'function') {
      reqSheet.insertColumnsAfter(Number(reqSheet.getMaxColumns() || 0), requiredLastCol - Number(reqSheet.getMaxColumns() || 0));
    }
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowNum, canonicalName);
    }
    reqSheet.getRange(rowNum, nextCol, 1, canonicalCells.length).setValues([canonicalCells]);
    if (typeof ptoVerifyIncomingCells_ === 'function') {
      ptoVerifyIncomingCells_(reqSheet, rowNum, nextCol, canonicalCells);
    }
    if (typeof ptoInvalidateAllCaches_ === 'function') {
      try { ptoInvalidateAllCaches_(); } catch (_) {}
    }

    return {
      ok: true,
      changed: true,
      rowNum: rowNum,
      canonicalName: canonicalName,
      addedCount: newCells.length
    };
  } catch (e) {
    const normalized = (typeof ptoNormalizeIncomingRequestWriteErrorMessage_ === 'function')
      ? ptoNormalizeIncomingRequestWriteErrorMessage_(e)
      : (e && e.message ? e.message : String(e));
    return { ok: false, message: normalized };
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function adjusterResolveBucket_(ss, userName, fallbackBucket) {
  const direct = String(fallbackBucket || '').trim();
  if (direct) return direct;
  const map = getAdjusterBucketMap_(ss || getConfiguredSpreadsheet_());
  return String(map[String(userName || '').trim()] || map[adjusterNormalizePersonKey_(userName)] || '').trim();
}

function adjusterParseDateInputLocal_(value) {
  const raw = String(value || '').trim();
  if (!raw) return null;
  if (typeof ptoParseIsoDateLocal_ === 'function') {
    const isoDate = ptoParseIsoDateLocal_(raw);
    if (isoDate) return isoDate;
  }
  let m = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    const parsed = new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2]));
    return isNaN(parsed) ? null : parsed;
  }
  const direct = new Date(raw);
  if (isNaN(direct)) return null;
  return new Date(direct.getFullYear(), direct.getMonth(), direct.getDate());
}

function toMdy_(dateObj) {
  return Utilities.formatDate(new Date(dateObj), Session.getScriptTimeZone(), "M/d/yyyy");
}

function adjusterA1Col_(col) {
  let n = Number(col || 0);
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

function adjusterBatchWriteCells_(ss, sheet, writes) {
  const batch = Array.isArray(writes) ? writes.filter(w => w && w.row > 0 && w.col > 0) : [];
  if (!batch.length || !sheet) return;
  const isIncomingSheet = String((sheet && sheet.getName && sheet.getName()) || '').trim().toLowerCase() === 'incoming requests';
  if (isIncomingSheet) {
    batch.forEach(function(w) {
      const expectedAdjuster = String(w.adjuster || '').trim();
      if (!expectedAdjuster) throw new Error('Incoming Requests write is missing expected adjuster. Write blocked.');
      if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
        ptoAssertIncomingRowMatchesAdjuster_(sheet, Number(w.row), expectedAdjuster);
      }
      if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
        ptoAssertIncomingCellMatchesAdjuster_(w.value, expectedAdjuster, parseIncomingRequestCellDetailed_);
      }
    });
  }
  try {
    if (typeof Sheets !== 'undefined' && Sheets.Spreadsheets && Sheets.Spreadsheets.Values) {
      const sheetName = String(sheet.getName() || '').replace(/'/g, "''");
      const data = batch.map(function(w) {
        const a1 = `${adjusterA1Col_(w.col)}${Number(w.row)}`;
        return {
          range: `'${sheetName}'!${a1}`,
          values: [[String(w.value == null ? '' : w.value)]]
        };
      });
      Sheets.Spreadsheets.Values.batchUpdate({
        valueInputOption: 'RAW',
        data: data
      }, ss.getId());
      return;
    }
  } catch (e) {
    Logger.log('[adjusterBatchWriteCells_] Falling back to Apps Script writes: ' + (e && e.message ? e.message : e));
  }
  batch.forEach(function(w) {
    sheet.getRange(Number(w.row), Number(w.col)).setValue(String(w.value == null ? '' : w.value));
  });
}

function promoteWaitlistedRequestsForBucketDate_(ss, reqSheet, bucket, dateObj, capacityRules) {
  const day = new Date(dateObj);
  day.setHours(0, 0, 0, 0);
  const dayStr = day.toDateString();
  const dayMdy = toMdy_(day);
  const targetBucket = String(bucket || '').trim();
  const targetBucketKey = adjusterNormalizeBucketKey_(targetBucket);
  const cap = Number(getCap(targetBucket, day, capacityRules || [])) || 0;
  if (cap <= 0) return 0;

  const values = reqSheet.getDataRange().getValues();
  const bucketMap = getAdjusterBucketMap_(ss);
  const departmentMap = getAdjusterDepartmentMap_(ss);
  const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
    ? ptoGetAvailabilityCountingRules_(ss)
    : { hasRules: false, rules: [], compiled: [] };
  let held = 0;
  const waitlisted = [];

  for (let r = 0; r < values.length; r++) {
    const adjuster = String(values[r][0] || '').trim();
    if (!adjuster) continue;
    const adjBucket = String(bucketMap[adjuster] || bucketMap[adjusterNormalizePersonKey_(adjuster)] || '').trim();
    if (adjusterNormalizeBucketKey_(adjBucket) !== targetBucketKey) continue;
    const adjDepartment = String(departmentMap[adjuster] || departmentMap[adjusterNormalizePersonKey_(adjuster)] || '').trim();

    for (let c = 1; c < values[r].length; c++) {
      const raw = String(values[r][c] || '').trim();
      if (!raw.includes('.')) continue;
      const entries = parseIncomingRequestCellDetailed_(raw, adjuster);
      if (!entries.length) continue;
      entries.forEach((entry, i) => {
        const entryDate = new Date(entry.dateMdy).toDateString();
        if (entryDate !== dayStr) return;
        const countsAgainstAvailability = (typeof ptoCountsAgainstAvailability_ === 'function')
          ? ptoCountsAgainstAvailability_({
              rawType: String(entry.type || ''),
              bucket: adjBucket,
              department: adjDepartment
            }, { ss: ss, rulesData: availabilityRulesData })
          : isPtoUsageType_(entry.type);
        if (!countsAgainstAvailability) return;
        const status = String(entry.status || '').trim();
        if (status === 'Approved' || status === 'Pending') {
          held += Number(adjusterRequestWeight_(entry.type) || 0);
          return;
        }
        const wm = status.match(/^Waitlist(?:ed)?(\d+)?$/i);
        if (wm) {
          waitlisted.push({
            rank: Number(wm[1] || 999999),
            row: r + 1,
            col: c + 1,
            idx: i
          });
        }
      });
    }
  }

  const slots = cap - held;
  if (slots <= 0 || !waitlisted.length) return 0;

  waitlisted.sort((a, b) => a.rank - b.rank || a.row - b.row || a.col - b.col || a.idx - b.idx);
  const promoteCount = Math.min(slots, waitlisted.length);
  const promoted = waitlisted.slice(0, promoteCount);
  const remaining = waitlisted.slice(promoteCount);
  const cellsToWrite = Object.create(null);

  const markCell = (row, col, fn) => {
    const key = `${row}:${col}`;
    if (!cellsToWrite[key]) {
      const adjuster = String((values[row - 1] && values[row - 1][0]) || '').trim();
      const raw = String((values[row - 1] && values[row - 1][col - 1]) || '');
      cellsToWrite[key] = {
        row: row,
        col: col,
        adjuster: adjuster,
        entries: parseIncomingRequestCellDetailed_(raw, adjuster)
      };
    }
    fn(cellsToWrite[key].entries);
  };

  promoted.forEach(item => {
    markCell(item.row, item.col, (entries) => {
      const e = entries[item.idx];
      if (!e) return;
      const oldStatus = String(e.status || '').trim();
      e.status = 'Pending';
      if (!/previously waitlisted/i.test(String(e.type || ''))) {
        e.type = `${String(e.type || 'PTO').trim()} - Previously waitlisted (${oldStatus})`;
      }
      e.dateMdy = dayMdy || e.dateMdy;
    });
  });

  remaining.forEach((item, i) => {
    const newRank = i + 1;
    markCell(item.row, item.col, (entries) => {
      const e = entries[item.idx];
      if (!e) return;
      e.status = `Waitlist${newRank}`;
    });
  });

  const writes = [];
  Object.keys(cellsToWrite).forEach(key => {
    const rec = cellsToWrite[key];
    const newCell = formatIncomingRequestCellDetailed_(rec.entries, rec.adjuster);
    if (values[rec.row - 1]) values[rec.row - 1][rec.col - 1] = newCell;
    writes.push({ row: rec.row, col: rec.col, value: newCell, adjuster: rec.adjuster });
  });
  adjusterBatchWriteCells_(ss, reqSheet, writes);

  return promoted.length;
}

function promoteAllWaitlistedRequests_(ss, capacityRules) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet || reqSheet.getLastRow() < 1) return 0;

  const values = reqSheet.getDataRange().getValues();
  const bucketMap = getAdjusterBucketMap_(workbook);
  const departmentMap = getAdjusterDepartmentMap_(workbook);
  const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
    ? ptoGetAvailabilityCountingRules_(workbook)
    : { hasRules: false, rules: [], compiled: [] };
  const targetPairs = Object.create(null);

  for (let r = 0; r < values.length; r++) {
    const adjuster = String(values[r][0] || '').trim();
    if (!adjuster) continue;
    const bucket = String(bucketMap[adjuster] || bucketMap[adjusterNormalizePersonKey_(adjuster)] || '').trim();
    if (!bucket) continue;
    const department = String(departmentMap[adjuster] || departmentMap[adjusterNormalizePersonKey_(adjuster)] || '').trim();

    for (let c = 1; c < values[r].length; c++) {
      const raw = String(values[r][c] || '').trim();
      if (!raw.includes('.')) continue;
      const entries = parseIncomingRequestCellDetailed_(raw, adjuster);
      if (!entries.length) continue;
      entries.forEach(entry => {
        const countsAgainstAvailability = (typeof ptoCountsAgainstAvailability_ === 'function')
          ? ptoCountsAgainstAvailability_({
              rawType: String(entry.type || ''),
              bucket: bucket,
              department: department
            }, { ss: workbook, rulesData: availabilityRulesData })
          : isPtoUsageType_(entry.type);
        if (!countsAgainstAvailability) return;
        const status = String(entry.status || '').trim();
        if (!/^Waitlist(?:ed)?\d*$/i.test(status)) return;
        const d = new Date(entry.dateMdy);
        if (isNaN(d)) return;
        const day = new Date(d.getFullYear(), d.getMonth(), d.getDate());
        targetPairs[`${bucket}|${day.toDateString()}`] = { bucket: bucket, date: day };
      });
    }
  }

  let promotedTotal = 0;
  Object.keys(targetPairs).forEach(key => {
    const target = targetPairs[key];
    promotedTotal += promoteWaitlistedRequestsForBucketDate_(workbook, reqSheet, target.bucket, target.date, capacityRules || []);
  });
  return promotedTotal;
}

/**
 * Capacity Helper
 */
function getCap(bucket, dateObj, rules) {
  const list = Array.isArray(rules) ? rules : [];
  const targetBucket = String(bucket || '').trim();
  const normBucket = function(v) {
    return String(v || '').toLowerCase().replace(/\s+/g, '').replace(/[._\-\/\\()]/g, '');
  };
  const parseCapValue = function(v) {
    if (v == null || v === '') return null;
    const low = String(v).trim().toLowerCase();
    if (!low) return null;
    if (low === 'waitlist' || low === 'closed') return 0;
    const n = Number(v);
    return isNaN(n) ? null : n;
  };
  const dayName = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'][dateObj.getDay()];
  const dayStr = dateObj.toDateString();
  const isGlobalBucket = function(rawBucket) {
    const n = normBucket(rawBucket);
    return n === 'all' || n === '_global' || n === 'global';
  };
  const sameBucket = function(rawBucket) {
    return normBucket(rawBucket) === normBucket(targetBucket);
  };
  const evalRules = function(ruleSet) {
    let val = null;
    for (let i = 0; i < ruleSet.length; i++) {
      const row = ruleSet[i] || [];
      const hasDate = row[2] instanceof Date && !isNaN(row[2]);
      const hasWeekday = String(row[4] || '').trim() !== '';
      if (hasDate || hasWeekday) continue;
      const next = parseCapValue(row[1]);
      if (next != null) val = next;
    }
    for (let i = 0; i < ruleSet.length; i++) {
      const row = ruleSet[i] || [];
      const weekday = String(row[4] || '').trim();
      if (!weekday || String(weekday).toLowerCase() !== String(dayName).toLowerCase()) continue;
      const next = parseCapValue(row[3]);
      if (next != null) val = next;
    }
    for (let i = 0; i < ruleSet.length; i++) {
      const row = ruleSet[i] || [];
      const dateCell = row[2];
      if (!(dateCell instanceof Date) || isNaN(dateCell)) continue;
      if (dateCell.toDateString() !== dayStr) continue;
      const next = parseCapValue(row[3]);
      if (next != null) val = next;
    }
    return val;
  };

  const exactRules = list.filter(r => sameBucket((r || [])[0]));
  const exactVal = evalRules(exactRules);
  if (exactVal != null) return exactVal;

  const globalRules = list.filter(r => isGlobalBucket((r || [])[0]));
  const globalVal = evalRules(globalRules);
  if (globalVal != null) return globalVal;

  return 0;
}

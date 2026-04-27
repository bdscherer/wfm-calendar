/* WFMCode.gs - WFM approvals using current workbook tabs */

function WFMX_PENDING_TAB_() { return 'WFM Worksheet'; }
function WFMX_ADJUSTERS_TAB_() { return 'Adjusters'; }
function WFMX_MANAGERS_TAB_() { return 'Managers'; }
function WFMX_CAPACITY_TAB_CANDIDATES_() { return ['Bucket Capacity', 'BucketCapacity']; }
function WFMX_CALLOFFS_TAB_CANDIDATES_() { return ['Call Offs and WED Days', 'Calls Offs and WED Days', 'Call Offs/WED Days']; }
function WFMX_CACHE_KEY_PENDING_() { return 'wfm_pending_approvals_v2'; }
function WFMX_CACHE_KEY_PENDING_FAST_() { return 'wfm_pending_approvals_fast_v2'; }
function WFMX_CACHE_KEY_PTO_DATA_() { return 'wfm_pto_calendar_data_v2'; }
function WFMX_CACHE_KEY_CALLOFFS_() { return 'wfm_calloffs_data_v1'; }
function WFMX_CACHE_KEY_SUMMARY_FAST_() { return 'wfm_summary_data_fast_v3'; }
function WFMX_CACHE_KEY_CALLOFFS_FAST_() { return 'wfm_calloffs_data_fast_v1'; }
function WFMX_CACHE_KEY_CANCEL_RANGE_OPTIONS_() { return 'wfm_cancel_range_options_v1'; }
function WFMX_FINAL_WRITTEN_WARNING_DISPLAY_HEADER_() { return 'Final Written Warning'; }
function WFMX_FINAL_WRITTEN_WARNING_SHEET_HEADER_() { return 'Adj Meta K7'; }

function wfmFinalWrittenWarningHeaderAliases_() {
  return [
    WFMX_FINAL_WRITTEN_WARNING_DISPLAY_HEADER_(),
    WFMX_FINAL_WRITTEN_WARNING_SHEET_HEADER_(),
    'Roster Flag 2',
    'FinalWrittenWarning'
  ];
}

function wfmCacheKey_(key) {
  if (typeof ptoBuildVersionedCacheKey_ === 'function') {
    return ptoBuildVersionedCacheKey_('wfm:' + String(key || ''));
  }
  return String(key || '');
}

function wfmCacheGetJson_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const cacheKey = wfmCacheKey_(key);
    let raw = '';
    if (typeof ptoCacheGetLarge_ === 'function') {
      raw = ptoCacheGetLarge_(cache, cacheKey) || '';
    }
    if (!raw) raw = cache.get(cacheKey);
    if (!raw) return null;
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

function wfmCachePutJson_(key, value, ttlSeconds) {
  try {
    const cache = CacheService.getScriptCache();
    const cacheKey = wfmCacheKey_(key);
    const ttl = Number(ttlSeconds || 60);
    const raw = JSON.stringify(value);
    if (typeof ptoCachePutLarge_ === 'function') {
      try {
        if (ptoCachePutLarge_(cache, cacheKey, raw, ttl)) return;
      } catch (_) {}
    }
    cache.put(cacheKey, raw, ttl);
  } catch (e) {
    // best effort cache write
  }
}

function wfmCacheRemove_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const cacheKey = wfmCacheKey_(key);
    try { cache.remove(cacheKey); } catch (_) {}
    try {
      const partCount = Number(cache.get(cacheKey + ':parts') || 0);
      if (partCount > 0) {
        const keys = [];
        for (let i = 0; i < partCount; i++) keys.push(cacheKey + ':part:' + i);
        try { cache.removeAll(keys); } catch (_) {}
      }
      try { cache.remove(cacheKey + ':parts'); } catch (_) {}
    } catch (_) {}
  } catch (_) {}
}

function wfmReadSheetValues_(ss, sheetName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const name = String(sheetName || '');
  if (!name) return [];
  if (typeof ptoGetSheetValuesCached_ === 'function') {
    return ptoGetSheetValuesCached_(workbook, name);
  }
  const sh = workbook.getSheetByName(name);
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getDataRange().getValues();
}

function wfmRosterCacheKey_(sheetName) {
  return 'wfm_roster_' + normalizeBucketName_(sheetName || '');
}

function WFMX_UNDO_BATCH_PREFIX_() { return 'wfm_undo_batch_v1'; }

function wfmUndoBatchKey_(batchId) {
  return WFMX_UNDO_BATCH_PREFIX_() + ':' + String(batchId || '');
}

function wfmGenerateUndoBatchId_() {
  return 'batch_' + String(Date.now()) + '_' + String(Math.floor(Math.random() * 1000000));
}

function wfmInvalidateDataCaches_() {
  try {
    const cache = CacheService.getScriptCache();
    [
      WFMX_CACHE_KEY_PENDING_(),
      WFMX_CACHE_KEY_PENDING_FAST_(),
      WFMX_CACHE_KEY_PTO_DATA_(),
      WFMX_CACHE_KEY_CALLOFFS_(),
      WFMX_CACHE_KEY_SUMMARY_FAST_(),
      WFMX_CACHE_KEY_CANCEL_RANGE_OPTIONS_(),
      WFMX_CACHE_KEY_CALLOFFS_FAST_(),
      'wfm_occurrence_tokens_v1',
      wfmRosterCacheKey_(WFMX_ADJUSTERS_TAB_()),
      wfmRosterCacheKey_(WFMX_MANAGERS_TAB_())
    ].forEach(k => {
      try { cache.remove(wfmCacheKey_(k)); } catch (_) {}
    });
  } catch (e) {
    // best effort cache clear
  }
}

function ping() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ssZ");
}

function wfmRequireRole_() {
  return ptoRequireRole_(['WFM', 'ADMIN']);
}

function wfmPerfNow_() {
  return (typeof ptoPerfNow_ === 'function') ? ptoPerfNow_() : Date.now();
}

function wfmPerfLog_(label, meta) {
  if (typeof ptoLogPerf_ === 'function') ptoLogPerf_(label, meta);
}

function wfmBuildMeta_(partial, ss, extras) {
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

function wfmGetIncomingIndex_() {
  if (typeof ptoGetIncomingRequestsIndex_ === 'function') {
    return ptoGetIncomingRequestsIndex_({});
  }
  const ss = getConfiguredSpreadsheet_();
  const values = wfmReadSheetValues_(ss, 'Incoming Requests');
  const entries = [];
  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;
    for (let c = 1; c < row.length; c++) {
      const raw = row[c];
      const parsed = wfmParseIncomingRequestCellDetailed_(raw, adjuster);
      if (parsed.length) {
        parsed.forEach(function(entry) {
          const d = new Date(entry.dateMdy);
          if (isNaN(d)) return;
          d.setHours(0, 0, 0, 0);
          entries.push({
            adjuster: adjuster,
            row: r + 1,
            col: c + 1,
            entryIndex: Number(entry.entryIndex || 0),
            dateMdy: String(entry.dateMdy || ''),
            dateIso: Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
            dateText: d.toDateString(),
            type: String(entry.type || 'PTO'),
            status: String(entry.status || ''),
            weight: wfmRequestWeight_(entry.type || 'PTO'),
            rawCell: String(raw || '')
          });
        });
        continue;
      }
      // Legacy fallback: Date.Status.DateSubmitted and other parseable variants.
      const legacy = wfmParseIncomingRequestCell_(raw);
      legacy.forEach(function(entry, idx) {
        const d = new Date(entry.date);
        if (isNaN(d)) return;
        d.setHours(0, 0, 0, 0);
        entries.push({
          adjuster: adjuster,
          row: r + 1,
          col: c + 1,
          entryIndex: idx,
          dateMdy: Utilities.formatDate(d, Session.getScriptTimeZone(), 'M/d/yyyy'),
          dateIso: Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
          dateText: d.toDateString(),
          type: String(entry.type || 'PTO'),
          status: String(entry.status || ''),
          weight: wfmRequestWeight_(entry.type || 'PTO'),
          rawCell: String(raw || '')
        });
      });
    }
  }
  return { generatedAtIso: new Date().toISOString(), entries: entries };
}

function getPendingApprovals() {
  const t0 = wfmPerfNow_();
  wfmRequireRole_();
  try {
    const hit = wfmCacheGetJson_(WFMX_CACHE_KEY_PENDING_());
    if (hit && Array.isArray(hit.items)) {
      if (!hit.meta) hit.meta = wfmBuildMeta_(false);
      wfmPerfLog_('wfm.getPendingApprovals', { cached: true, count: hit.items.length, tookMs: wfmPerfNow_() - t0 });
      return hit;
    }

    const ss = getConfiguredSpreadsheet_();
    const adjusterIndex = wfmBuildAdjusterIndex_(ss);
    const managerIndex = wfmBuildManagerIndex_(ss);
    const capacities = getBucketCapacities();
    const callOffTypeSet = wfmGetCallOffTypeSet_(ss);
    const occurrenceTokens = wfmGetOccurrenceTokens_(ss);
    const criteria = (typeof ptoGetApprovalCriteria_ === 'function')
      ? ptoGetApprovalCriteria_(ss)
      : { autoApprovalDays: 12, srDirectorRequiredAfterDays: 25 };
    const incomingDerived = wfmBuildIncomingDerived_(ss, null, adjusterIndex, managerIndex, callOffTypeSet);
    const approvalStats = incomingDerived.approvalStats;

    // Source of truth for pending requests is Incoming Requests.
    // We still enrich each record from Adjusters/Managers (kept separate by design).
    const pendingRows = wfmDeduplicatePendingApprovalRows_((incomingDerived.pendingRows || []).slice());
    const currentYear = String(new Date().getFullYear());
    const out = pendingRows.map(r => {
      const year = r.dateISO ? String(r.dateISO).slice(0, 4) : currentYear;
      const adjusterKey = normalizePersonKey_(r.adjuster);
      const adjusterCurrentYearKey = adjusterKey + '|' + currentYear;
      const adjusterRequestYearKey = adjusterKey + '|' + year;
      const ptoUsedOnDate = approvalStats.ptoHeldByAdjusterDate[adjusterKey + '|' + String(r.dateISO || '')] || 0;
      const allUsedOnDate = approvalStats.allHeldByAdjusterDate[adjusterKey + '|' + String(r.dateISO || '')] || 0;
      const totalDaysOffYear = Number(approvalStats.totalDaysOffByAdjusterYear[adjusterRequestYearKey] || 0);
      const pendingWeight = wfmPendingRowWeight_(r);
      const countsAgainstAvailability = wfmPendingRowCountsAgainstPtoUsed_(r, occurrenceTokens, ss);
      const approvedCurrentYearNotes = wfmBuildApprovedCurrentYearNotes_(approvalStats, r.adjuster, [r.dateISO]);
      const srThreshold = Number(criteria.srDirectorRequiredAfterDays || 0);
      const projectedTotalDaysOffYear = totalDaysOffYear + pendingWeight;
      const requiresSrDirectorApproval = srThreshold > 0 && projectedTotalDaysOffYear >= srThreshold;
      const capInfo = capacityEval_(capacities, r.bucket, r.dateISO);
      let capacityLabel = '';
      let capacityTotal = null;
      let availableNowAll = null;
      let availableNowPTO = null;

      if (capInfo.kind === 'no_config') {
        capacityLabel = 'Capacity Not Available';
      } else if (capInfo.kind === 'no_date_capacity') {
        capacityLabel = 'No Capacity for Date';
        capacityTotal = 0;
        availableNowAll = 0;
        availableNowPTO = 0;
      } else if (capInfo.kind === 'waitlist') {
        capacityLabel = 'Waitlist';
      } else if (capInfo.kind === 'numeric') {
        capacityTotal = capInfo.value;
        capacityLabel = String(capInfo.value);
        availableNowAll = Math.max(0, capInfo.value - allUsedOnDate);
        availableNowPTO = Math.max(0, capInfo.value - ptoUsedOnDate);
      }

      return {
        groupId: r.groupId,
        sheetId: r.sheetId,
        rowIndex: r.rowIndex,
        sourceShape: r.sourceShape || '',
        sourceRowIndex: Number(r.sourceRowIndex || 0),
        sourceColIndex: Number(r.sourceColIndex || 0),
        sourceEntryIndex: Number(r.sourceEntryIndex || 0),
        adjuster: r.adjuster,
        bucket: r.bucket,
        department: r.department,
        manager: r.manager,
        scm: r.scm,
        dateISO: r.dateISO,
        year,
        rawType: r.rawType || r.kind || 'PTO',
        kind: r.kind,
        subtype: r.subtype,
        notes: approvedCurrentYearNotes,
        duplicate: false,
        duplicateReasons: [],
        capacity: capacityLabel,
        capacityTotal,
        availableNow: availableNowAll,
        availableNowPTO,
        ptoUsedOnDate: ptoUsedOnDate,
        allUsedOnDate: allUsedOnDate,
        approvedPtoYear: currentYear,
        approvedPtoCount: approvalStats.approvedPtoByAdjusterYear[adjusterCurrentYearKey] || 0,
        totalDaysOffYear,
        totalDaysOffYTD: approvalStats.totalDaysOffYtdByAdjusterYear[adjusterCurrentYearKey] || 0,
        autoApprovalDays: Number(criteria.autoApprovalDays || 0),
        srDirectorRequiredAfterDays: srThreshold,
        projectedTotalDaysOffYear,
        requiresSrDirectorApproval,
        srDirectorName: String(r.srDirectorName || '').trim(),
        countsAgainstAvailability: !!countsAgainstAvailability
      };
    });

    out.sort((a, b) => {
      const ad = String(a.dateISO || '9999-12-31');
      const bd = String(b.dateISO || '9999-12-31');
      if (ad === bd) return String(a.adjuster || '').localeCompare(String(b.adjuster || ''));
      return ad.localeCompare(bd);
    });
    const projectedPtoByAdjusterYear = Object.create(null);
    out.forEach(item => {
      const adjusterKey = normalizePersonKey_(item.adjuster);
      const yearKey = adjusterKey + '|' + String(item.year || currentYear);
      if (!Object.prototype.hasOwnProperty.call(projectedPtoByAdjusterYear, yearKey)) {
        projectedPtoByAdjusterYear[yearKey] = Number(item.approvedPtoCount || 0);
      }
      const pendingPtoWeight = wfmPendingRowCountsAgainstPtoUsed_(item, occurrenceTokens, ss) ? wfmPendingRowWeight_(item) : 0;
      projectedPtoByAdjusterYear[yearKey] = Number(projectedPtoByAdjusterYear[yearKey] || 0) + Number(pendingPtoWeight || 0);
      item.ptoUsedIfApproved = projectedPtoByAdjusterYear[yearKey];
    });

    const response = { items: out, meta: wfmBuildMeta_(false, ss) };
    wfmCachePutJson_(WFMX_CACHE_KEY_PENDING_(), response, 60);
    wfmPerfLog_('wfm.getPendingApprovals', { cached: false, count: out.length, tookMs: wfmPerfNow_() - t0 });
    return response;
  } catch (e) {
    Logger.log('[getPendingApprovals] Fatal error: ' + (e && e.message ? e.message : e));
    throw new Error('Unable to load pending approvals.');
  }
}

function getPendingApprovalsFast() {
  const t0 = wfmPerfNow_();
  wfmRequireRole_();
  try {
    const hit = wfmCacheGetJson_(WFMX_CACHE_KEY_PENDING_FAST_());
    if (hit && Array.isArray(hit.items)) {
      if (!hit.meta) hit.meta = wfmBuildMeta_(true);
      wfmPerfLog_('wfm.getPendingApprovalsFast', { cached: true, count: hit.items.length, tookMs: wfmPerfNow_() - t0 });
      return hit;
    }

    const ss = getConfiguredSpreadsheet_();
    const adjusterIndex = wfmBuildAdjusterIndex_(ss);
    const managerIndex = wfmBuildManagerIndex_(ss);
    const callOffTypeSet = wfmGetCallOffTypeSet_(ss);
    const occurrenceTokens = wfmGetOccurrenceTokens_(ss);
    const criteria = (typeof ptoGetApprovalCriteria_ === 'function')
      ? ptoGetApprovalCriteria_(ss)
      : { autoApprovalDays: 12, srDirectorRequiredAfterDays: 25 };
    const currentYear = String(new Date().getFullYear());
    const entries = wfmGetIncomingEntriesByStatus_({
      statuses: ['Pending'],
      includeRawCell: false
    });

    const out = [];
    entries.forEach(function(entry) {
      const adjuster = String((entry && entry.adjuster) || '').trim();
      if (!adjuster) return;
      const iso = String((entry && entry.dateIso) || '').trim();
      if (!iso) return;

      const split = wfmSplitTypeSubtype_(entry.type || 'PTO');
      const kind = normalizeKindServer_(split.type, split.subtype, callOffTypeSet);
      if (wfmIsHolidayBidApprovalEntry_({
        rawType: split.type,
        subtype: split.subtype,
        kind: kind
      })) return;

      const adj = (adjusterIndex && adjusterIndex[normalizePersonKey_(adjuster)]) || {};
      const manager = String(adj.manager || '').trim();
      const mgr = (managerIndex && managerIndex[normalizePersonKey_(manager)]) || {};
      const bucket = String(adj.bucket || mgr.bucket || '').trim();
      const department = String(adj.department || mgr.department || '').trim();
      const scm = String(mgr.scm || '').trim();
      const year = iso ? String(iso).slice(0, 4) : currentYear;
      const countsAgainstAvailability = wfmCountsAgainstPtoUsed_(entry.type || '', occurrenceTokens, kind, {
        bucket: bucket,
        department: department,
        type: split.type,
        subtype: split.subtype,
        ss: ss
      });

      out.push({
        groupId: 'incoming:' + Number(entry.row || 0) + ':' + Number(entry.col || 0) + ':' + Number(entry.entryIndex || 0),
        sheetId: ss.getId(),
        rowIndex: 'I:' + Number(entry.row || 0) + ':' + Number(entry.col || 0) + ':' + Number(entry.entryIndex || 0),
        sourceShape: 'incoming_cell',
        sourceRowIndex: Number(entry.row || 0),
        sourceColIndex: Number(entry.col || 0),
        sourceEntryIndex: Number(entry.entryIndex || 0),
        adjuster: adjuster,
        bucket: bucket,
        department: department,
        manager: manager,
        scm: scm,
        dateISO: iso,
        year: year,
        rawType: split.type || kind || 'PTO',
        kind: kind,
        subtype: split.subtype || '',
        notes: '',
        duplicate: false,
        duplicateReasons: [],
        capacity: 'Loading...',
        capacityTotal: null,
        availableNow: null,
        availableNowPTO: null,
        ptoUsedOnDate: 0,
        allUsedOnDate: 0,
        approvedPtoYear: currentYear,
        approvedPtoCount: 0,
        totalDaysOffYear: 0,
        totalDaysOffYTD: 0,
        autoApprovalDays: Number(criteria.autoApprovalDays || 0),
        srDirectorRequiredAfterDays: Number(criteria.srDirectorRequiredAfterDays || 0),
        projectedTotalDaysOffYear: 0,
        requiresSrDirectorApproval: false,
        srDirectorName: '',
        countsAgainstAvailability: !!countsAgainstAvailability
      });
    });

    const deduped = wfmDeduplicatePendingApprovalRows_(out);

    deduped.sort((a, b) => {
      const ad = String(a.dateISO || '9999-12-31');
      const bd = String(b.dateISO || '9999-12-31');
      if (ad === bd) return String(a.adjuster || '').localeCompare(String(b.adjuster || ''));
      return ad.localeCompare(bd);
    });

    const projectedPtoByAdjusterYear = Object.create(null);
    deduped.forEach(function(item) {
      const adjusterKey = normalizePersonKey_(item.adjuster);
      const yearKey = adjusterKey + '|' + String(item.year || currentYear);
      if (!Object.prototype.hasOwnProperty.call(projectedPtoByAdjusterYear, yearKey)) {
        projectedPtoByAdjusterYear[yearKey] = 0;
      }
      const pendingPtoWeight = wfmPendingRowCountsAgainstPtoUsed_(item, occurrenceTokens, ss) ? wfmPendingRowWeight_(item) : 0;
      projectedPtoByAdjusterYear[yearKey] = Number(projectedPtoByAdjusterYear[yearKey] || 0) + Number(pendingPtoWeight || 0);
      item.ptoUsedIfApproved = projectedPtoByAdjusterYear[yearKey];
    });

    const response = { items: deduped, partial: true, meta: wfmBuildMeta_(true, ss) };
    wfmCachePutJson_(WFMX_CACHE_KEY_PENDING_FAST_(), response, 45);
    wfmPerfLog_('wfm.getPendingApprovalsFast', { cached: false, count: deduped.length, tookMs: wfmPerfNow_() - t0 });
    return response;
  } catch (e) {
    Logger.log('[getPendingApprovalsFast] Fatal error: ' + (e && e.message ? e.message : e));
    throw new Error('Unable to load pending approvals.');
  }
}

function wfmIsHolidayBidApprovalEntry_(rowOrRawType, maybeKind, maybeSubtype) {
  let rawType = '';
  let subtype = '';
  let kind = '';
  if (rowOrRawType && typeof rowOrRawType === 'object') {
    rawType = String(rowOrRawType.rawType || rowOrRawType.type || '').trim();
    subtype = String(rowOrRawType.subtype || '').trim();
    kind = String(rowOrRawType.kind || '').trim();
  } else {
    rawType = String(rowOrRawType || '').trim();
    kind = String(maybeKind || '').trim();
    subtype = String(maybeSubtype || '').trim();
  }
  const blob = [rawType, subtype, kind].filter(Boolean).join(' ').toLowerCase();
  return /holiday[\s_-]*bid/.test(blob);
}

function wfmPendingApprovalSemanticKey_(row) {
  const rec = (row && typeof row === 'object') ? row : {};
  const adjusterKey = normalizePersonKey_(String(rec.adjuster || '').trim());
  const dateISO = String(rec.dateISO || '').trim();
  if (!adjusterKey || !dateISO) return '';
  const rawType = normalizeCallOffTypeToken_(rec.rawType || rec.type || rec.kind || '');
  const subtype = normalizeCallOffTypeToken_(rec.subtype || '');
  const kind = normalizeCallOffTypeToken_(rec.kind || '');
  return [adjusterKey, dateISO, rawType, subtype, kind].join('|');
}

function wfmDeduplicatePendingApprovalRows_(rows) {
  const source = Array.isArray(rows) ? rows : [];
  const seen = new Set();
  const out = [];
  source.forEach(function(row) {
    if (!row) return;
    if (wfmIsHolidayBidApprovalEntry_(row)) return;
    const key = wfmPendingApprovalSemanticKey_(row);
    if (key) {
      if (seen.has(key)) return;
      seen.add(key);
    }
    out.push(row);
  });
  return out;
}

function wfmGetApprovalsLite() {
  wfmRequireRole_();
  const res = getPendingApprovals() || { items: [] };
  const items = Array.isArray(res.items) ? res.items : [];
  return {
    totalPending: items.length,
    byBucket: items.reduce(function(acc, item) {
      const bucket = String((item && item.bucket) || '').trim() || 'Unassigned';
      acc[bucket] = Number(acc[bucket] || 0) + 1;
      return acc;
    }, {}),
    byDate: items.reduce(function(acc, item) {
      const iso = String((item && item.dateISO) || '');
      if (!iso) return acc;
      acc[iso] = Number(acc[iso] || 0) + 1;
      return acc;
    }, {})
  };
}

function wfmParseIsoLocalDate_(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return isNaN(d) ? null : d;
}

function wfmForecastStartOfWeek_(d) {
  const out = new Date(d);
  const dow = out.getDay();
  const delta = (dow + 6) % 7;
  out.setDate(out.getDate() - delta);
  out.setHours(0, 0, 0, 0);
  return out;
}

function wfmGetUtilizationForecast(params) {
  ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const options = params || {};
  const granularity = String(options.granularity || 'daily').toLowerCase() === 'weekly' ? 'weekly' : 'daily';
  const horizonDays = Math.max(7, Math.min(180, Number(options.horizonDays || 30)));
  const filterBucket = String(options.bucket || '').trim();
  const filterDepartment = String(options.department || '').trim();
  const filterManager = String(options.manager || '').trim();

  const ss = getConfiguredSpreadsheet_();
  const capacities = getBucketCapacities();
  const criteria = (typeof ptoGetApprovalCriteria_ === 'function')
    ? ptoGetApprovalCriteria_(ss)
    : { utilizationWatchThresholdPct: 85, utilizationCriticalThresholdPct: 100 };
  const watchThreshold = Number(criteria.utilizationWatchThresholdPct || 85);
  const criticalThreshold = Number(criteria.utilizationCriticalThresholdPct || 100);

  const adjusterIndex = wfmBuildAdjusterIndex_(ss);
  const managerIndex = wfmBuildManagerIndex_(ss);
  const callOffTypeSet = wfmGetCallOffTypeSet_(ss);
  const reqValues = wfmReadSheetValues_(ss, 'Incoming Requests');
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const end = new Date(today);
  end.setDate(end.getDate() + horizonDays - 1);

  const approvedByBucketDate = Object.create(null);
  const pendingByBucketDate = Object.create(null);
  const observedBuckets = new Set(filterBucket ? [filterBucket] : []);

  const setWeighted = function(mapObj, key, weight) {
    mapObj[key] = Math.max(Number(mapObj[key] || 0), Number(weight || 0));
  };

  for (let r = 0; r < reqValues.length; r++) {
    const row = reqValues[r] || [];
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;
    const adj = (adjusterIndex && adjusterIndex[normalizePersonKey_(adjuster)]) || {};
    const manager = String(adj.manager || '').trim();
    const mgr = (managerIndex && managerIndex[normalizePersonKey_(manager)]) || {};
    const bucket = String(adj.bucket || mgr.bucket || '').trim();
    const department = String(adj.department || mgr.department || '').trim();
    if (filterBucket && bucket !== filterBucket) continue;
    if (filterDepartment && department !== filterDepartment) continue;
    if (filterManager && manager !== filterManager) continue;
    observedBuckets.add(bucket || '_GLOBAL');

    for (let c = 1; c < row.length; c++) {
      const entries = wfmParseIncomingRequestCellDetailed_(row[c], adjuster);
      entries.forEach(entry => {
        const normalized = wfmNormalizeStatus_(entry.status);
        if (normalized !== 'Approved' && normalized !== 'Pending') return;
        const dateObj = new Date(entry.dateMdy);
        if (isNaN(dateObj)) return;
        dateObj.setHours(0, 0, 0, 0);
        if (dateObj < today || dateObj > end) return;
        const iso = wfmDateToISO_(dateObj);
        if (!iso) return;
        const split = wfmSplitTypeSubtype_(entry.type || 'PTO');
        const kind = normalizeKindServer_(split.type, split.subtype, callOffTypeSet);
        const weight = wfmRequestWeight_(entry.type);
        const key = (bucket || '_GLOBAL') + '|' + normalizePersonKey_(adjuster) + '|' + iso;
        if (normalized === 'Approved') setWeighted(approvedByBucketDate, key, weight);
        if (normalized === 'Pending' && !/holiday\s*bid/i.test(String(entry.type || '')) && kind !== 'Holiday Bid') {
          setWeighted(pendingByBucketDate, key, weight);
        }
      });
    }
  }

  const byDate = Object.create(null);
  const addByDate = function(mapObj, type) {
    Object.keys(mapObj).forEach(key => {
      const parts = key.split('|');
      const bucket = parts[0] || '_GLOBAL';
      const iso = parts[2] || '';
      if (!iso) return;
      if (!byDate[iso]) byDate[iso] = { approved: 0, pending: 0, capacities: [] };
      byDate[iso][type] += Number(mapObj[key] || 0);
      if (byDate[iso].capacities.indexOf(bucket) < 0) byDate[iso].capacities.push(bucket);
    });
  };
  addByDate(approvedByBucketDate, 'approved');
  addByDate(pendingByBucketDate, 'pending');

  const recordsByKey = Object.create(null);
  let cursor = new Date(today);
  while (cursor <= end) {
    const iso = wfmDateToISO_(cursor);
    const dayData = byDate[iso] || { approved: 0, pending: 0, capacities: [] };
    const capBuckets = dayData.capacities.length ? dayData.capacities.slice() : Array.from(observedBuckets);
    let capacity = 0;
    let hasNumericCapacity = false;
    capBuckets.forEach(bucket => {
      const capInfo = capacityEval_(capacities, bucket === '_GLOBAL' ? '' : bucket, iso);
      if (capInfo.kind === 'numeric') {
        hasNumericCapacity = true;
        capacity += Number(capInfo.value || 0);
      }
    });
    const approvedWeight = Number(dayData.approved || 0);
    const pendingWeight = Number(dayData.pending || 0);
    const projectedWeight = approvedWeight + pendingWeight;
    const utilizationPct = hasNumericCapacity && capacity > 0 ? (approvedWeight / capacity) * 100 : null;
    const projectedPct = hasNumericCapacity && capacity > 0 ? (projectedWeight / capacity) * 100 : null;
    let riskLevel = 'normal';
    if (projectedPct != null && projectedPct >= criticalThreshold) riskLevel = 'critical';
    else if (projectedPct != null && projectedPct >= watchThreshold) riskLevel = 'watch';

    const key = granularity === 'weekly' ? wfmDateToISO_(wfmForecastStartOfWeek_(cursor)) : iso;
    if (!recordsByKey[key]) {
      recordsByKey[key] = {
        period_start: key,
        approved_weight: 0,
        pending_weight: 0,
        capacity: 0,
        has_capacity: false
      };
    }
    recordsByKey[key].approved_weight += approvedWeight;
    recordsByKey[key].pending_weight += pendingWeight;
    if (hasNumericCapacity) {
      recordsByKey[key].has_capacity = true;
      recordsByKey[key].capacity += capacity;
    }
    cursor.setDate(cursor.getDate() + 1);
  }

  const rows = Object.keys(recordsByKey).sort().map(k => {
    const rec = recordsByKey[k];
    const projected = Number(rec.approved_weight || 0) + Number(rec.pending_weight || 0);
    const capacity = rec.has_capacity ? Number(rec.capacity || 0) : null;
    const utilizationPct = capacity && capacity > 0 ? (Number(rec.approved_weight || 0) / capacity) * 100 : null;
    const projectedPct = capacity && capacity > 0 ? (projected / capacity) * 100 : null;
    let riskLevel = 'normal';
    if (projectedPct != null && projectedPct >= criticalThreshold) riskLevel = 'critical';
    else if (projectedPct != null && projectedPct >= watchThreshold) riskLevel = 'watch';
    return {
      period_start: rec.period_start,
      approved_weight: Number(rec.approved_weight || 0),
      pending_weight: Number(rec.pending_weight || 0),
      capacity: capacity,
      utilization_pct: utilizationPct,
      projected_utilization_pct: projectedPct,
      risk_level: riskLevel
    };
  });

  return {
    ok: true,
    granularity: granularity,
    horizon_days: horizonDays,
    thresholds: { watch_pct: watchThreshold, critical_pct: criticalThreshold },
    filters: { bucket: filterBucket, department: filterDepartment, manager: filterManager },
    rows: rows
  };
}

function wfmGetIncomingEntriesByStatus_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const statuses = Array.isArray(opts.statuses) ? opts.statuses : [];
  const adjusters = Array.isArray(opts.adjusters) ? opts.adjusters : [];
  const includeRawCell = opts.includeRawCell !== false;
  if (typeof ptoGetIncomingRequestsIndex_ === 'function') {
    const idx = ptoGetIncomingRequestsIndex_({
      statuses: statuses,
      adjusters: adjusters,
      includeRawCell: includeRawCell,
      fastStatusScan: true
    });
    return (idx && idx.entries) || [];
  }

  const fallback = wfmGetIncomingIndex_();
  const entries = (fallback && fallback.entries) || [];
  const allowStatus = new Set((statuses || []).map(function(s) { return wfmNormalizeStatus_(s); }).filter(Boolean));
  const scopedAdjusters = new Set((adjusters || []).map(function(a) { return String(a || '').trim(); }).filter(Boolean));
  const scopedAdjustersNorm = new Set(Array.from(scopedAdjusters).map(function(a) { return normalizePersonKey_(a); }));

  return entries.filter(function(entry) {
    const adjuster = String((entry && entry.adjuster) || '').trim();
    if (scopedAdjusters.size) {
      const norm = normalizePersonKey_(adjuster);
      if (!scopedAdjusters.has(adjuster) && !scopedAdjustersNorm.has(norm)) return false;
    }
    if (allowStatus.size) {
      const status = wfmNormalizeStatus_(entry && entry.status);
      if (!allowStatus.has(status)) return false;
    }
    return true;
  }).map(function(entry) {
    if (includeRawCell) return entry;
    const clone = Object.assign({}, entry);
    clone.rawCell = '';
    return clone;
  });
}

function wfmBuildIncomingDerived_(ss, reqValues, adjusterIndex, managerIndex, callOffTypeSet) {
  // WFM's "YTD" column is intended to show all approved time scheduled in the
  // current calendar year, including future-dated approvals later this year.
  const currentYear = String(new Date().getFullYear());
  const approvalStats = {
    approvedPtoByAdjusterYear: Object.create(null),
    totalDaysOffByAdjusterYear: Object.create(null),
    totalDaysOffYtdByAdjusterYear: Object.create(null),
    ptoHeldByAdjusterDate: Object.create(null),
    allHeldByAdjusterDate: Object.create(null),
    approvedAnyByAdjusterDate: Object.create(null)
  };
  const pendingRows = [];
  const heldAllByDate = Object.create(null);
  const heldPtoByDate = Object.create(null);
  const approvedPtoByDate = Object.create(null);
  const approvedAnyByDate = Object.create(null);
  const approvedCurrentYearByDate = Object.create(null);
  const occurrenceTokens = wfmGetOccurrenceTokens_(ss);

  const pendingEntries = wfmGetIncomingEntriesByStatus_({
    statuses: ['Pending'],
    includeRawCell: true
  });
  const scopedAdjusters = new Set();
  pendingEntries.forEach(function(entry) {
    const adjuster = String(entry.adjuster || '').trim();
    if (!adjuster) return;
    const adj = (adjusterIndex && adjusterIndex[normalizePersonKey_(adjuster)]) || {};
    const manager = String(adj.manager || '').trim();
    const mgr = (managerIndex && managerIndex[normalizePersonKey_(manager)]) || {};
    const bucket = String(adj.bucket || mgr.bucket || '').trim();
    const department = String(adj.department || mgr.department || '').trim();
    const scm = String(mgr.scm || '').trim();
    const iso = String(entry.dateIso || '');
    if (!iso) return;
    const split = wfmSplitTypeSubtype_(entry.type || 'PTO');
    const kind = normalizeKindServer_(split.type, split.subtype, callOffTypeSet);
    if (wfmIsHolidayBidApprovalEntry_({
      rawType: split.type,
      subtype: split.subtype,
      kind: kind
    })) return;
    pendingRows.push({
      groupId: 'incoming:' + Number(entry.row || 0) + ':' + Number(entry.col || 0) + ':' + Number(entry.entryIndex || 0),
      sheetId: ss.getId(),
      rowIndex: 'I:' + Number(entry.row || 0) + ':' + Number(entry.col || 0) + ':' + Number(entry.entryIndex || 0),
      sourceShape: 'incoming_cell',
      sourceRowIndex: Number(entry.row || 0),
      sourceColIndex: Number(entry.col || 0),
      sourceEntryIndex: Number(entry.entryIndex || 0),
      adjuster: adjuster,
      bucket: bucket,
      department: department,
      manager: manager,
      scm: scm,
      dateISO: iso,
      rawType: split.type,
      kind: kind,
      subtype: split.subtype,
      notes: String(entry.rawCell || '').trim(),
      srDirectorName: ''
    });
    scopedAdjusters.add(adjuster);
  });
  if (!pendingRows.length || !scopedAdjusters.size) {
    return { approvalStats: approvalStats, pendingRows: wfmDeduplicatePendingApprovalRows_(pendingRows) };
  }

  const scopedEntries = wfmGetIncomingEntriesByStatus_({
    statuses: ['Approved', 'Pending'],
    adjusters: Array.from(scopedAdjusters),
    includeRawCell: false
  });
  scopedEntries.forEach(function(entry) {
    const adjuster = String(entry.adjuster || '').trim();
    if (!adjuster) return;
    const iso = String(entry.dateIso || '');
    if (!iso) return;
    const adjusterKey = normalizePersonKey_(adjuster);
    const adj = (adjusterIndex && adjusterIndex[adjusterKey]) || {};
    const managerName = String(adj.manager || '').trim();
    const mgr = (managerIndex && managerIndex[normalizePersonKey_(managerName)]) || {};
    const bucket = String(adj.bucket || mgr.bucket || '').trim();
    const department = String(adj.department || mgr.department || '').trim();
    const normalizedStatus = wfmNormalizeStatus_(entry.status);
    const isApproved = normalizedStatus === 'Approved';
    const isPending = normalizedStatus === 'Pending';
    if (!isApproved && !isPending) return;
    const dateObj = new Date(iso + 'T00:00:00');
    if (isNaN(dateObj)) return;
    const weight = Number(entry.weight || wfmRequestWeight_(entry.type));
    const split = wfmSplitTypeSubtype_(entry.type || 'PTO');
    const kind = normalizeKindServer_(split.type, split.subtype, callOffTypeSet);
    const countsAgainstPtoUsed = wfmCountsAgainstPtoUsed_(entry.type || '', occurrenceTokens, kind, {
      bucket: bucket,
      department: department,
      type: split.type,
      subtype: split.subtype,
      ss: ss
    });
    const dateKey = adjusterKey + '|' + iso;

    heldAllByDate[dateKey] = Math.max(Number(heldAllByDate[dateKey] || 0), Number(weight || 0));
    if (countsAgainstPtoUsed) heldPtoByDate[dateKey] = Math.max(Number(heldPtoByDate[dateKey] || 0), Number(weight || 0));
    if (isApproved && countsAgainstPtoUsed) approvedPtoByDate[dateKey] = Math.max(Number(approvedPtoByDate[dateKey] || 0), Number(weight || 0));
    if (isApproved) approvedAnyByDate[dateKey] = Math.max(Number(approvedAnyByDate[dateKey] || 0), Number(weight || 0));
    if (isApproved && String(iso).slice(0, 4) === currentYear) {
      approvedCurrentYearByDate[dateKey] = Math.max(Number(approvedCurrentYearByDate[dateKey] || 0), Number(weight || 0));
    }
  });

  Object.keys(heldAllByDate).forEach(dateKey => {
    approvalStats.allHeldByAdjusterDate[dateKey] = Number(heldAllByDate[dateKey] || 0);
  });
  Object.keys(heldPtoByDate).forEach(dateKey => {
    approvalStats.ptoHeldByAdjusterDate[dateKey] = Number(heldPtoByDate[dateKey] || 0);
  });
  Object.keys(approvedPtoByDate).forEach(dateKey => {
    const parts = String(dateKey || '').split('|');
    const adjusterKey = String(parts[0] || '');
    const iso = String(parts[1] || '');
    const year = iso ? String(iso).slice(0, 4) : '';
    if (!adjusterKey || !year) return;
    const yearKey = adjusterKey + '|' + year;
    approvalStats.approvedPtoByAdjusterYear[yearKey] = Number(approvalStats.approvedPtoByAdjusterYear[yearKey] || 0) + Number(approvedPtoByDate[dateKey] || 0);
  });
  Object.keys(approvedAnyByDate).forEach(dateKey => {
    const parts = String(dateKey || '').split('|');
    const adjusterKey = String(parts[0] || '');
    const iso = String(parts[1] || '');
    const year = iso ? String(iso).slice(0, 4) : '';
    if (!adjusterKey || !year) return;
    const yearKey = adjusterKey + '|' + year;
    approvalStats.totalDaysOffByAdjusterYear[yearKey] = Number(approvalStats.totalDaysOffByAdjusterYear[yearKey] || 0) + Number(approvedAnyByDate[dateKey] || 0);
  });
  Object.keys(approvedCurrentYearByDate).forEach(dateKey => {
    const parts = String(dateKey || '').split('|');
    const adjusterKey = String(parts[0] || '');
    const iso = String(parts[1] || '');
    const year = iso ? String(iso).slice(0, 4) : '';
    if (!adjusterKey || !year) return;
    const yearKey = adjusterKey + '|' + year;
    approvalStats.totalDaysOffYtdByAdjusterYear[yearKey] = Number(approvalStats.totalDaysOffYtdByAdjusterYear[yearKey] || 0) + Number(approvedCurrentYearByDate[dateKey] || 0);
  });
  Object.keys(approvedAnyByDate).forEach(dateKey => {
    approvalStats.approvedAnyByAdjusterDate[dateKey] = Number(approvedAnyByDate[dateKey] || 0);
  });

  return { approvalStats: approvalStats, pendingRows: wfmDeduplicatePendingApprovalRows_(pendingRows) };
}

function wfmBuildApprovedCurrentYearNotes_(approvalStats, adjusterName, excludeIsoDates) {
  const stats = (approvalStats && typeof approvalStats === 'object') ? approvalStats : {};
  const approvedByDate = (stats.approvedAnyByAdjusterDate && typeof stats.approvedAnyByAdjusterDate === 'object')
    ? stats.approvedAnyByAdjusterDate
    : {};
  const adjusterKey = normalizePersonKey_(String(adjusterName || '').trim());
  if (!adjusterKey) return '';
  const currentYear = String(new Date().getFullYear());
  const excluded = new Set((Array.isArray(excludeIsoDates) ? excludeIsoDates : []).map(function(iso) {
    return String(iso || '').trim();
  }).filter(Boolean));
  const approvedIsoDates = Object.keys(approvedByDate).map(function(dateKey) {
    const parts = String(dateKey || '').split('|');
    return {
      adjusterKey: String(parts[0] || '').trim(),
      iso: String(parts[1] || '').trim(),
      units: Number(approvedByDate[dateKey] || 0)
    };
  }).filter(function(item) {
    return item.adjusterKey === adjusterKey
      && item.iso
      && String(item.iso).slice(0, 4) === currentYear
      && !excluded.has(item.iso)
      && item.units > 0;
  }).map(function(item) {
    return item.iso;
  }).sort();
  return approvedIsoDates.map(function(iso) {
    const parts = String(iso || '').split('-');
    if (parts.length !== 3) return iso;
    return `${Number(parts[1])}/${Number(parts[2])}/${parts[0]}`;
  }).join(', ');
}

function wfmPendingDedupeKey_(row) {
  const r = row || {};
  return [
    normalizePersonKey_(String(r.adjuster || '')),
    String(r.dateISO || ''),
    String(r.kind || ''),
    String(r.subtype || '')
  ].join('|');
}

function wfmMergePendingRows_(primaryRows, fallbackRows) {
  const out = Array.isArray(primaryRows) ? primaryRows.slice() : [];
  const seen = new Set(out.map(wfmPendingDedupeKey_));
  const incoming = Array.isArray(fallbackRows) ? fallbackRows : [];
  incoming.forEach(r => {
    const key = wfmPendingDedupeKey_(r);
    if (!key || seen.has(key)) return;
    seen.add(key);
    out.push(r);
  });
  return out;
}

function wfmRequestWeight_(rawType) {
  return /half|partial|0\.5/i.test(String(rawType || '')) ? 0.5 : 1;
}

function wfmOccurrenceNorm_(value) {
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function wfmOccurrenceCompact_(value) {
  return wfmOccurrenceNorm_(value).replace(/\s+/g, '');
}

function wfmExpandOccurrenceTokenAliases_(value) {
  const text = String(value || '').trim();
  if (!text) return [];
  const compact = wfmOccurrenceCompact_(text);
  const out = [text];
  if (compact === 'calloff' || compact === 'calloffs') {
    out.push('Call Off');
    out.push('Call-Off');
    out.push('Call Offs');
    out.push('Call-Offs');
  }
  const seen = Object.create(null);
  return out.filter(function(token) {
    const key = wfmOccurrenceCompact_(token);
    if (!key || seen[key]) return false;
    seen[key] = true;
    return true;
  });
}

function wfmGetOccurrenceTokens_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const hit = wfmCacheGetJson_('wfm_occurrence_tokens_v1');
  if (hit && Array.isArray(hit.tokens)) return hit.tokens.slice();
  const values = wfmReadSheetValues_(workbook, 'Occurrences');
  const seen = Object.create(null);
  const out = [];
  for (let r = 0; r < values.length; r++) {
    const token = String((values[r] && values[r][0]) || '').trim();
    if (!token || /^type$/i.test(token)) continue;
    const aliases = wfmExpandOccurrenceTokenAliases_(token);
    for (let i = 0; i < aliases.length; i++) {
      const alias = aliases[i];
      const compact = wfmOccurrenceCompact_(alias);
      if (!compact || seen[compact]) continue;
      seen[compact] = true;
      out.push(alias);
    }
  }
  wfmCachePutJson_('wfm_occurrence_tokens_v1', { tokens: out }, 300);
  return out;
}

function wfmCountsAgainstPtoUsed_(rawType, occurrenceTokens, fallbackKind, context) {
  const ctx = (context && typeof context === 'object') ? context : {};
  if (typeof ptoCountsAgainstPto_ === 'function') {
    const split = (typeof ptoSplitTypeSubtype_ === 'function')
      ? ptoSplitTypeSubtype_(rawType, ctx.subtype || '')
      : wfmSplitTypeSubtype_(rawType || '');
    return ptoCountsAgainstPto_({
      rawType: String(rawType || ''),
      type: String((ctx.type != null ? ctx.type : split.type) || ''),
      subtype: String((ctx.subtype != null ? ctx.subtype : split.subtype) || ''),
      bucket: String(ctx.bucket || ''),
      department: String(ctx.department || ''),
      fallbackKind: String(fallbackKind || '')
    }, {
      ss: ctx.ss || getConfiguredSpreadsheet_(),
      defaultResult: String(fallbackKind || '').trim() === 'PTO'
    });
  }
  return String(fallbackKind || '').trim() === 'PTO';
}

function wfmPendingRowCountsAgainstPtoUsed_(row, occurrenceTokens, ss) {
  const r = row || {};
  const rawType = [
    String(r.rawType || ''),
    String(r.subtype || '')
  ].filter(Boolean).join(' - ') || String(r.kind || '');
  return wfmCountsAgainstPtoUsed_(rawType, occurrenceTokens, r.kind, {
    bucket: String(r.bucket || ''),
    department: String(r.department || ''),
    type: String(r.rawType || ''),
    subtype: String(r.subtype || ''),
    ss: ss || getConfiguredSpreadsheet_()
  });
}

function wfmPendingRowWeight_(row) {
  const typeBlob = [
    String((row && row.kind) || ''),
    String((row && row.subtype) || ''),
    String((row && row.notes) || '')
  ].join(' ');
  return wfmRequestWeight_(typeBlob);
}

function wfmBuildApprovalStats_(ss) {
  const out = {
    approvedPtoByAdjusterYear: Object.create(null),
    totalDaysOffByAdjusterYear: Object.create(null),
    totalDaysOffYtdByAdjusterYear: Object.create(null),
    ptoHeldByAdjusterDate: Object.create(null),
    allHeldByAdjusterDate: Object.create(null),
    approvedAnyByAdjusterDate: Object.create(null)
  };

  try {
    const reqSheet = ss.getSheetByName('Incoming Requests');
    if (!reqSheet || reqSheet.getLastRow() < 1) return out;
    const adjusterIndex = wfmBuildAdjusterIndex_(ss);
    const managerIndex = wfmBuildManagerIndex_(ss);
    const callOffTypeSet = wfmGetCallOffTypeSet_(ss);
    const occurrenceTokens = wfmGetOccurrenceTokens_(ss);
    const values = wfmReadSheetValues_(ss, 'Incoming Requests');
    // WFM's "YTD" metric includes all approved time scheduled in the current
    // year, even if the date has not happened yet.
    const currentYear = String(new Date().getFullYear());
    const heldAllByDate = Object.create(null);      // adjuster|iso -> max weight
    const heldPtoByDate = Object.create(null);      // adjuster|iso -> max weight
    const approvedPtoByDate = Object.create(null);  // adjuster|iso -> max weight
    const approvedAnyByDate = Object.create(null);  // adjuster|iso -> max weight
    const approvedCurrentYearByDate = Object.create(null);  // adjuster|iso -> max weight

    for (let r = 0; r < values.length; r++) {
      const row = values[r] || [];
      const adjuster = String(row[0] || '').trim();
      if (!adjuster) continue;
      const adjusterKey = normalizePersonKey_(adjuster);
      const adj = (adjusterIndex && adjusterIndex[adjusterKey]) || {};
      const managerName = String(adj.manager || '').trim();
      const mgr = (managerIndex && managerIndex[normalizePersonKey_(managerName)]) || {};
      const bucket = String(adj.bucket || mgr.bucket || '').trim();
      const department = String(adj.department || mgr.department || '').trim();

      for (let c = 1; c < row.length; c++) {
        const raw = row[c];
        const entries = wfmParseIncomingRequestCell_(raw);
        if (!entries.length) continue;

        entries.forEach(entry => {
          const normalizedStatus = wfmNormalizeStatus_(entry.status);
          const isApproved = normalizedStatus === 'Approved';
          const isPending = normalizedStatus === 'Pending';
          if (!isApproved && !isPending) return;
          const dateObj = new Date(entry.date);
          if (isNaN(dateObj)) return;
          dateObj.setHours(0, 0, 0, 0);
          const iso = wfmDateToISO_(dateObj);
          const weight = wfmRequestWeight_(entry.type);
          const split = wfmSplitTypeSubtype_(entry.type || 'PTO');
          const kind = normalizeKindServer_(split.type, split.subtype, callOffTypeSet);
          const countsAgainstPtoUsed = wfmCountsAgainstPtoUsed_(entry.type || '', occurrenceTokens, kind, {
            bucket: bucket,
            department: department,
            type: split.type,
            subtype: split.subtype,
            ss: ss
          });

          const dateKey = adjusterKey + '|' + iso;
          heldAllByDate[dateKey] = Math.max(Number(heldAllByDate[dateKey] || 0), Number(weight || 0));
          if (countsAgainstPtoUsed) {
            heldPtoByDate[dateKey] = Math.max(Number(heldPtoByDate[dateKey] || 0), Number(weight || 0));
          }

          if (isApproved && countsAgainstPtoUsed) {
            approvedPtoByDate[dateKey] = Math.max(Number(approvedPtoByDate[dateKey] || 0), Number(weight || 0));
          }
          if (isApproved) {
            approvedAnyByDate[dateKey] = Math.max(Number(approvedAnyByDate[dateKey] || 0), Number(weight || 0));
          }

          if (isApproved && String(iso).slice(0, 4) === currentYear) {
            approvedCurrentYearByDate[dateKey] = Math.max(Number(approvedCurrentYearByDate[dateKey] || 0), Number(weight || 0));
          }
        });
      }
    }

    Object.keys(heldAllByDate).forEach(dateKey => {
      out.allHeldByAdjusterDate[dateKey] = Number(heldAllByDate[dateKey] || 0);
    });
    Object.keys(heldPtoByDate).forEach(dateKey => {
      out.ptoHeldByAdjusterDate[dateKey] = Number(heldPtoByDate[dateKey] || 0);
    });
    Object.keys(approvedPtoByDate).forEach(dateKey => {
      const parts = String(dateKey || '').split('|');
      const adjusterKey = String(parts[0] || '');
      const iso = String(parts[1] || '');
      const year = iso ? String(iso).slice(0, 4) : '';
      if (!adjusterKey || !year) return;
      const yearKey = adjusterKey + '|' + year;
      out.approvedPtoByAdjusterYear[yearKey] = Number(out.approvedPtoByAdjusterYear[yearKey] || 0) + Number(approvedPtoByDate[dateKey] || 0);
    });
    Object.keys(approvedAnyByDate).forEach(dateKey => {
      const parts = String(dateKey || '').split('|');
      const adjusterKey = String(parts[0] || '');
      const iso = String(parts[1] || '');
      const year = iso ? String(iso).slice(0, 4) : '';
      if (!adjusterKey || !year) return;
      const yearKey = adjusterKey + '|' + year;
      out.totalDaysOffByAdjusterYear[yearKey] = Number(out.totalDaysOffByAdjusterYear[yearKey] || 0) + Number(approvedAnyByDate[dateKey] || 0);
    });
    Object.keys(approvedCurrentYearByDate).forEach(dateKey => {
      const parts = String(dateKey || '').split('|');
      const adjusterKey = String(parts[0] || '');
      const iso = String(parts[1] || '');
      const year = iso ? String(iso).slice(0, 4) : '';
      if (!adjusterKey || !year) return;
      const yearKey = adjusterKey + '|' + year;
      out.totalDaysOffYtdByAdjusterYear[yearKey] = Number(out.totalDaysOffYtdByAdjusterYear[yearKey] || 0) + Number(approvedCurrentYearByDate[dateKey] || 0);
    });
    Object.keys(approvedAnyByDate).forEach(dateKey => {
      out.approvedAnyByAdjusterDate[dateKey] = Number(approvedAnyByDate[dateKey] || 0);
    });
  } catch (e) {
    Logger.log('[wfmBuildApprovalStats_] Error: ' + (e && e.message ? e.message : e));
  }

  return out;
}

function wfmReadPendingRows_(ss, adjusterIndex, managerIndex) {
  const sh = ss.getSheetByName(WFMX_PENDING_TAB_());
  if (!sh || sh.getLastRow() < 2) return [];

  const values = wfmReadSheetValues_(ss, WFMX_PENDING_TAB_());
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const hmap = wfmHeaderMap_(headers);

  const iAdjuster = wfmHIndex_(hmap, ['Adjuster', 'Employee', 'Name']);
  const iDate = wfmHIndex_(hmap, ['Date', 'PTO Date', 'Start Date', 'Day']);
  const iType = wfmHIndex_(hmap, ['Type', 'PTO Type', 'Category']);
  const iSubtype = wfmHIndex_(hmap, ['Subtype', 'Reason', 'Subcategory']);
  const iNotes = wfmHIndex_(hmap, ['Notes', 'Comment']);
  const iBucket = wfmHIndex_(hmap, ['Bucket', 'Team']);
  const iManager = wfmHIndex_(hmap, ['Manager']);
  const iDepartment = wfmHIndex_(hmap, ['Department', 'Dept']);
  const iScm = wfmHIndex_(hmap, ['SCM', 'Sr. Manager', 'Senior Manager', 'Sr Manager']);
  const iSrDirector = wfmHIndex_(hmap, ['Approving Sr Director', 'Sr Director Approver', 'Sr Director Approval', 'Senior Director Approval', 'Senior Director']);
  const iStatus = wfmHIndex_(hmap, ['Status', 'Approval', 'Decision', 'Approved']);
  const callOffTypeSet = wfmGetCallOffTypeSet_(ss);
  const isCellLedgerShape = (iDate == null && iStatus == null && iType == null);

  const out = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const adjusterRaw = iAdjuster != null ? row[iAdjuster] : row[0];
    const adjuster = String(adjusterRaw || '').trim();
    if (!adjuster) continue;

    // Do not treat name-only seed rows as pending requests.
    const hasRequestData = row.slice(1).some(v => String(v == null ? '' : v).trim() !== '');
    if (!hasRequestData) continue;

    const key = normalizePersonKey_(adjuster);
    const adj = adjusterIndex[key] || {};
    const manager = String((iManager != null ? row[iManager] : '') || adj.manager || '').trim();
    const mgr = managerIndex[normalizePersonKey_(manager)] || {};

    if (isCellLedgerShape) {
      for (let c = 1; c < row.length; c++) {
        const raw = row[c];
        const parsed = wfmParseIncomingRequestCell_(raw);
        if (!parsed.length) continue;
        parsed.forEach(entry => {
          const state = wfmInterpretState_(entry.status);
          if (state !== 'pending') return;
          const split = wfmSplitTypeSubtype_(entry.type || 'PTO');
          const iso = wfmDateToISO_(entry.date);
          out.push({
            groupId: 'wfmworksheet:' + (r + 1) + ':' + (c + 1),
            sheetId: ss.getId(),
            rowIndex: r + 1,
            sourceShape: 'cell_ledger',
            sourceColIndex: c + 1,
            sourceRowIndex: r + 1,
            sourceEntryIndex: null,
            adjuster,
            bucket: String(adj.bucket || (iBucket != null ? row[iBucket] : '') || mgr.bucket || '').trim(),
            department: String((iDepartment != null ? row[iDepartment] : '') || adj.department || mgr.department || '').trim(),
            manager,
            scm: String((iScm != null ? row[iScm] : '') || mgr.scm || '').trim(),
            dateISO: iso,
            rawType: split.type,
            kind: normalizeKindServer_(split.type, split.subtype, callOffTypeSet),
            subtype: split.subtype,
            notes: String(raw || '').trim(),
            srDirectorName: String((iSrDirector != null ? row[iSrDirector] : '') || '').trim(),
          });
        });
      }
      continue;
    }

    const state = wfmInterpretState_(iStatus != null ? row[iStatus] : 'Pending');
    if (state !== 'pending') continue;

    const dateISO = wfmDateToISO_(iDate != null ? row[iDate] : '');
    const type = String((iType != null ? row[iType] : '') || 'PTO').trim();
    const subtype = String((iSubtype != null ? row[iSubtype] : '') || '').trim();

    out.push({
      groupId: 'wfmworksheet:' + (r + 1),
      sheetId: ss.getId(),
      rowIndex: r + 1,
      sourceShape: 'row_record',
      sourceColIndex: iStatus != null ? (iStatus + 1) : null,
      sourceRowIndex: r + 1,
      sourceEntryIndex: null,
      adjuster,
      bucket: String(adj.bucket || (iBucket != null ? row[iBucket] : '') || mgr.bucket || '').trim(),
      department: String((iDepartment != null ? row[iDepartment] : '') || adj.department || mgr.department || '').trim(),
      manager,
      scm: String((iScm != null ? row[iScm] : '') || mgr.scm || '').trim(),
      dateISO,
      rawType: type,
      kind: normalizeKindServer_(type, subtype, callOffTypeSet),
      subtype,
      notes: String((iNotes != null ? row[iNotes] : '') || '').trim(),
      srDirectorName: String((iSrDirector != null ? row[iSrDirector] : '') || '').trim(),
    });
  }

  return out;
}

function wfmParseIncomingRequestCellDetailed_(rawCell, defaultAdjuster) {
  if (typeof ptoParseIncomingRequestEntries_ === 'function') {
    return ptoParseIncomingRequestEntries_(rawCell, defaultAdjuster).map(function(entry) {
      return {
        entryIndex: Number(entry.entryIndex || 0),
        adjuster: String(entry.adjuster || defaultAdjuster || '').trim(),
        dateMdy: String(entry.dateMdy || '').trim(),
        type: String(entry.type || 'PTO').trim() || 'PTO',
        submittedMdy: String(entry.submittedMdy || '').trim(),
        status: String(entry.rawStatus || entry.status || '').trim(),
        srDirectorName: String(entry.srDirectorName || '').trim()
      };
    });
  }
  return [];
}

function wfmFormatIncomingRequestCellDetailed_(entries, adjuster) {
  const name = String(adjuster || '').trim();
  return (entries || []).map(e => {
    if (typeof ptoFormatIncomingRequestEntryForWrite_ === 'function') {
      return ptoFormatIncomingRequestEntryForWrite_(e, name);
    }
    const dateMdy = String(e.dateMdy || '').trim();
    const type = String(e.type || 'PTO').trim() || 'PTO';
    const submittedMdy = String(e.submittedMdy || '').trim();
    const status = String(e.status || '').trim();
    const srDirectorName = String(e.srDirectorName || '').trim();
    const srSuffix = (status.toLowerCase() === 'approved' && srDirectorName) ? ('.' + srDirectorName) : '';
    return `${name}.${dateMdy}.${type}.${submittedMdy}.${status}${srSuffix}`;
  }).join(' | ');
}

function wfmNormalizeApprovedIncomingType_(rawType) {
  let type = String(rawType || '').trim() || 'PTO';
  type = type.replace(/\s*-\s*Previously\s+waitlisted(?:\s*\([^)]*\))?\s*$/i, '').trim();
  return type || 'PTO';
}

function wfmReadPendingRowsFromIncoming_(ss, adjusterIndex, managerIndex) {
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet || reqSheet.getLastRow() < 1) return [];
  const values = wfmReadSheetValues_(ss, 'Incoming Requests');
  const callOffTypeSet = wfmGetCallOffTypeSet_(ss);
  const out = [];

  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;

    const adj = adjusterIndex[normalizePersonKey_(adjuster)] || {};
    const manager = String(adj.manager || '').trim();
    const mgr = managerIndex[normalizePersonKey_(manager)] || {};
    const bucket = String(adj.bucket || mgr.bucket || '').trim();
    const department = String(adj.department || mgr.department || '').trim();
    const scm = String(mgr.scm || '').trim();

    for (let c = 1; c < row.length; c++) {
      const rawCell = String(row[c] || '').trim();
      if (!rawCell || !rawCell.includes('.')) continue;
      const entries = wfmParseIncomingRequestCellDetailed_(rawCell, adjuster);
      entries.forEach(entry => {
        const state = wfmInterpretState_(entry.status);
        if (state !== 'pending') return;
        const split = wfmSplitTypeSubtype_(entry.type || 'PTO');
        if (wfmIsHolidayBidApprovalEntry_({
          rawType: split.type,
          subtype: split.subtype,
          kind: normalizeKindServer_(split.type, split.subtype, callOffTypeSet)
        })) return;
        const dateISO = wfmDateToISO_(entry.dateMdy);
        if (!dateISO) return;
        out.push({
          groupId: `incoming:${r + 1}:${c + 1}:${entry.entryIndex}`,
          sheetId: ss.getId(),
          rowIndex: `I:${r + 1}:${c + 1}:${entry.entryIndex}`,
          sourceShape: 'incoming_cell',
          sourceRowIndex: r + 1,
          sourceColIndex: c + 1,
          sourceEntryIndex: entry.entryIndex,
          adjuster: adjuster,
          bucket: bucket,
          department: department,
          manager: manager,
          scm: scm,
          dateISO: dateISO,
          rawType: split.type,
          kind: normalizeKindServer_(split.type, split.subtype, callOffTypeSet),
          subtype: split.subtype,
          notes: rawCell,
          srDirectorName: ''
        });
      });
    }
  }

  return wfmDeduplicatePendingApprovalRows_(out);
}

function wfmEnsureDecisionColumns_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  let hmap = wfmHeaderMap_(headers);
  let statusIdx = wfmHIndex_(hmap, ['Status', 'Approval', 'Decision', 'Approved']);
  if (statusIdx == null) {
    statusIdx = headers.length;
    sheet.getRange(1, statusIdx + 1).setValue('Status');
    headers.push('Status');
    hmap = wfmHeaderMap_(headers);
  }
  let reasonIdx = wfmHIndex_(hmap, ['Denial Reason', 'Reason', 'Decision Reason']);
  if (reasonIdx == null) {
    reasonIdx = headers.length;
    sheet.getRange(1, reasonIdx + 1).setValue('Denial Reason');
    headers.push('Denial Reason');
    hmap = wfmHeaderMap_(headers);
  }
  let srDirectorIdx = wfmHIndex_(hmap, ['Approving Sr Director', 'Sr Director Approver', 'Sr Director Approval', 'Senior Director Approval', 'Senior Director']);
  if (srDirectorIdx == null) {
    srDirectorIdx = headers.length;
    sheet.getRange(1, srDirectorIdx + 1).setValue('Approving Sr Director');
    headers.push('Approving Sr Director');
  }
  return { statusCol: statusIdx + 1, reasonCol: reasonIdx + 1, srDirectorCol: srDirectorIdx + 1 };
}

function wfmAutoDenyDuplicatePendingRows_(ss, pendingRows, approvalStats) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sh = workbook.getSheetByName(WFMX_PENDING_TAB_());
  if (!sh) return { updated: 0 };
  const rows = Array.isArray(pendingRows) ? pendingRows : [];
  if (!rows.length) return { updated: 0 };

  const keyed = Object.create(null);
  rows.forEach(rec => {
    if (!rec || rec.sourceShape !== 'row_record') return;
    const dateIso = String(rec.dateISO || '').trim();
    const adjusterKey = normalizePersonKey_(rec.adjuster);
    if (!adjusterKey || !dateIso) return;
    const key = adjusterKey + '|' + dateIso;
    if (!keyed[key]) keyed[key] = [];
    keyed[key].push(rec);
  });

  const denyRows = [];
  Object.keys(keyed).forEach(key => {
    const list = keyed[key].slice().sort((a, b) => Number(a.rowIndex || 0) - Number(b.rowIndex || 0));
    for (let i = 1; i < list.length; i++) {
      denyRows.push(list[i]);
    }
  });
  rows.forEach(rec => {
    if (!rec || rec.sourceShape !== 'row_record') return;
    const dateIso = String(rec.dateISO || '').trim();
    const adjusterKey = normalizePersonKey_(rec.adjuster);
    if (!adjusterKey || !dateIso) return;
    const key = adjusterKey + '|' + dateIso;
    const approvedCount = Number(((approvalStats && approvalStats.approvedAnyByAdjusterDate) || {})[key] || 0);
    if (approvedCount > 0) denyRows.push(rec);
  });
  if (!denyRows.length) return { updated: 0 };

  const cols = wfmEnsureDecisionColumns_(sh);
  const reasonText = 'Duplicate request for same day (auto-denied)';
  const deniedRowSet = new Set();
  denyRows.forEach(rec => {
    const rowNum = Number(rec && rec.rowIndex || 0);
    if (!rowNum || rowNum < 2 || deniedRowSet.has(rowNum)) return;
    deniedRowSet.add(rowNum);
    sh.getRange(rowNum, cols.statusCol).setValue('Denied');
    sh.getRange(rowNum, cols.reasonCol).setValue(reasonText);
  });
  if (!deniedRowSet.size) return { updated: 0 };
  SpreadsheetApp.flush();
  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmApplyDeniedUpdates_');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  else wfmInvalidateDataCaches_();
  return { updated: deniedRowSet.size };
}

function wfmSplitTypeSubtype_(rawType) {
  const text = String(rawType || '').trim();
  if (!text) return { type: 'PTO', subtype: '' };
  const parts = text.split(' - ');
  return {
    type: String(parts[0] || '').trim() || 'PTO',
    subtype: String(parts.slice(1).join(' - ') || '').trim()
  };
}

function getBucketCapacities() {
  wfmRequireRole_();
  const cache = CacheService.getScriptCache();
  const cacheKey = wfmCacheKey_('wfm_bucket_caps_current_v1');
  const hit = cache.get(cacheKey);
  if (hit) {
    try {
      return JSON.parse(hit);
    } catch (e) {
      // ignore cache parse failures
    }
  }

  let out = { __norm: {} };
  try {
    const ss = getConfiguredSpreadsheet_();
    let sh = null;
    for (let i = 0; i < WFMX_CAPACITY_TAB_CANDIDATES_().length; i++) {
      sh = ss.getSheetByName(WFMX_CAPACITY_TAB_CANDIDATES_()[i]);
      if (sh) break;
    }
    if (!sh || sh.getLastRow() < 2) return { __norm: {} };

    const values = wfmReadSheetValues_(ss, sh.getName());
    const headers = values[0].map(h => String(h || '').trim());
    const hmap = wfmHeaderMap_(headers);

    const iBucket = wfmHIndex_(hmap, ['Bucket', 'Team', 'Bucket/Team']);
    const iDefault = wfmHIndex_(hmap, ['DefaultDays', 'Default Days', 'Default', 'Default PTO', 'Default Cap', 'Default Capacity']);
    const iDate = wfmHIndex_(hmap, ['Date', 'For Date', 'Override Date', 'Date Override']);
    const iOverride = wfmHIndex_(hmap, ['Override', 'Daily Cap', 'Capacity', 'Cap', 'Override Value', 'OverrideValue']);
    const iWeekday = wfmHIndex_(hmap, ['Weekday', 'Day', 'Day of Week', 'DayOfWeek']);
    if (iBucket == null || iOverride == null) return { __norm: {} };

    const globalKey = '_GLOBAL';
    out[globalKey] = { default: null, dates: {}, weekdays: {} };

    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const rawBucket = String(row[iBucket] || '').trim();
      if (!rawBucket) continue;

      const isAll = rawBucket.toLowerCase() === 'all';
      const bucket = isAll ? globalKey : rawBucket;
      if (!out[bucket]) out[bucket] = { default: null, dates: {}, weekdays: {} };
      if (!isAll) out.__norm[normalizeBucketName_(bucket)] = out[bucket];

      if (iDefault != null) {
        const defVal = row[iDefault];
        if (defVal !== '' && defVal != null && !isNaN(Number(defVal))) {
          const num = Number(defVal);
          if (isAll) out[globalKey].default = num;
          else out[bucket].default = num;
        }
      }

      const ovStr = String(iOverride != null ? row[iOverride] : '').trim();
      const low = ovStr.toLowerCase();

      if (iDate != null) {
        const iso = wfmDateToISO_(row[iDate]);
        if (iso && ovStr) {
          const target = isAll ? out[globalKey].dates : out[bucket].dates;
          if (low === 'waitlist') target[iso] = 'Waitlist';
          else if (low === 'closed') target[iso] = 'Closed';
          else if (!isNaN(Number(ovStr))) target[iso] = Number(ovStr);
        }
      }

      if (iWeekday != null) {
        const day = String(row[iWeekday] || '').trim();
        if (!day || !ovStr) continue;
        const dayNorm = day.charAt(0).toUpperCase() + day.slice(1).toLowerCase();
        const valid = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
        if (valid.indexOf(dayNorm) < 0) continue;

        const target = isAll ? out[globalKey].weekdays : out[bucket].weekdays;
        if (low === 'waitlist') target[dayNorm] = 'Waitlist';
        else if (low === 'closed') target[dayNorm] = 'Closed';
        else if (!isNaN(Number(ovStr))) target[dayNorm] = Number(ovStr);
      }
    }

    if (Object.keys(out[globalKey].dates).length === 0 &&
        Object.keys(out[globalKey].weekdays).length === 0 &&
        typeof out[globalKey].default !== 'number') {
      delete out[globalKey];
    }
  } catch (e) {
    Logger.log('[getBucketCapacities] Error: ' + (e && e.message ? e.message : e));
    out = { __norm: {} };
  }

  try {
    cache.put(cacheKey, JSON.stringify(out), 300);
  } catch (e) {
    // ignore cache write failures
  }
  return out;
}

function capacityEval_(caps, bucket, iso) {
  if (!bucket) return { kind: 'no_config' };

  const bExact = caps && caps[bucket];
  const bNorm = caps && caps.__norm && caps.__norm[normalizeBucketName_(bucket)];
  const b = bExact || bNorm;
  const g = caps && caps['_GLOBAL'];
  const hasOwn = (obj, k) => obj && Object.prototype.hasOwnProperty.call(obj, k);

  let dateVal = null;
  if (iso) {
    if (b && hasOwn(b.dates, iso)) dateVal = b.dates[iso];
    else if (g && hasOwn(g.dates, iso)) dateVal = g.dates[iso];
  }

  if (dateVal != null) {
    if (typeof dateVal === 'string') {
      const low = dateVal.toLowerCase();
      if (low === 'closed') return { kind: 'no_date_capacity' };
      if (low === 'waitlist') return { kind: 'waitlist' };
    } else if (typeof dateVal === 'number') {
      if (dateVal <= 0) return { kind: 'no_date_capacity' };
      return { kind: 'numeric', value: dateVal };
    }
  }

  if (iso) {
    try {
      const d = new Date(iso);
      const idx = d.getUTCDay();
      const names = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
      const dow = names[idx];
      let dayVal = null;
      if (b && b.weekdays && hasOwn(b.weekdays, dow)) dayVal = b.weekdays[dow];
      else if (g && g.weekdays && hasOwn(g.weekdays, dow)) dayVal = g.weekdays[dow];

      if (dayVal != null) {
        if (typeof dayVal === 'string') {
          const low = dayVal.toLowerCase();
          if (low === 'closed') return { kind: 'no_date_capacity' };
          if (low === 'waitlist') return { kind: 'waitlist' };
        } else if (typeof dayVal === 'number') {
          if (dayVal <= 0) return { kind: 'no_date_capacity' };
          return { kind: 'numeric', value: dayVal };
        }
      }
    } catch (e) {
      // ignore parse issues
    }
  }

  if (b && typeof b.default === 'number') {
    if (b.default <= 0) return { kind: 'no_date_capacity' };
    return { kind: 'numeric', value: b.default };
  }
  if (g && typeof g.default === 'number') {
    if (g.default <= 0) return { kind: 'no_date_capacity' };
    return { kind: 'numeric', value: g.default };
  }
  return { kind: 'no_config' };
}

function getRoster() { return getAdjusterRoster(); }

function getAdjusterRoster() {
  ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const ss = getConfiguredSpreadsheet_();
  wfmEnsureAdjusterBucketOverrideColumn_(ss.getSheetByName(WFMX_ADJUSTERS_TAB_()));
  wfmEnsureAdjusterFinalWrittenWarningHeader_(ss.getSheetByName(WFMX_ADJUSTERS_TAB_()));
  const out = wfmGetSheetRoster_(WFMX_ADJUSTERS_TAB_(), ['Final Written'].concat(wfmFinalWrittenWarningHeaderAliases_()));
  out.selectOptionsByField = out.selectOptionsByField || {};
  out.selectOptionsByField['Bucket Override'] = wfmGetBucketOptionList_(ss);
  return out;
}

function getManagerRoster() {
  ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  return wfmGetSheetRoster_(WFMX_MANAGERS_TAB_(), ['Holiday Bid Admin']);
}

function upsertRosterRow(obj) { return upsertAdjusterRosterRow(obj); }

function upsertAdjusterRosterRow(obj, options) {
  ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const ss = getConfiguredSpreadsheet_();
  wfmEnsureAdjusterBucketOverrideColumn_(ss.getSheetByName(WFMX_ADJUSTERS_TAB_()));
  wfmEnsureAdjusterFinalWrittenWarningHeader_(ss.getSheetByName(WFMX_ADJUSTERS_TAB_()));
  const out = wfmUpsertSheetRosterRow_(WFMX_ADJUSTERS_TAB_(), obj, ['Final Written'].concat(wfmFinalWrittenWarningHeaderAliases_()));
  return ptoBuildWriteResponse_(out, options || obj);
}

function upsertManagerRosterRow(obj, options) {
  ptoRequireRole_(['MANAGER', 'WFM', 'ADMIN']);
  const out = wfmUpsertSheetRosterRow_(WFMX_MANAGERS_TAB_(), obj, ['Holiday Bid Admin']);
  if (out && out.ok && typeof managerOffboardPromotedAdjuster_ === 'function') {
    try {
      const promoted = managerOffboardPromotedAdjuster_(getConfiguredSpreadsheet_(), obj || {});
      out.promotedAdjusterOffboarding = promoted;
      if (promoted && (promoted.inactivatedCount || promoted.cancelledCount)) {
        out.invalidateKeys = Array.from(new Set([].concat(out.invalidateKeys || [], ['adjusters', 'incoming_requests', 'roster_adjusters', 'roster_managers', 'manager_data', 'wfm_calendar'])));
      }
    } catch (e) {
      Logger.log('[upsertManagerRosterRow] promoted adjuster offboarding failed: ' + (e && e.message ? e.message : e));
    }
  }
  return ptoBuildWriteResponse_(out, options || obj);
}

function deleteAdjusterRosterRow(rosterId, options) {
  const out = wfmDeleteSheetRosterRow_(WFMX_ADJUSTERS_TAB_(), rosterId);
  return ptoBuildWriteResponse_(out, options || { rosterId: rosterId });
}

function deleteManagerRosterRow(rosterId, options) {
  const out = wfmDeleteSheetRosterRow_(WFMX_MANAGERS_TAB_(), rosterId);
  return ptoBuildWriteResponse_(out, options || { rosterId: rosterId });
}

function wfmRosterIdHeaderName_(headers) {
  const list = Array.isArray(headers) ? headers : [];
  for (let i = 0; i < list.length; i++) {
    const h = String(list[i] || '').trim().toLowerCase();
    if (h === 'roster id' || h === 'id') return String(list[i] || '').trim();
  }
  return '';
}

function wfmEnsureRosterIdColumn_(sheet) {
  const sh = sheet;
  if (!sh) return { idHeader: 'Roster ID', idCol: -1 };
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  let idHeader = wfmRosterIdHeaderName_(headers);
  let idCol = idHeader ? headers.indexOf(idHeader) : -1;
  if (idCol < 0) {
    idHeader = 'Roster ID';
    sh.getRange(1, lastCol + 1).setValue(idHeader);
    idCol = lastCol;
  }
  const rowCount = Math.max(sh.getLastRow() - 1, 0);
  if (rowCount <= 0) return { idHeader: idHeader, idCol: idCol };
  const width = Math.max(sh.getLastColumn(), idCol + 1);
  const values = sh.getRange(2, 1, rowCount, width).getValues();
  const seen = new Set();
  let changed = false;
  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const hasData = row.some((cell, idx) => idx !== idCol && String(cell || '').trim() !== '');
    let id = String((row[idCol] == null ? '' : row[idCol]) || '').trim();
    if (!hasData) {
      if (id) {
        row[idCol] = '';
        changed = true;
      }
      continue;
    }
    if (!id || seen.has(id)) {
      id = Utilities.getUuid();
      row[idCol] = id;
      changed = true;
    }
    seen.add(id);
  }
  if (changed) sh.getRange(2, 1, rowCount, width).setValues(values);
  return { idHeader: idHeader, idCol: idCol };
}

function wfmGetSheetRoster_(sheetName, checkboxHeaders) {
  try {
    const key = wfmRosterCacheKey_(sheetName);
    const hit = wfmCacheGetJson_(key);
    if (hit && Array.isArray(hit.headers) && Array.isArray(hit.rows)) return hit;

    const ss = getConfiguredSpreadsheet_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { headers: [], rows: [], rowIndices: [], checkboxFields: [] };
    const idInfo = wfmEnsureRosterIdColumn_(sh);

    const values = wfmReadSheetValues_(ss, sheetName);
    if (!values || values.length < 1) return { headers: [], rows: [], rowIndices: [], checkboxFields: [] };

    const headers = (values[0] || []).map(h => String(h || '').trim());
    const displayHeaders = headers.map(header => wfmRosterDisplayHeaderName_(sheetName, header));
    const rows = [];
    const rowIndices = [];
    const checkboxNorm = new Set((checkboxHeaders || []).map(wfmNormKey_));
    const isAdjusterRoster = String(sheetName || '').trim() === WFMX_ADJUSTERS_TAB_();
    const hmap = wfmHeaderMap_(headers);
    let managerIndex = null;
    let iManager = null;
    let iBucket = null;
    let iBucketOverride = null;
    if (isAdjusterRoster) {
      managerIndex = wfmBuildManagerIndex_(ss);
      iManager = wfmHIndex_(hmap, ['Manager']);
      iBucket = wfmHIndex_(hmap, ['Bucket', 'Team', 'Bucket/Team']);
      iBucketOverride = wfmHIndex_(hmap, wfmAdjusterBucketOverrideHeaders_());
    }

    for (let r = 1; r < values.length; r++) {
      const rowObj = {};
      for (let c = 0; c < headers.length; c++) {
        const h = headers[c];
        const displayHeader = displayHeaders[c];
        if (checkboxNorm.has(wfmNormKey_(h)) || checkboxNorm.has(wfmNormKey_(displayHeader))) rowObj[displayHeader] = wfmToBoolean_(values[r][c]);
        else rowObj[displayHeader] = wfmStringifyCell_(values[r][c]);
      }
      if (idInfo && idInfo.idCol >= 0 && headers[idInfo.idCol]) {
        const key = displayHeaders[idInfo.idCol] || headers[idInfo.idCol];
        rowObj[key] = wfmStringifyCell_(values[r][idInfo.idCol]);
      }
      if (isAdjusterRoster) {
        const managerName = String((iManager != null ? values[r][iManager] : rowObj['Manager']) || '').trim();
        const managerBucket = String((((managerIndex || {})[normalizePersonKey_(managerName)] || {}).bucket) || '').trim();
        const storedOverride = wfmReadStoredAdjusterBucketOverride_(values[r], hmap);
        const effectiveBucket = wfmResolveAdjusterBucketFromRow_(values[r], hmap, managerBucket);
        if (effectiveBucket) {
          const bucketHeader = (iBucket != null && displayHeaders[iBucket]) ? displayHeaders[iBucket] : 'Bucket';
          if (!String(rowObj[bucketHeader] || '').trim()) rowObj[bucketHeader] = effectiveBucket;
          if (storedOverride && iBucketOverride != null && headers[iBucketOverride]) {
            const overrideHeader = displayHeaders[iBucketOverride] || headers[iBucketOverride];
            if (!String(rowObj[overrideHeader] || '').trim()) rowObj[overrideHeader] = storedOverride;
          }
        }
      }
      rows.push(rowObj);
      rowIndices.push(r + 1);
    }

    const response = {
      headers: displayHeaders,
      rows: rows,
      rowIndices: rowIndices,
      checkboxFields: wfmDisplayCheckboxHeaders_(sheetName, checkboxHeaders || [])
    };
    wfmCachePutJson_(key, response, 120);
    return response;
  } catch (e) {
    Logger.log('[wfmGetSheetRoster_] Error: ' + (e && e.message ? e.message : e));
    return { headers: [], rows: [], rowIndices: [], checkboxFields: [] };
  }
}

function wfmUpsertSheetRosterRow_(sheetName, obj, checkboxHeaders) {
  try {
    const ss = getConfiguredSpreadsheet_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: sheetName + ' tab not found' };
    const idInfo = wfmEnsureRosterIdColumn_(sh);

    const values = wfmReadSheetValues_(ss, sheetName);
    if (!values || values.length < 1) return { ok: false, message: sheetName + ' tab is empty' };

    const headers = (values[0] || []).map(h => String(h || '').trim());
    const hmap = wfmHeaderMap_(headers);
    const checkboxNorm = new Set((checkboxHeaders || []).map(wfmNormKey_));
    const normalizedObj = wfmNormalizeRosterInputObject_(sheetName, obj, headers);

    const iEmail = wfmHIndex_(hmap, ['Work email', 'Work Email', 'Email']);
    const iName = wfmHIndex_(hmap, ['Adjuster', 'Manager Name', 'Employee', 'Name']);
    const iRosterId = idInfo && idInfo.idCol >= 0 ? idInfo.idCol : wfmHIndex_(hmap, ['Roster ID', 'ID']);

    const incomingEmail = String(normalizedObj['Work email'] || normalizedObj['Work Email'] || normalizedObj['Email'] || '').trim().toLowerCase();
    const incomingName = String(normalizedObj['Adjuster'] || normalizedObj['Manager Name'] || normalizedObj['Employee'] || normalizedObj['Name'] || '').trim();
    const incomingRosterId = String(normalizedObj['Roster ID'] || normalizedObj['ID'] || '').trim();

    let targetRow = -1;
    if (iRosterId != null && incomingRosterId) {
      for (let r = 1; r < values.length; r++) {
        const rowId = String(values[r][iRosterId] || '').trim();
        if (rowId && rowId === incomingRosterId) { targetRow = r + 1; break; }
      }
    }
    if (targetRow < 0 && iEmail != null && incomingEmail) {
      for (let r = 1; r < values.length; r++) {
        const rowEmail = String(values[r][iEmail] || '').trim().toLowerCase();
        if (rowEmail && rowEmail === incomingEmail) { targetRow = r + 1; break; }
      }
    }
    if (targetRow < 0 && iName != null && incomingName) {
      for (let r = 1; r < values.length; r++) {
        const rowName = String(values[r][iName] || '').trim();
        if (rowName && rowName === incomingName) { targetRow = r + 1; break; }
      }
    }

    if (targetRow > 0) {
      const rowData = sh.getRange(targetRow, 1, 1, headers.length).getValues()[0] || new Array(headers.length).fill('');
      Object.keys(normalizedObj || {}).forEach(k => {
        const c = wfmHIndex_(hmap, [k]);
        if (c == null) return;
        const v = checkboxNorm.has(wfmNormKey_(k)) ? wfmToBoolean_(normalizedObj[k]) : normalizedObj[k];
        rowData[c] = v;
      });
      if (iRosterId != null) {
        if (!String(rowData[iRosterId] || '').trim()) rowData[iRosterId] = incomingRosterId || Utilities.getUuid();
      }
      sh.getRange(targetRow, 1, 1, headers.length).setValues([rowData]);
      if (sheetName === WFMX_ADJUSTERS_TAB_() && typeof ptoSyncIncomingRequestsNames_ === 'function') {
        try { ptoSyncIncomingRequestsNames_(ss, { skipInvalidate: true }); } catch (_) {}
      }
      if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmUpsertAdjusterRow_');
      else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
      else wfmInvalidateDataCaches_();
      return { ok: true, created: false, invalidateKeys: ['adjusters', 'incoming_requests', 'roster_adjusters', 'roster_managers'] };
    }

    const newRow = new Array(headers.length).fill('');
    Object.keys(normalizedObj || {}).forEach(k => {
      const c = wfmHIndex_(hmap, [k]);
      if (c == null) return;
      newRow[c] = checkboxNorm.has(wfmNormKey_(k)) ? wfmToBoolean_(normalizedObj[k]) : normalizedObj[k];
    });
    if (iRosterId != null) newRow[iRosterId] = incomingRosterId || Utilities.getUuid();
    // New roster entries default column G to FALSE for checkbox/admin flags.
    if (newRow.length >= 7) newRow[6] = false;
    sh.appendRow(newRow);
    if (sheetName === WFMX_ADJUSTERS_TAB_() && typeof ptoSyncIncomingRequestsNames_ === 'function') {
      try { ptoSyncIncomingRequestsNames_(ss, { skipInvalidate: true }); } catch (_) {}
    }
    if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmCreateAdjuster_');
    else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    else wfmInvalidateDataCaches_();
    return {
      ok: true,
      created: true,
      id: iRosterId != null ? String(newRow[iRosterId] || '') : '',
      invalidateKeys: ['adjusters', 'incoming_requests', 'roster_adjusters', 'roster_managers']
    };
  } catch (e) {
    Logger.log('[wfmUpsertSheetRosterRow_] Error: ' + (e && e.message ? e.message : e));
    return { ok: false, message: e && e.message ? e.message : String(e) };
  }
}

function wfmDeleteSheetRosterRow_(sheetName, rosterId) {
  wfmRequireRole_();
  const targetId = String(rosterId || '').trim();
  if (!targetId) return { ok: false, message: 'Roster ID is required.' };
  try {
    const ss = getConfiguredSpreadsheet_();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return { ok: false, message: sheetName + ' tab not found.' };
    const idInfo = wfmEnsureRosterIdColumn_(sh);
    const idCol = idInfo && Number.isFinite(idInfo.idCol) ? Number(idInfo.idCol) : -1;
    if (idCol < 0) return { ok: false, message: 'Roster ID column not found.' };
    const lastRow = Math.max(sh.getLastRow(), 1);
    if (lastRow < 2) return { ok: false, message: 'Roster has no rows.' };
    const ids = sh.getRange(2, idCol + 1, lastRow - 1, 1).getValues();
    let hitRow = -1;
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || '').trim() === targetId) {
        hitRow = i + 2;
        break;
      }
    }
    if (hitRow < 0) return { ok: false, message: 'Roster row not found for the provided ID.' };
    sh.deleteRow(hitRow);
    if (sheetName === WFMX_ADJUSTERS_TAB_() && typeof ptoSyncIncomingRequestsNames_ === 'function') {
      try { ptoSyncIncomingRequestsNames_(ss, { skipInvalidate: true }); } catch (_) {}
    }
    ptoWriteAuditEvent_({
      action: 'roster_row_deleted',
      targetAdjuster: '',
      targetDate: '',
      requestType: sheetName,
      source: 'wfm.wfmDeleteSheetRosterRow_',
      context: { rosterId: targetId, sheetName: sheetName, rowNum: hitRow }
    });
    if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmDeleteRosterRow_');
    else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    else wfmInvalidateDataCaches_();
    return { ok: true, deleted: true, invalidateKeys: ['adjusters', 'incoming_requests', 'roster_adjusters', 'roster_managers'] };
  } catch (e) {
    Logger.log('[wfmDeleteSheetRosterRow_] Error: ' + (e && e.message ? e.message : e));
    return { ok: false, message: e && e.message ? e.message : String(e) };
  }
}

function wfmCallOffTokens_(callOffTypeSet) {
  const seen = Object.create(null);
  const out = [];
  const pushToken = function(token) {
    const clean = String(token || '').trim().toLowerCase();
    if (!clean || seen[clean]) return;
    seen[clean] = true;
    out.push(clean);
  };
  pushToken('call off');
  pushToken('calloff');
  Array.from(callOffTypeSet || []).forEach(pushToken);
  return out;
}

function wfmCellLikelyContainsCallOff_(rawCell, tokens) {
  const raw = String(rawCell || '');
  if (!raw || raw.indexOf('.') < 0) return false;
  const lower = raw.toLowerCase();
  const normalized = normalizeCallOffTypeToken_(raw);
  for (let i = 0; i < (tokens || []).length; i++) {
    const token = String(tokens[i] || '').trim();
    if (!token) continue;
    if (lower.indexOf(token) >= 0) return true;
    if (normalized.indexOf(token) >= 0) return true;
  }
  return false;
}

function wfmBuildCallOffRows_(ss, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const opts = (options && typeof options === 'object') ? options : {};
  const maxRows = Math.max(0, Number(opts.maxRows || 0));
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet || reqSheet.getLastRow() < 1) {
    return { headers: [], rows: [], rowIndices: [], metaByRow: [], overrideColIndex: -1, options: [] };
  }

  const callOffTypes = wfmGetCallOffSubtypeOptions_();
  const callOffTypeSet = wfmGetCallOffTypeSet_(workbook);
  const adjusterIndex = wfmBuildAdjusterIndex_(workbook);
  const managerIndex = wfmBuildManagerIndex_(workbook);
  const callOffTokens = wfmCallOffTokens_(callOffTypeSet);
  const values = wfmReadSheetValues_(workbook, 'Incoming Requests');

  const rows = [];
  const rowIndices = [];
  const metaByRow = [];
  const departmentOptions = Array.from(new Set(
    Object.keys(adjusterIndex || {}).map(k => String(((adjusterIndex[k] || {}).department) || '').trim()).filter(Boolean)
      .concat(Object.keys(managerIndex || {}).map(k => String(((managerIndex[k] || {}).department) || '').trim()).filter(Boolean))
  )).sort((a, b) => a.localeCompare(b));
  let truncated = false;

  for (let r = 0; r < values.length; r++) {
    if (maxRows > 0 && rows.length >= maxRows) {
      truncated = true;
      break;
    }
    const row = values[r] || [];
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;
    const adj = (adjusterIndex && adjusterIndex[normalizePersonKey_(adjuster)]) || {};
    const manager = String(adj.manager || '').trim();
    const mgr = (managerIndex && managerIndex[normalizePersonKey_(manager)]) || {};

    for (let c = 1; c < row.length; c++) {
      if (maxRows > 0 && rows.length >= maxRows) {
        truncated = true;
        break;
      }
      const rawCell = String(row[c] || '');
      if (!wfmCellLikelyContainsCallOff_(rawCell, callOffTokens)) continue;
      const parsed = wfmParseIncomingRequestCellDetailed_(rawCell, adjuster);
      if (!parsed.length) continue;
      for (let i = 0; i < parsed.length; i++) {
        if (maxRows > 0 && rows.length >= maxRows) {
          truncated = true;
          break;
        }
        const entry = parsed[i] || {};
        const normalizedKind = normalizeKindServer_(entry.type || 'PTO', '', callOffTypeSet);
        if (normalizedKind !== 'Call Offs') continue;
        rows.push([
          adjuster,
          String(entry.dateMdy || ''),
          String(entry.type || ''),
          String(entry.status || '')
        ]);
        metaByRow.push({
          department: String(adj.department || mgr.department || ''),
          bucket: String(adj.bucket || mgr.bucket || ''),
          scm: String(mgr.scm || ''),
          manager: manager
        });
        rowIndices.push(String(r + 1) + ':' + String(c + 1) + ':' + String(Number(entry.entryIndex || i)));
      }
    }
  }

  return {
    headers: ['Adjuster', 'Date', 'Call Off Type', 'Status'],
    rows: rows,
    rowIndices: rowIndices,
    metaByRow: metaByRow,
    overrideColIndex: 2,
    departmentOptions: departmentOptions,
    options: callOffTypes,
    partial: truncated
  };
}

function wfmSliceCallOffResponse_(response, page, pageSize) {
  const base = (response && typeof response === 'object') ? response : {};
  const rows = Array.isArray(base.rows) ? base.rows : [];
  if (pageSize <= 0) return base;
  const start = (page - 1) * pageSize;
  const end = start + pageSize;
  return Object.assign({}, base, {
    rows: rows.slice(start, end),
    rowIndices: (base.rowIndices || []).slice(start, end),
    metaByRow: (base.metaByRow || []).slice(start, end),
    total: rows.length,
    page: page,
    pageSize: pageSize
  });
}

function getCallOffsDataFast() {
  const t0 = wfmPerfNow_();
  wfmRequireRole_();
  try {
    const hit = wfmCacheGetJson_(WFMX_CACHE_KEY_CALLOFFS_FAST_());
    if (hit && Array.isArray(hit.headers) && Array.isArray(hit.rows)) {
      if (!hit.meta) hit.meta = wfmBuildMeta_(true);
      wfmPerfLog_('wfm.getCallOffsDataFast', {
        cached: true,
        total: hit.rows.length,
        returned: hit.rows.length,
        tookMs: wfmPerfNow_() - t0
      });
      return hit;
    }
    const ss = getConfiguredSpreadsheet_();
    const response = wfmBuildCallOffRows_(ss, { maxRows: 250 });
    response.meta = wfmBuildMeta_(true, ss);
    wfmCachePutJson_(WFMX_CACHE_KEY_CALLOFFS_FAST_(), response, 45);
    wfmPerfLog_('wfm.getCallOffsDataFast', {
      cached: false,
      total: Array.isArray(response.rows) ? response.rows.length : 0,
      returned: Array.isArray(response.rows) ? response.rows.length : 0,
      tookMs: wfmPerfNow_() - t0
    });
    return response;
  } catch (e) {
    Logger.log('[getCallOffsDataFast] Error: ' + (e && e.message ? e.message : e));
    return { headers: [], rows: [], rowIndices: [], overrideColIndex: -1, options: [] };
  }
}

function getCallOffsData(params) {
  const t0 = wfmPerfNow_();
  wfmRequireRole_();
  try {
    const p = (params && typeof params === 'object') ? params : {};
    const pageSize = Math.max(0, Math.min(500, Number(p.pageSize || 0) || 0));
    const page = Math.max(1, Number(p.page || 1));
    const hit = wfmCacheGetJson_(WFMX_CACHE_KEY_CALLOFFS_());
    if (hit && Array.isArray(hit.headers) && Array.isArray(hit.rows)) {
      if (!hit.meta) hit.meta = wfmBuildMeta_(false);
      const slicedHit = wfmSliceCallOffResponse_(hit, page, pageSize);
      const returnedCount = Array.isArray(slicedHit.rows) ? slicedHit.rows.length : 0;
      const totalCount = pageSize > 0 ? Number(slicedHit.total || 0) : returnedCount;
      wfmPerfLog_('wfm.getCallOffsData', {
        cached: true,
        total: totalCount,
        returned: returnedCount,
        tookMs: wfmPerfNow_() - t0
      });
      return slicedHit;
    }

    const ss = getConfiguredSpreadsheet_();
    const response = wfmBuildCallOffRows_(ss, {});
    response.meta = wfmBuildMeta_(false, ss);
    wfmCachePutJson_(WFMX_CACHE_KEY_CALLOFFS_(), response, 60);
    const sliced = wfmSliceCallOffResponse_(response, page, pageSize);
    const returnedCount = Array.isArray(sliced.rows) ? sliced.rows.length : 0;
    const totalCount = pageSize > 0 ? Number(sliced.total || 0) : returnedCount;
    wfmPerfLog_('wfm.getCallOffsData', {
      cached: false,
      total: totalCount,
      returned: returnedCount,
      tookMs: wfmPerfNow_() - t0
    });
    return sliced;
  } catch (e) {
    Logger.log('[getCallOffsData] Error: ' + (e && e.message ? e.message : e));
    return { headers: [], rows: [], rowIndices: [], overrideColIndex: -1, options: [] };
  }
}

function updateCallOffsOverride(rowIndex, newValue, options) {
  wfmRequireRole_();
  const clientTxnId = ptoExtractClientTxnId_(options, '');
  try {
    const parts = String(rowIndex || '').split(':');
    if (parts.length !== 3) return ptoBuildWriteResponse_({ ok: false, message: 'Invalid call-off reference.' }, { clientTxnId: clientTxnId });
    const rowNum = Number(parts[0]);
    const colNum = Number(parts[1]);
    const entryIndex = Number(parts[2]);
    if (!rowNum || !colNum || isNaN(entryIndex) || rowNum < 1 || colNum < 2) {
      return ptoBuildWriteResponse_({ ok: false, message: 'Invalid call-off location.' }, { clientTxnId: clientTxnId });
    }

    const ss = getConfiguredSpreadsheet_();
    const reqSheet = ss.getSheetByName('Incoming Requests');
    if (!reqSheet) return ptoBuildWriteResponse_({ ok: false, message: 'Incoming Requests sheet not found.' }, { clientTxnId: clientTxnId });

    const adjuster = String(reqSheet.getRange(rowNum, 1).getValue() || '').trim();
    const raw = String(reqSheet.getRange(rowNum, colNum).getValue() || '');
    if (!raw || !adjuster) return ptoBuildWriteResponse_({ ok: false, message: 'Call-off entry not found.' }, { clientTxnId: clientTxnId });
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowNum, adjuster);
    }
    if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(raw, adjuster, wfmParseIncomingRequestCellDetailed_);
    }

    const beforeEntries = wfmParseIncomingRequestCellDetailed_(raw, adjuster);
    const beforeEntry = beforeEntries[entryIndex] || {};
    const replaced = wfmReplaceCallOffTypeInCell_(adjuster, raw, entryIndex, String(newValue || '').trim());
    if (!replaced.ok) return ptoBuildWriteResponse_({ ok: false, message: replaced.message }, { clientTxnId: clientTxnId });
    if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(replaced.value, adjuster, wfmParseIncomingRequestCellDetailed_);
    }
    reqSheet.getRange(rowNum, colNum).setValue(replaced.value);
    const afterEntries = wfmParseIncomingRequestCellDetailed_(replaced.value, adjuster);
    const afterEntry = afterEntries[entryIndex] || {};
    ptoWriteAuditEvent_({
      action: 'calloff_override_updated',
      targetAdjuster: adjuster,
      targetDate: String(afterEntry.dateMdy || beforeEntry.dateMdy || ''),
      requestType: String(afterEntry.type || beforeEntry.type || ''),
      fromStatus: String(beforeEntry.type || ''),
      toStatus: String(afterEntry.type || ''),
      source: 'wfm.updateCallOffsOverride',
      context: { rowNum: rowNum, colNum: colNum, entryIndex: entryIndex }
    });
    if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmUpdateCallOffOverride_');
    else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    else wfmInvalidateDataCaches_();
    return ptoBuildWriteResponse_({
      ok: true,
      delta: {
        action: 'calloff_override_updated',
        rowIndex: String(rowIndex || ''),
        newValue: String(newValue || '').trim()
      },
      invalidateKeys: ['incoming_requests', 'calloffs']
    }, { clientTxnId: clientTxnId });
  } catch (e) {
    Logger.log('[updateCallOffsOverride] Error: ' + (e && e.message ? e.message : e));
    return ptoBuildWriteResponse_({ ok: false, message: e && e.message ? e.message : String(e) }, { clientTxnId: clientTxnId });
  }
}

function wfmGetCallOffSubtypeOptions_() {
  const out = [];
  try {
    const ss = getConfiguredSpreadsheet_();
    const values = wfmReadSheetValues_(ss, 'Call Off Types');
    if (!values || !values.length) return out;
    for (let r = 0; r < values.length; r++) {
      for (let c = 0; c < values[r].length; c++) {
        const v = String(values[r][c] || '').trim();
        if (!v || v.toLowerCase() === 'deleted') continue;
        const low = v.toLowerCase();
        if (low === 'reason' || low === 'type' || low === 'call off type' || low === 'call off types') continue;
        if (!out.includes(v)) out.push(v);
      }
    }
  } catch (e) {
    Logger.log('[wfmGetCallOffSubtypeOptions_] Error: ' + (e && e.message ? e.message : e));
  }
  return out;
}

function wfmExtractCallOffEntriesFromCell_(adjuster, rawCell, rowNum, colNum, callOffTypeSet) {
  const out = [];
  const raw = String(rawCell || '');
  const escapedName = String(adjuster || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const hasPrefix = new RegExp('^' + escapedName + '\\.').test(raw);
  const payload = hasPrefix ? raw.replace(new RegExp('^' + escapedName + '\\.'), '') : raw;

  const re = /(\d{1,2}\/\d{1,2}\/\d{4})\.([^.]*)\.(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)(?:\.([^|]*))?/gi;
  let m;
  let idx = 0;
  while ((m = re.exec(payload)) !== null) {
    const type = String(m[2] || '').trim();
    const normType = normalizeCallOffTypeToken_(type);
    const isCallOff = /\bcall\s*off\b/i.test(type) || Array.from(callOffTypeSet || []).some(t => t && normType.includes(t));
    if (isCallOff) {
      out.push({
        key: rowNum + ':' + colNum + ':' + idx,
        adjuster: adjuster,
        date: m[1],
        type: type,
        status: m[4]
      });
    }
    idx++;
  }
  return out;
}

function wfmReplaceCallOffTypeInCell_(adjuster, rawCell, entryIndex, newType) {
  const raw = String(rawCell || '');
  if (!raw.includes('.')) return { ok: false, message: 'Malformed request cell.' };
  const escapedName = String(adjuster || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const prefixRegex = new RegExp('^' + escapedName + '\\.');
  const hasPrefix = prefixRegex.test(raw);
  const payload = hasPrefix ? raw.replace(prefixRegex, '') : raw;

  let idx = 0;
  let replaced = false;
  const re = /(\d{1,2}\/\d{1,2}\/\d{4})\.([^.]*)\.(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)(?:\.([^|]*))?/gi;
  const newPayload = payload.replace(re, function(_, reqDate, oldType, submittedDate, status, srDirectorRaw) {
    const srSuffix = String(srDirectorRaw || '').trim() ? ('.' + String(srDirectorRaw || '').trim()) : '';
    const out = (idx === entryIndex)
      ? (reqDate + '.' + newType + '.' + submittedDate + '.' + status + srSuffix)
      : (reqDate + '.' + oldType + '.' + submittedDate + '.' + status + srSuffix);
    if (idx === entryIndex) replaced = true;
    idx++;
    return out;
  });

  if (!replaced) return { ok: false, message: 'Call-off entry index not found.' };
  return { ok: true, value: hasPrefix ? (adjuster + '.' + newPayload) : newPayload };
}

function setPTODecision(sheetId, rowIndex, decision, reason, srDirectorName, pendingMeta, options) {
  wfmRequireRole_();
  const opts = (options && typeof options === 'object') ? options : {};
  const clientTxnId = ptoExtractClientTxnId_(opts, '');
  const skipLock = !!opts.skipLock;
  const skipFlush = opts.skipFlush !== false;
  const skipInvalidate = !!opts.skipInvalidate;
  const lockWaitMs = Math.max(0, Math.min(30000, Number(opts.lockWaitMs || 5000)));
  const allowUnlockedOnLockTimeout = opts.allowUnlockedOnLockTimeout !== false;
  const lock = skipLock
    ? null
    : ((typeof ptoGetIncomingRequestWriteLock_ === 'function')
        ? ptoGetIncomingRequestWriteLock_()
        : LockService.getScriptLock());
  let lockAcquired = false;
  try {
    if (lock) {
      if (typeof lock.tryLock === 'function') {
        lockAcquired = lock.tryLock(lockWaitMs);
      } else {
        lock.waitLock(lockWaitMs || 1);
        lockAcquired = true;
      }
      if (!lockAcquired && !allowUnlockedOnLockTimeout) {
        return ptoBuildWriteResponse_({ ok: false, message: 'Another update is in progress. Please retry.' }, { clientTxnId: clientTxnId });
      }
    }

    const ss = getConfiguredSpreadsheet_();
    const actorEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
    const actorName = ptoResolveManagerStatusActorName_(ss, actorEmail);
    const sh = ss.getSheetByName(WFMX_PENDING_TAB_());
    const hasWorksheet = !!sh;

    let iAdjuster = null;
    let iDate = null;
    let iType = null;
    let iSubtype = null;
    let iNotes = null;
    let cols = null;
    let rowValues = [];
    let worksheetUpdated = false;
    let worksheetContextReady = false;
    const rowNum = parseInt(rowIndex, 10);
    if (hasWorksheet) {
      const lastCol = Math.max(sh.getLastColumn(), 1);
      const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
      const hmap = wfmHeaderMap_(headers);
      iAdjuster = wfmHIndex_(hmap, ['Adjuster', 'Employee', 'Name']);
      iDate = wfmHIndex_(hmap, ['Date', 'PTO Date', 'Start Date', 'Day']);
      iType = wfmHIndex_(hmap, ['Type', 'PTO Type', 'Category']);
      iSubtype = wfmHIndex_(hmap, ['Subtype', 'Reason', 'Subcategory']);
      iNotes = wfmHIndex_(hmap, ['Notes', 'Comment']);
      cols = wfmEnsureDecisionColumns_(sh);
      if (rowNum && rowNum >= 2 && rowNum <= sh.getLastRow()) {
        rowValues = sh.getRange(rowNum, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0] || [];
        worksheetContextReady = true;
      }
    }
    const normalizedDecision = String(decision || '').trim().toLowerCase();
    const srName = String(srDirectorName || '').trim();
    const meta = (pendingMeta && typeof pendingMeta === 'object') ? pendingMeta : {};
    const sourceShape = String(meta.sourceShape || '').trim();
    const requiresIncomingWrite = sourceShape === 'incoming_cell';
    const contextAdjuster = String(
      meta.adjuster ||
      (worksheetContextReady ? ((iAdjuster != null ? rowValues[iAdjuster] : rowValues[0]) || '') : '')
    ).trim();
    const contextDateIso = String(
      meta.dateISO ||
      (worksheetContextReady ? (wfmDateToISO_(iDate != null ? rowValues[iDate] : '') || '') : '')
    ).trim();
    const contextType = String(
      meta.type ||
      (worksheetContextReady ? ((iType != null ? rowValues[iType] : '') || 'PTO') : 'PTO')
    ).trim() || 'PTO';
    const contextSubtype = String(
      meta.subtype ||
      (worksheetContextReady ? ((iSubtype != null ? rowValues[iSubtype] : '') || '') : '')
    ).trim();
    const contextNotes = String(
      meta.notes ||
      (worksheetContextReady ? ((iNotes != null ? rowValues[iNotes] : '') || '') : '')
    ).trim();

    if (!contextAdjuster || !contextDateIso) {
      return ptoBuildWriteResponse_({ ok: false, message: 'Unable to identify request context for decision.' }, { clientTxnId: clientTxnId });
    }

    const criteria = (typeof ptoGetApprovalCriteria_ === 'function')
      ? ptoGetApprovalCriteria_(ss)
      : { srDirectorRequiredAfterDays: 25 };
    const srThreshold = Number(criteria.srDirectorRequiredAfterDays || 0);
    let requiresSrDirectorApproval = false;

    if (normalizedDecision === 'approved' && srThreshold > 0) {
      if (meta && Object.prototype.hasOwnProperty.call(meta, 'requiresSrDirectorApproval')) {
        requiresSrDirectorApproval = !!meta.requiresSrDirectorApproval;
      } else if (meta && Object.prototype.hasOwnProperty.call(meta, 'projectedTotalDaysOffYear')) {
        requiresSrDirectorApproval = Number(meta.projectedTotalDaysOffYear || 0) >= srThreshold;
      } else {
        const year = contextDateIso ? String(contextDateIso).slice(0, 4) : String(new Date().getFullYear());
        const adjusterKey = normalizePersonKey_(contextAdjuster);
        const stats = wfmBuildApprovalStats_(ss);
        const yearKey = adjusterKey + '|' + year;
        const approvedDaysThisYear = Number((stats.totalDaysOffByAdjusterYear || {})[yearKey] || 0);
        const pendingWeight = wfmRequestWeight_(
          [
            contextType,
            contextSubtype,
            contextNotes
          ].join(' ')
        );
        const projected = approvedDaysThisYear + pendingWeight;
        requiresSrDirectorApproval = projected >= srThreshold;
      }
      if (requiresSrDirectorApproval && !srName) {
        return ptoBuildWriteResponse_({ ok: false, message: `Sr. Director name is required when projected days off reaches ${srThreshold}.` }, { clientTxnId: clientTxnId });
      }
    }

    if (worksheetContextReady && hasWorksheet && cols) {
      const minCol = Math.min(cols.statusCol, cols.reasonCol, cols.srDirectorCol);
      const maxCol = Math.max(cols.statusCol, cols.reasonCol, cols.srDirectorCol);
      const width = Math.max(1, maxCol - minCol + 1);
      const patch = sh.getRange(rowNum, minCol, 1, width).getValues()[0] || new Array(width).fill('');
      patch[cols.statusCol - minCol] = String(decision || '');
      patch[cols.reasonCol - minCol] = normalizedDecision === 'denied' ? String(reason || '') : '';
      patch[cols.srDirectorCol - minCol] = normalizedDecision === 'approved' ? srName : '';
      sh.getRange(rowNum, minCol, 1, width).setValues([patch]);
      worksheetUpdated = true;
    }

    const incomingResult = wfmApplyDecisionToIncoming_(ss, {
      decision: decision,
      adjusterName: contextAdjuster,
      dateISO: contextDateIso,
      type: contextType,
      subtype: contextSubtype,
      sourceShape: sourceShape,
      reason: String(reason || ''),
      srDirectorName: srName,
      sourceRowIndex: Number(meta.sourceRowIndex || meta.sourceRow || 0),
      sourceColIndex: Number(meta.sourceColIndex || meta.sourceCol || 0),
      sourceEntryIndex: Number(meta.sourceEntryIndex || meta.entryIndex || 0)
    });
    if (!incomingResult.ok) {
      return ptoBuildWriteResponse_({ ok: false, message: incomingResult.message || 'Unable to update request decision.' }, { clientTxnId: clientTxnId });
    }

    if (!skipFlush) SpreadsheetApp.flush();
    if (lock && lockAcquired) {
      try { lock.releaseLock(); } catch (_) {}
      lockAcquired = false;
    }
    if (normalizedDecision === 'approved') {
      const adjusterName = contextAdjuster;
      const rawType = contextType;
      const rawSubtype = contextSubtype;
      const leaveType = rawType.split(' - ')[0].trim() || rawType;
      const leaveTypeDisplay = rawSubtype ? (leaveType + ' - ' + rawSubtype) : rawType;
      const dateText = ptoNotifyAsMdy_(contextDateIso);
      const dates = dateText ? [dateText] : [];
      if (adjusterName && dates.length) {
        const emailRes = ptoSendApprovalManagerEmail_({
          ss: ss,
          source: 'wfm',
          actorEmail: actorEmail,
          actorName: actorName,
          adjusterName: adjusterName,
          leaveType: leaveType,
          leaveTypeDisplay: leaveTypeDisplay,
          dates: dates,
          requestDetails: [{
            date: contextDateIso,
            leaveTypeDisplay: leaveTypeDisplay
          }]
        });
        if (!emailRes || !emailRes.ok) {
          Logger.log('[setPTODecision] WFM approval email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
        }
      }
    }
    if (normalizedDecision === 'denied') {
      const adjusterName = contextAdjuster;
      const rawType = contextType;
      const rawSubtype = contextSubtype;
      const leaveType = rawType.split(' - ')[0].trim() || rawType;
      const leaveTypeDisplay = rawSubtype ? (leaveType + ' - ' + rawSubtype) : rawType;
      const dateText = ptoNotifyAsMdy_(contextDateIso);
      const dates = dateText ? [dateText] : [];
      if (adjusterName && dates.length) {
        const emailRes = ptoSendDeniedManagerEmail_({
          ss: ss,
          source: 'wfm',
          actorEmail: actorEmail,
          actorName: actorName,
          adjusterName: adjusterName,
          leaveType: leaveType,
          leaveTypeDisplay: leaveTypeDisplay,
          dates: dates,
          requestDetails: [{
            date: contextDateIso,
            leaveTypeDisplay: leaveTypeDisplay
          }]
        });
        if (!emailRes || !emailRes.ok) {
          Logger.log('[setPTODecision] WFM denial email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
        }
      }
    }
    if (normalizedDecision === 'waitlist' || normalizedDecision === 'waitlisted') {
      const adjusterName = contextAdjuster;
      const rawType = contextType;
      const rawSubtype = contextSubtype;
      const leaveType = rawType.split(' - ')[0].trim() || rawType;
      const leaveTypeDisplay = rawSubtype ? (leaveType + ' - ' + rawSubtype) : rawType;
      const dateText = ptoNotifyAsMdy_(contextDateIso);
      const dates = dateText ? [dateText] : [];
      if (adjusterName && dates.length) {
        const emailRes = ptoSendWaitlistedManagerEmail_({
          ss: ss,
          source: 'wfm',
          actorEmail: actorEmail,
          actorName: actorName,
          adjusterName: adjusterName,
          leaveType: leaveType,
          leaveTypeDisplay: leaveTypeDisplay,
          dates: dates,
          requestDetails: [{
            date: contextDateIso,
            leaveTypeDisplay: leaveTypeDisplay
          }]
        });
        if (!emailRes || !emailRes.ok) {
          Logger.log('[setPTODecision] WFM waitlist email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
        }
      }
    }
    if (normalizedDecision === 'cancelled' || normalizedDecision === 'canceled') {
      const adjusterName = contextAdjuster;
      const rawType = contextType;
      const rawSubtype = contextSubtype;
      const leaveType = rawType.split(' - ')[0].trim() || rawType;
      const leaveTypeDisplay = rawSubtype ? (leaveType + ' - ' + rawSubtype) : rawType;
      const dateText = ptoNotifyAsMdy_(contextDateIso);
      const dates = dateText ? [dateText] : [];
      if (adjusterName && dates.length) {
        const emailRes = ptoSendCancelledManagerEmail_({
          ss: ss,
          source: 'wfm',
          actorEmail: actorEmail,
          actorName: actorName,
          adjusterName: adjusterName,
          leaveType: leaveType,
          leaveTypeDisplay: leaveTypeDisplay,
          dates: dates,
          requestDetails: [{
            date: contextDateIso,
            leaveTypeDisplay: leaveTypeDisplay
          }]
        });
        if (!emailRes || !emailRes.ok) {
          Logger.log('[setPTODecision] WFM cancel email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
        }
      }
    }
    if (normalizedDecision === 'denied' || normalizedDecision === 'cancelled' || normalizedDecision === 'canceled') {
      wfmPromoteWaitlistedAfterCapacityChange_(ss);
    }
    if (!skipInvalidate) {
      if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmBulkUpdateCallOffs_');
      else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
      else wfmInvalidateDataCaches_();
    }
    return ptoBuildWriteResponse_({
      ok: true,
      requiresSrDirectorApproval: requiresSrDirectorApproval,
      delta: {
        action: 'decision_updated',
        decision: String(decision || ''),
        rowIndex: String(rowIndex || ''),
        sheetId: String(sheetId || '')
      },
      invalidateKeys: ['incoming_requests', 'pending_approvals', 'wfm_calendar']
    }, { clientTxnId: clientTxnId });
  } catch (e) {
    Logger.log('[setPTODecision] Error: ' + (e && e.message ? e.message : e));
    return ptoBuildWriteResponse_({ ok: false, message: e && e.message ? e.message : String(e) }, { clientTxnId: clientTxnId });
  } finally {
    if (lock && lockAcquired) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function setPTODecisionBulk(payload) {
  wfmRequireRole_();
  const lock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
    ? ptoGetIncomingRequestWriteLock_()
    : LockService.getScriptLock();
  let lockAcquired = false;
  try {
    lock.waitLock(30000);
    lockAcquired = true;

    const data = (payload && typeof payload === 'object') ? payload : {};
    const clientTxnId = ptoExtractClientTxnId_(data, '');
    const decision = String(data.decision || '').trim();
    const reason = String(data.reason || '').trim();
    const srDirectorName = String(data.srDirectorName || '').trim();
    const rows = Array.isArray(data.rows) ? data.rows : [];
    const startIndex = Math.max(0, Number(data.startIndex || 0));
    const maxItems = Math.max(1, Math.min(100, Number(data.maxItems || 20)));
    const maxMs = Math.max(3000, Math.min(26000, Number(data.maxMs || 20000)));
    const startedAt = Date.now();
    const source = String(data.source || '').trim().toLowerCase();
    const actorEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
    const undoBatchId = String(data.undoBatchId || '').trim() || wfmGenerateUndoBatchId_();
    const undoTtlSeconds = 300;
    const nowMs = Date.now();
    const undoExisting = wfmCacheGetJson_(wfmUndoBatchKey_(undoBatchId));
    const undoJournal = (undoExisting && typeof undoExisting === 'object' && String(undoExisting.actorEmail || '') === actorEmail)
      ? undoExisting
      : {
          id: undoBatchId,
          actorEmail: actorEmail,
          createdAtMs: nowMs,
          createdAtIso: new Date(nowMs).toISOString(),
          rows: [],
          consumed: false
        };
    const undoSeen = new Set((undoJournal.rows || []).map(function(r) { return String(r && r.key || ''); }));

    if (!decision) return ptoBuildWriteResponse_({ ok: false, message: 'Decision is required.', done: true, nextIndex: startIndex, results: [] }, { clientTxnId: clientTxnId });
    if (decision === 'Denied' && !reason) return ptoBuildWriteResponse_({ ok: false, message: 'Denial reason is required.', done: true, nextIndex: startIndex, results: [] }, { clientTxnId: clientTxnId });
    if (!rows.length || startIndex >= rows.length) return ptoBuildWriteResponse_({ ok: true, done: true, nextIndex: rows.length, results: [] }, { clientTxnId: clientTxnId });

    const results = [];
    let processed = 0;
    let i = startIndex;
    for (; i < rows.length; i++) {
      if (processed >= maxItems) break;
      if ((Date.now() - startedAt) >= maxMs) break;
      const row = rows[i] || {};
      const itemRes = setPTODecision(
        row.sheetId,
        row.rowIndex,
        decision,
        reason,
        srDirectorName,
        row.pendingMeta || {},
        { skipLock: true, skipFlush: true, skipInvalidate: true, clientTxnId: clientTxnId }
      );
      results.push({
        index: i,
        key: String(row.key || ''),
        adjuster: String(row.adjuster || ''),
        dateISO: String(row.dateISO || ''),
        ok: !!(itemRes && itemRes.ok),
        message: itemRes && itemRes.message ? String(itemRes.message) : ''
      });
      if (itemRes && itemRes.ok) {
        const undoKey = String(row.key || (String(row.sheetId || '') + ':' + String(row.rowIndex || '')));
        if (undoKey && !undoSeen.has(undoKey)) {
          undoSeen.add(undoKey);
          undoJournal.rows.push({
            key: undoKey,
            sheetId: String(row.sheetId || ''),
            rowIndex: String(row.rowIndex || ''),
            adjuster: String(row.adjuster || ''),
            dateISO: String(row.dateISO || ''),
            decisionApplied: String(decision || ''),
            pendingMeta: row.pendingMeta || {}
          });
        }
      }
      processed++;
    }

    SpreadsheetApp.flush();
    if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmUndoBulkCallOffs_');
    else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    else wfmInvalidateDataCaches_();
    wfmCachePutJson_(wfmUndoBatchKey_(undoBatchId), undoJournal, undoTtlSeconds);

    if (source === 'recommendation' && typeof ptoWriteAuditEvent_ === 'function') {
      try {
        ptoWriteAuditEvent_({
          action: 'wfm_recommendation_applied',
          source: 'wfm.setPTODecisionBulk',
          context: {
            decision: String(decision || ''),
            processed: processed,
            total: rows.length,
            undoBatchId: undoBatchId
          }
        });
      } catch (_) {}
    }

    return ptoBuildWriteResponse_({
      ok: true,
      done: i >= rows.length,
      nextIndex: i,
      processed: processed,
      total: rows.length,
      results: results,
      undoBatchId: undoBatchId,
      undoExpiresInSeconds: undoTtlSeconds,
      invalidateKeys: ['incoming_requests', 'pending_approvals', 'wfm_calendar']
    }, { clientTxnId: clientTxnId });
  } catch (e) {
    return ptoBuildWriteResponse_({ ok: false, message: e && e.message ? e.message : String(e), done: true, nextIndex: 0, results: [] }, payload || {});
  } finally {
    if (lock && lockAcquired) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function wfmUndoDecisionBatch(payload) {
  wfmRequireRole_();
  const data = (payload && typeof payload === 'object') ? payload : {};
  const clientTxnId = ptoExtractClientTxnId_(data, '');
  const undoBatchId = String(data.undoBatchId || '').trim();
  if (!undoBatchId) return ptoBuildWriteResponse_({ ok: false, message: 'Undo batch id is required.' }, { clientTxnId: clientTxnId });

  const actorEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const lock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
    ? ptoGetIncomingRequestWriteLock_()
    : LockService.getScriptLock();
  let lockAcquired = false;
  try {
    lock.waitLock(30000);
    lockAcquired = true;

    const key = wfmUndoBatchKey_(undoBatchId);
    const journal = wfmCacheGetJson_(key);
    if (!journal || typeof journal !== 'object') {
      return ptoBuildWriteResponse_({ ok: false, message: 'Undo batch expired or not found.' }, { clientTxnId: clientTxnId });
    }
    if (String(journal.actorEmail || '').trim().toLowerCase() !== actorEmail) {
      return ptoBuildWriteResponse_({ ok: false, message: 'Undo batch belongs to a different user session.' }, { clientTxnId: clientTxnId });
    }
    const createdAtMs = Number(journal.createdAtMs || 0);
    const maxAgeMs = 5 * 60 * 1000;
    if (!createdAtMs || (Date.now() - createdAtMs) > maxAgeMs) {
      wfmCacheRemove_(key);
      return ptoBuildWriteResponse_({ ok: false, message: 'Undo window has expired.' }, { clientTxnId: clientTxnId });
    }
    if (journal.consumed) return ptoBuildWriteResponse_({ ok: false, message: 'Undo batch already consumed.' }, { clientTxnId: clientTxnId });

    const rows = Array.isArray(journal.rows) ? journal.rows : [];
    if (!rows.length) return ptoBuildWriteResponse_({ ok: false, message: 'Undo batch has no rows.' }, { clientTxnId: clientTxnId });

    const results = [];
    let restored = 0;
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i] || {};
      const res = setPTODecision(
        String(row.sheetId || ''),
        String(row.rowIndex || ''),
        'Pending',
        '',
        '',
        row.pendingMeta || {},
        { skipLock: true, skipFlush: true, skipInvalidate: true, clientTxnId: clientTxnId }
      );
      const ok = !!(res && res.ok);
      if (ok) restored++;
      results.push({
        key: String(row.key || ''),
        ok: ok,
        message: (res && res.message) ? String(res.message) : ''
      });
    }

    SpreadsheetApp.flush();
    if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmRedoBulkCallOffs_');
    else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    else wfmInvalidateDataCaches_();

    journal.consumed = true;
    journal.consumedAtIso = new Date().toISOString();
    wfmCachePutJson_(key, journal, 20);

    if (typeof ptoWriteAuditEvent_ === 'function') {
      try {
        ptoWriteAuditEvent_({
          action: 'wfm_batch_undo',
          source: 'wfm.wfmUndoDecisionBatch',
          context: {
            undoBatchId: undoBatchId,
            total: rows.length,
            restored: restored
          }
        });
      } catch (_) {}
    }

    return ptoBuildWriteResponse_({
      ok: true,
      undoBatchId: undoBatchId,
      restored: restored,
      total: rows.length,
      results: results,
      invalidateKeys: ['incoming_requests', 'pending_approvals', 'wfm_calendar']
    }, { clientTxnId: clientTxnId });
  } catch (e) {
    return ptoBuildWriteResponse_({ ok: false, message: e && e.message ? e.message : String(e) }, { clientTxnId: clientTxnId });
  } finally {
    if (lock && lockAcquired) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function wfmRecommendDecisionForRow_(row) {
  const r = (row && typeof row === 'object') ? row : {};
  const key = String(r.key || (String(r.sheetId || '') + ':' + String(r.rowIndex || '')));
  const kind = String(r.kind || '').trim();
  const decisionInfo = {
    rowKey: key,
    decision: 'Approved',
    confidence: 0.85,
    reason: 'Capacity available and no hard blockers detected.',
    requiredFields: {
      srDirectorName: !!r.requiresSrDirectorApproval,
      denialReason: false
    },
    impactPreview: {
      availableNow: Number(r.availableNow == null ? 0 : r.availableNow),
      availableNowPTO: Number(r.availableNowPTO == null ? 0 : r.availableNowPTO),
      totalDaysOffYear: Number(r.totalDaysOffYear || 0),
      projectedTotalDaysOffYear: Number(r.projectedTotalDaysOffYear || 0)
    },
    stageDefaults: {
      decision: 'Approved',
      reason: '',
      srDirectorName: String(r.srDirectorName || '').trim()
    }
  };

  const capacityText = String(r.capacity || '').trim().toLowerCase();
  const availableAll = Number(r.availableNow);
  const availablePto = Number(r.availableNowPTO);
  const countsAgainstAvailability = (typeof r.countsAgainstAvailability === 'boolean')
    ? r.countsAgainstAvailability
    : (kind === 'PTO');
  const effectiveAvailable = countsAgainstAvailability && Number.isFinite(availablePto) ? availablePto : availableAll;
  const noCapacity = capacityText === 'waitlist' || capacityText === 'no capacity for date' || capacityText === 'closed';
  const capacityUnknown = capacityText === 'capacity not available' || !capacityText || capacityText === 'loading...';
  const shouldWaitlist = countsAgainstAvailability && (noCapacity || (Number.isFinite(effectiveAvailable) && effectiveAvailable <= 0));

  if (shouldWaitlist) {
    decisionInfo.decision = 'Waitlisted';
    decisionInfo.stageDefaults.decision = 'Waitlisted';
    decisionInfo.confidence = noCapacity ? 0.98 : 0.93;
    decisionInfo.reason = noCapacity
      ? 'No capacity is available for the selected date. Waitlist is recommended.'
      : 'Projected available capacity is zero after current holds. Waitlist is recommended.';
    decisionInfo.requiredFields.srDirectorName = false;
  } else if (capacityUnknown) {
    decisionInfo.decision = 'Approved';
    decisionInfo.stageDefaults.decision = 'Approved';
    decisionInfo.confidence = 0.6;
    decisionInfo.reason = 'Capacity configuration is unavailable; approval is suggested with manual verification.';
  } else {
    decisionInfo.decision = 'Approved';
    decisionInfo.stageDefaults.decision = 'Approved';
    decisionInfo.confidence = 0.88;
    decisionInfo.reason = countsAgainstAvailability
      ? 'Capacity appears available for this date.'
      : 'This request type does not consume configured availability.';
  }

  if (decisionInfo.decision === 'Approved' && r.requiresSrDirectorApproval) {
    decisionInfo.confidence = Math.max(0.4, Number(decisionInfo.confidence || 0) - 0.14);
    decisionInfo.reason += ' Sr. Director entry is required before applying approval.';
  }

  return decisionInfo;
}

function wfmGetDecisionRecommendations(payload) {
  wfmRequireRole_();
  const data = (payload && typeof payload === 'object') ? payload : {};
  const sourceRows = Array.isArray(data.rows) ? data.rows : [];
  const pendingRes = sourceRows.length ? null : (getPendingApprovals() || { items: [] });
  const allRows = sourceRows.length ? sourceRows : (pendingRes.items || []);
  const recommendations = [];
  for (let i = 0; i < allRows.length; i++) {
    const rec = wfmRecommendDecisionForRow_(allRows[i]);
    if (!rec || !rec.rowKey) continue;
    recommendations.push(rec);
  }
  return {
    ok: true,
    recommendations: recommendations,
    total: recommendations.length,
    meta: wfmBuildMeta_(false, getConfiguredSpreadsheet_(), { source: 'wfmGetDecisionRecommendations' })
  };
}

function wfmMapDecisionStatus_(decision) {
  const d = String(decision || '').trim().toLowerCase();
  if (d === 'approved' || d === 'approve') return 'Approved';
  if (d === 'denied' || d === 'deny') return 'Denied';
  if (d === 'pending') return 'Pending';
  if (d === 'cancelled' || d === 'canceled') return 'Cancelled';
  if (d === 'waitlisted' || d === 'waitlist') return 'Waitlist';
  return String(decision || '').trim();
}

function wfmNextWaitlistStatusForDate_(ss, bucket, dateObj) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const reqValues = wfmReadSheetValues_(workbook, 'Incoming Requests');
  if (!reqValues || !reqValues.length) return 'Waitlist1';
  const adjusterIndex = wfmBuildAdjusterIndex_(workbook);
  const targetDate = new Date(dateObj);
  targetDate.setHours(0, 0, 0, 0);
  const targetBucket = String(bucket || '').trim();
  let maxRank = 0;
  for (let r = 0; r < reqValues.length; r++) {
    const adjuster = String((reqValues[r] && reqValues[r][0]) || '').trim();
    if (!adjuster) continue;
    const adj = adjusterIndex[normalizePersonKey_(adjuster)] || {};
    const adjBucket = String(adj.bucket || '').trim();
    if (targetBucket && adjBucket && adjBucket !== targetBucket) continue;
    for (let c = 1; c < reqValues[r].length; c++) {
      const entries = wfmParseIncomingRequestCellDetailed_(reqValues[r][c], adjuster);
      entries.forEach(e => {
        const d = new Date(e.dateMdy);
        if (isNaN(d)) return;
        d.setHours(0, 0, 0, 0);
        if (d.getTime() !== targetDate.getTime()) return;
        const m = String(e.status || '').match(/^Waitlist(?:ed)?(\d+)?$/i);
        if (!m) return;
        maxRank = Math.max(maxRank, Number(m[1] || 1));
      });
    }
  }
  return 'Waitlist' + String(maxRank + 1);
}

function wfmFindIncomingAdjusterRow_(reqSheet, adjusterName) {
  const sh = reqSheet;
  const target = String(adjusterName || '').trim();
  if (!sh || !target) return -1;
  const lastRow = Number(sh.getLastRow() || 0);
  if (lastRow < 1) return -1;
  const colA = sh.getRange(1, 1, lastRow, 1).getValues();
  const targetNorm = normalizePersonKey_(target);
  let normalizedHit = -1;
  for (let i = 0; i < colA.length; i++) {
    const name = String((colA[i] && colA[i][0]) || '').trim();
    if (!name) continue;
    const key = normalizePersonKey_(name);
    if (key === 'adjuster') continue;
    if (name === target) return i + 1;
    if (normalizedHit < 0 && key && key === targetNorm) normalizedHit = i + 1;
  }
  return normalizedHit;
}

function wfmApplyDecisionToIncoming_(ss, params) {
  try {
    const workbook = ss || getConfiguredSpreadsheet_();
    const reqSheet = workbook.getSheetByName('Incoming Requests');
    if (!reqSheet) return { ok: false, message: 'Incoming Requests sheet not found.' };

    const decision = String((params && params.decision) || '').trim();
    const adjusterName = String((params && params.adjusterName) || '').trim();
    const dateIso = String((params && params.dateISO) || '').trim();
    const sourceShape = String((params && params.sourceShape) || '').trim().toLowerCase();
    let reason = String((params && params.reason) || '').trim();
    const srDirectorName = String((params && params.srDirectorName) || '').trim();
    const sourceRowIndex = Number((params && params.sourceRowIndex) || 0);
    const sourceColIndex = Number((params && params.sourceColIndex) || 0);
    const sourceEntryIndex = Number((params && params.sourceEntryIndex) || 0);
    if (!adjusterName || !dateIso || !decision) {
      return { ok: false, message: 'Missing adjuster, date, or decision.' };
    }

    const targetDate = wfmParseDateInputLocal_(dateIso);
    if (!targetDate || isNaN(targetDate)) return { ok: false, message: 'Invalid request date.' };
    targetDate.setHours(0, 0, 0, 0);
    const targetDateTs = targetDate.getTime();

    let mappedStatus = wfmMapDecisionStatus_(decision);
    if (mappedStatus === 'Waitlist') {
      const adjusterIndex = wfmBuildAdjusterIndex_(workbook);
      const targetBucket = String(((adjusterIndex[normalizePersonKey_(adjusterName)] || {}).bucket) || '').trim();
      mappedStatus = wfmNextWaitlistStatusForDate_(workbook, targetBucket, targetDate);
    }

    const reqLastRow = Number(reqSheet.getLastRow() || 0);
    const reqLastCol = Number(reqSheet.getLastColumn() || 0);
    if (reqLastRow < 1 || reqLastCol < 2) {
      return { ok: false, message: 'Incoming Requests has no data.' };
    }

    const targetAdjusterNorm = normalizePersonKey_(adjusterName);
    let hit = null;
    let alreadyResolvedStatus = '';
    let targetRowNum = 0;
    let targetAdjusterFromSheet = '';

    const canUseSourceRef = sourceShape === 'incoming_cell' &&
      sourceRowIndex > 0 &&
      sourceColIndex > 1 &&
      Number.isFinite(sourceEntryIndex);
    if (canUseSourceRef && sourceRowIndex <= reqLastRow && sourceColIndex <= reqLastCol) {
      const rowAdjuster = String(reqSheet.getRange(sourceRowIndex, 1).getValue() || '').trim();
      const rowAdjusterNorm = normalizePersonKey_(rowAdjuster);
      if (rowAdjuster && (rowAdjuster === adjusterName || rowAdjusterNorm === targetAdjusterNorm)) {
        targetRowNum = sourceRowIndex;
        targetAdjusterFromSheet = rowAdjuster;
        const sourceRange = reqSheet.getRange(sourceRowIndex, sourceColIndex);
        const sourceRaw = sourceRange.getValue();
        if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
          ptoAssertIncomingCellMatchesAdjuster_(sourceRaw, rowAdjuster, wfmParseIncomingRequestCellDetailed_);
        }
        const entries = wfmParseIncomingRequestCellDetailed_(sourceRaw, rowAdjuster);
        const preferredIndex = Math.max(0, Math.floor(sourceEntryIndex));
        const preferredEntry = entries[preferredIndex];
        if (preferredEntry) {
          const dt = wfmParseDateInputLocal_(preferredEntry.dateMdy);
          if (!isNaN(dt)) {
            dt.setHours(0, 0, 0, 0);
            if (dt.getTime() === targetDateTs) {
              const status = String(preferredEntry.status || '').trim();
              if (/^pending$/i.test(status)) {
                hit = {
                  rowNum: sourceRowIndex,
                  colNum: sourceColIndex,
                  entryIdx: preferredIndex,
                  entries: entries,
                  targetRange: sourceRange
                };
              } else if (status) {
                alreadyResolvedStatus = status;
              }
            }
          }
        }
      }
    }

    if (targetRowNum < 1) {
      targetRowNum = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
        ? Number(ptoResolveVerifiedIncomingRowIndex_(workbook, adjusterName, { reqSheet: reqSheet }) || 0)
        : wfmFindIncomingAdjusterRow_(reqSheet, adjusterName);
    }
    if (targetRowNum < 1) return { ok: false, message: 'Adjuster row not found in Incoming Requests.' };
    if (!targetAdjusterFromSheet) {
      targetAdjusterFromSheet = String(reqSheet.getRange(targetRowNum, 1).getValue() || '').trim() || adjusterName;
    }
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, targetRowNum, adjusterName);
    }

    if (!hit) {
      const rowValues = reqLastCol > 1
        ? (reqSheet.getRange(targetRowNum, 2, 1, reqLastCol - 1).getValues()[0] || [])
        : [];
      for (let cOffset = 0; cOffset < rowValues.length; cOffset++) {
        const raw = rowValues[cOffset];
        if (String(raw || '').indexOf('.') < 0) continue;
        if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
          ptoAssertIncomingCellMatchesAdjuster_(raw, targetAdjusterFromSheet, wfmParseIncomingRequestCellDetailed_);
        }
        const entries = wfmParseIncomingRequestCellDetailed_(raw, targetAdjusterFromSheet);
        for (let e = 0; e < entries.length; e++) {
          const entry = entries[e];
          const dt = wfmParseDateInputLocal_(entry.dateMdy);
          if (isNaN(dt)) continue;
          dt.setHours(0, 0, 0, 0);
          if (dt.getTime() !== targetDateTs) continue;
          const status = String(entry.status || '').trim();
          if (/^pending$/i.test(status)) {
            hit = {
              rowNum: targetRowNum,
              colNum: cOffset + 2,
              entryIdx: e,
              entries: entries,
              targetRange: reqSheet.getRange(targetRowNum, cOffset + 2)
            };
            break;
          }
          if (status && !alreadyResolvedStatus) alreadyResolvedStatus = status;
        }
        if (hit) break;
      }
    }

    if (!hit) {
      if (alreadyResolvedStatus) return { ok: true, alreadyResolved: true, status: alreadyResolvedStatus };
      return { ok: false, message: 'Matching pending entry not found in Incoming Requests.' };
    }

    if (String(mappedStatus || '').toLowerCase() === 'approved') {
      const siblingApproved = wfmHasApprovedSiblingRequestOnDate_(reqSheet, targetRowNum, targetAdjusterFromSheet, targetDateTs, {
        skipColNum: hit.colNum,
        skipEntryIdx: hit.entryIdx
      });
      if (siblingApproved) {
        mappedStatus = 'Denied';
        reason = reason || ((typeof ptoAutoDenyApprovedDuplicateReason_ === 'function')
          ? ptoAutoDenyApprovedDuplicateReason_()
          : 'Adjuster is already off this date. Please cancel if time-off needs to be resubmitted differently.');
      }
    }

    const originalEntry = hit.entries[hit.entryIdx] || {};
    const originalType = String(originalEntry.type || '');
    const originalDateMdy = String(originalEntry.dateMdy || '');
    const fromStatus = String(originalEntry.status || 'Pending');
    const originalDateIso = wfmDateToISO_(originalDateMdy);
    const requestUnits = Number(wfmRequestWeight_(originalType));
    const requestHours = Number(requestUnits * 8);
    const dayPortion = /half|partial|0\.5/i.test(originalType)
      ? ((/\bam\b|\bmorning\b/i.test(originalType) && !/\bpm\b|\bafternoon\b/i.test(originalType))
          ? 'Partial Day (AM)'
          : ((/\bpm\b|\bafternoon\b/i.test(originalType) && !/\bam\b|\bmorning\b/i.test(originalType))
              ? 'Partial Day (PM)'
              : 'Partial Day'))
      : 'Full Day';
    const updatedEntry = hit.entries[hit.entryIdx] || {};
    updatedEntry.status = mappedStatus;
    if (String(mappedStatus || '').toLowerCase() === 'approved') {
      updatedEntry.type = wfmNormalizeApprovedIncomingType_(updatedEntry.type || originalType || 'PTO');
      updatedEntry.srDirectorName = srDirectorName;
    } else {
      updatedEntry.srDirectorName = '';
    }
    const resolvedAdjuster = targetAdjusterFromSheet || adjusterName;
    const rebuilt = wfmFormatIncomingRequestCellDetailed_(hit.entries, resolvedAdjuster);
    const targetRange = hit.targetRange || reqSheet.getRange(hit.rowNum, hit.colNum);
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, hit.rowNum, resolvedAdjuster);
    }
    if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(rebuilt, resolvedAdjuster, wfmParseIncomingRequestCellDetailed_);
    }
    targetRange.setValue(rebuilt);
    ptoWriteAuditEvent_({
      action: 'pto_request_decision',
      targetAdjuster: adjusterName,
      targetDate: String(originalEntry.dateMdy || ''),
      requestType: String(originalEntry.type || ''),
      fromStatus: fromStatus,
      toStatus: mappedStatus,
      reason: String(reason || ''),
      srDirector: String(srDirectorName || ''),
      source: 'wfm.wfmApplyDecisionToIncoming_',
      context: {
        sourceRowIndex: sourceRowIndex,
        sourceColIndex: sourceColIndex,
        sourceEntryIndex: sourceEntryIndex,
        decision: decision,
        requestedDates: originalDateIso ? [originalDateIso] : [],
        requestedDayCount: originalDateIso ? 1 : 0,
        requestedUnits: requestUnits,
        requestedHours: requestHours,
        dayPortion: dayPortion,
        submittedMdy: String(originalEntry.submittedMdy || '')
      }
    });
    wfmUpsertIncomingDecisionNote_(targetRange, {
      adjuster: resolvedAdjuster,
      dateMdy: String(originalEntry.dateMdy || ''),
      type: String(originalEntry.type || ''),
      submittedMdy: String(originalEntry.submittedMdy || ''),
      decision: mappedStatus,
      srDirectorName: srDirectorName,
      reason: reason,
      decidedBy: String(Session.getActiveUser().getEmail() || '').trim(),
      decidedAtIso: new Date().toISOString()
    });
    if (String(mappedStatus || '').toLowerCase() === 'approved') {
      wfmDenySiblingPendingRequestsForApprovedDate_(reqSheet, targetRowNum, targetAdjusterFromSheet, targetDateTs, {
        skipColNum: hit.colNum,
        skipEntryIdx: hit.entryIdx
      });
    }
    return { ok: true, status: mappedStatus };
  } catch (e) {
    return { ok: false, message: (e && e.message) ? e.message : String(e) };
  }
}

function wfmHasApprovedSiblingRequestOnDate_(reqSheet, rowNum, adjusterName, targetDateTs, options) {
  const sh = reqSheet || null;
  if (!sh || !(Number(rowNum || 0) > 1)) return false;
  const opts = (options && typeof options === 'object') ? options : {};
  const reqLastCol = Number(sh.getLastColumn() || 0);
  if (reqLastCol < 2) return false;
  const rowValues = sh.getRange(Number(rowNum), 2, 1, reqLastCol - 1).getValues()[0] || [];
  for (let cOffset = 0; cOffset < rowValues.length; cOffset++) {
    const colNum = cOffset + 2;
    const entries = wfmParseIncomingRequestCellDetailed_(rowValues[cOffset], adjusterName);
    for (let i = 0; i < entries.length; i++) {
      if (colNum === Number(opts.skipColNum || 0) && i === Number(opts.skipEntryIdx || -1)) continue;
      const entry = entries[i] || {};
      const dt = wfmParseDateInputLocal_(entry.dateMdy);
      if (isNaN(dt)) continue;
      dt.setHours(0, 0, 0, 0);
      if (dt.getTime() !== targetDateTs) continue;
      if (/^approved$/i.test(String(entry.status || '').trim())) return true;
    }
  }
  return false;
}

function wfmDenySiblingPendingRequestsForApprovedDate_(reqSheet, rowNum, adjusterName, targetDateTs, options) {
  const sh = reqSheet || null;
  if (!sh || !(Number(rowNum || 0) > 1)) return { updated: 0 };
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(sh, Number(rowNum), adjusterName);
  }
  const opts = (options && typeof options === 'object') ? options : {};
  const reason = (typeof ptoAutoDenyApprovedDuplicateReason_ === 'function')
    ? ptoAutoDenyApprovedDuplicateReason_()
    : 'Adjuster is already off this date. Please cancel if time-off needs to be resubmitted differently.';
  const reqLastCol = Number(sh.getLastColumn() || 0);
  if (reqLastCol < 2) return { updated: 0 };
  const rowValues = sh.getRange(Number(rowNum), 2, 1, reqLastCol - 1).getValues()[0] || [];
  let updated = 0;
  for (let cOffset = 0; cOffset < rowValues.length; cOffset++) {
    const colNum = cOffset + 2;
    const entries = wfmParseIncomingRequestCellDetailed_(rowValues[cOffset], adjusterName);
    let changed = false;
    for (let i = 0; i < entries.length; i++) {
      if (colNum === Number(opts.skipColNum || 0) && i === Number(opts.skipEntryIdx || -1)) continue;
      const entry = entries[i] || {};
      const dt = wfmParseDateInputLocal_(entry.dateMdy);
      if (isNaN(dt)) continue;
      dt.setHours(0, 0, 0, 0);
      if (dt.getTime() !== targetDateTs) continue;
      if (!/^pending$/i.test(String(entry.status || '').trim())) continue;
      entry.status = 'Denied';
      changed = true;
      updated++;
    }
    if (!changed) continue;
    const targetRange = sh.getRange(Number(rowNum), colNum);
    const rebuilt = wfmFormatIncomingRequestCellDetailed_(entries, adjusterName);
    if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(rebuilt, adjusterName, wfmParseIncomingRequestCellDetailed_);
    }
    targetRange.setValue(rebuilt);
    for (let i = 0; i < entries.length; i++) {
      const entry = entries[i] || {};
      const dt = wfmParseDateInputLocal_(entry.dateMdy);
      if (isNaN(dt)) continue;
      dt.setHours(0, 0, 0, 0);
      if (dt.getTime() !== targetDateTs) continue;
      if (!/^denied$/i.test(String(entry.status || '').trim())) continue;
      wfmUpsertIncomingDecisionNote_(targetRange, {
        adjuster: adjusterName,
        dateMdy: String(entry.dateMdy || ''),
        type: String(entry.type || ''),
        submittedMdy: String(entry.submittedMdy || ''),
        decision: 'Denied',
        srDirectorName: '',
        reason: reason,
        decidedBy: String(Session.getActiveUser().getEmail() || '').trim(),
        decidedAtIso: new Date().toISOString()
      });
    }
  }
  return { updated: updated };
}

function wfmReadIncomingDecisionNote_(rawNote) {
  const text = String(rawNote || '').trim();
  if (!text) return { entries: [] };
  try {
    const parsed = JSON.parse(text);
    if (!parsed || !Array.isArray(parsed.entries)) return { entries: [] };
    return { entries: parsed.entries };
  } catch (e) {
    return { entries: [] };
  }
}

function wfmUpsertIncomingDecisionNote_(range, payload) {
  try {
    if (!range) return;
    const noteObj = wfmReadIncomingDecisionNote_(range.getNote());
    const key = [
      String(payload && payload.adjuster || '').trim().toLowerCase(),
      String(payload && payload.dateMdy || '').trim(),
      String(payload && payload.type || '').trim().toLowerCase(),
      String(payload && payload.submittedMdy || '').trim()
    ].join('|');
    if (!key.replace(/\|/g, '')) return;
    const entries = Array.isArray(noteObj.entries) ? noteObj.entries.slice() : [];
    let idx = -1;
    for (let i = 0; i < entries.length; i++) {
      if (String(entries[i] && entries[i].key || '') === key) { idx = i; break; }
    }
    const next = {
      key: key,
      adjuster: String(payload && payload.adjuster || '').trim(),
      date: String(payload && payload.dateMdy || '').trim(),
      type: String(payload && payload.type || '').trim(),
      submitted: String(payload && payload.submittedMdy || '').trim(),
      decision: String(payload && payload.decision || '').trim(),
      reason: String(payload && payload.reason || '').trim(),
      srDirectorName: String(payload && payload.srDirectorName || '').trim(),
      decidedBy: String(payload && payload.decidedBy || '').trim(),
      decidedAtIso: String(payload && payload.decidedAtIso || '').trim()
    };
    if (idx >= 0) entries[idx] = next;
    else entries.push(next);
    range.setNote(JSON.stringify({ entries: entries }));
  } catch (e) {
    Logger.log('[wfmUpsertIncomingDecisionNote_] Error: ' + (e && e.message ? e.message : e));
  }
}

function wfmGetPtoCalendarData() {
  const t0 = wfmPerfNow_();
  wfmRequireRole_();
  const hit = wfmCacheGetJson_(WFMX_CACHE_KEY_PTO_DATA_());
  if (hit && hit.managerData && hit.capacities) {
    if (!hit.meta) hit.meta = wfmBuildMeta_(false);
    wfmPerfLog_('wfm.wfmGetPtoCalendarData', { cached: true, tookMs: wfmPerfNow_() - t0 });
    return hit;
  }

  // The calendar only needs active request records plus roster/type metadata.
  // Reuse the lighter summary-fast assembly instead of parsing full request history.
  const summaryFast = wfmGetSummaryDataFast();
  const managerData = (summaryFast && summaryFast.managerData)
    ? summaryFast.managerData
    : wfmBuildWfmSummaryDataFast_();
  const capacities = getBucketCapacities();
  const ss = getConfiguredSpreadsheet_();
  const response = { managerData: managerData, capacities: capacities, meta: wfmBuildMeta_(false, ss) };
  wfmCachePutJson_(WFMX_CACHE_KEY_PTO_DATA_(), response, 60);
  wfmPerfLog_('wfm.wfmGetPtoCalendarData', {
    cached: false,
    requests: Array.isArray(managerData && managerData.requests) ? managerData.requests.length : 0,
    tookMs: wfmPerfNow_() - t0
  });
  return response;
}

function wfmGetSummaryDataFast() {
  const t0 = wfmPerfNow_();
  wfmRequireRole_();
  const hit = wfmCacheGetJson_(WFMX_CACHE_KEY_SUMMARY_FAST_());
  if (hit && hit.managerData) {
    if (!hit.meta) hit.meta = wfmBuildMeta_(true);
    wfmPerfLog_('wfm.wfmGetSummaryDataFast', { cached: true, tookMs: wfmPerfNow_() - t0 });
    return hit;
  }
  const managerData = wfmBuildWfmSummaryDataFast_();
  const ss = getConfiguredSpreadsheet_();
  const response = { managerData: managerData, partial: true, meta: wfmBuildMeta_(true, ss) };
  wfmCachePutJson_(WFMX_CACHE_KEY_SUMMARY_FAST_(), response, 45);
  wfmPerfLog_('wfm.wfmGetSummaryDataFast', {
    cached: false,
    requests: Array.isArray(managerData && managerData.requests) ? managerData.requests.length : 0,
    tookMs: wfmPerfNow_() - t0
  });
  return response;
}

function wfmGetCancelRangeOptions() {
  const t0 = wfmPerfNow_();
  wfmRequireRole_();
  const hit = wfmCacheGetJson_(WFMX_CACHE_KEY_CANCEL_RANGE_OPTIONS_());
  if (hit && Array.isArray(hit.adjusters) && Array.isArray(hit.types)) {
    if (!hit.meta) hit.meta = wfmBuildMeta_(true);
    wfmPerfLog_('wfm.wfmGetCancelRangeOptions', { cached: true, tookMs: wfmPerfNow_() - t0 });
    return hit;
  }

  const ss = getConfiguredSpreadsheet_();
  const adjusterIndex = wfmBuildAdjusterIndex_(ss);
  const adjusters = Object.keys(adjusterIndex || {})
    .map(function(key) { return String(((adjusterIndex || {})[key] || {}).name || ''); })
    .filter(Boolean)
    .sort(function(a, b) { return a.localeCompare(b); });

  const typeSet = new Set();
  const timeOffValues = wfmReadSheetValues_(ss, 'Time Off Types');
  if (timeOffValues && timeOffValues.length > 1) {
    for (let r = 1; r < timeOffValues.length; r++) {
      const type = String((timeOffValues[r] || [])[0] || '').trim();
      if (type) typeSet.add(type);
    }
  }

  const callOffValues = wfmReadSheetValues_(ss, 'Call Off Types');
  if (callOffValues && callOffValues.length > 1) {
    let hasCallOffReason = false;
    for (let r = 1; r < callOffValues.length; r++) {
      if (String((callOffValues[r] || [])[0] || '').trim()) {
        hasCallOffReason = true;
        break;
      }
    }
    if (hasCallOffReason) typeSet.add('Call Offs');
  }

  const occValues = wfmReadSheetValues_(ss, 'Occurrences');
  if (occValues && occValues.length > 1) {
    for (let r = 1; r < occValues.length; r++) {
      const type = String((occValues[r] || [])[0] || '').trim();
      if (type) typeSet.add(type);
    }
  }

  typeSet.add('PTO');
  const response = {
    adjusters: adjusters,
    types: Array.from(typeSet).sort(function(a, b) { return String(a || '').localeCompare(String(b || '')); }),
    meta: wfmBuildMeta_(true, ss)
  };
  wfmCachePutJson_(WFMX_CACHE_KEY_CANCEL_RANGE_OPTIONS_(), response, 60);
  wfmPerfLog_('wfm.wfmGetCancelRangeOptions', {
    cached: false,
    adjusters: adjusters.length,
    types: response.types.length,
    tookMs: wfmPerfNow_() - t0
  });
  return response;
}

function wfmGetBootstrapData() {
  wfmRequireRole_();
  let holidayBidBoard = { periods: [], requestsByPeriod: [] };
  try {
    if (typeof wfmGetHolidayBidBoardData === 'function') {
      holidayBidBoard = wfmGetHolidayBidBoardData() || holidayBidBoard;
    }
  } catch (_) {}
  return {
    approvals: getPendingApprovals(),
    ptoData: wfmGetPtoCalendarData(),
    adjusterRoster: getAdjusterRoster(),
    managerRoster: getManagerRoster(),
    calloffs: getCallOffsData(),
    holidayBidBoard: holidayBidBoard
  };
}

function wfmBuildWfmManagerData_() {
  const ss = getConfiguredSpreadsheet_();
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  const roleResult = getUserRole(email);
  if (typeof ptoAssertSiteAvailable_ === 'function') {
    ptoAssertSiteAvailable_({ email: email, roleResult: roleResult });
  }
  const isWfmUser = roleResult.role === 'WFM' || roleResult.role === 'ADMIN';

  const out = {
    currentManager: { email: email, name: isWfmUser ? 'WFM' : null, bucket: '' },
    buckets: [],
    allManagers: [],
    managerDepartments: [],
    holidays: [],
    companyHolidays: [],
    holidayBidDates: [],
    holidayBidOpenDates: [],
    requests: [],
    teamAdjusters: [],
    allAdjusters: [],
    occurrenceRules: {},
    managerParents: {},
    adjusterDepartments: {},
    adjusterScms: {},
    adjusterManagers: {},
    adjusterBuckets: {},
    inactiveAdjusters: {},
    error: null
  };

  try {
    const bucketSet = new Set();
    const allManagersSet = new Set();
    const managerDepartmentSet = new Set();
    const allAdjustersSet = new Set();

    const mgrValues = wfmReadSheetValues_(ss, WFMX_MANAGERS_TAB_());
    const adjValues = wfmReadSheetValues_(ss, WFMX_ADJUSTERS_TAB_());
    const reqValues = wfmReadSheetValues_(ss, 'Incoming Requests');
    const holValues = wfmReadSheetValues_(ss, 'Holidays');
    const typeValues = wfmReadSheetValues_(ss, 'Time Off Types');
    const occValues = wfmReadSheetValues_(ss, 'Occurrences');

    const managerMeta = {}; // managerName -> { bucket, department, scm, email }
    const managerMetaNorm = {}; // normalized managerName -> { bucket, department, scm, email }

    if (mgrValues && mgrValues.length > 1) {
      const values = mgrValues;
      const headers = (values[0] || []).map(h => String(h || '').trim());
      const hmap = wfmHeaderMap_(headers);
      const iName = wfmHIndex_(hmap, ['Manager Name', 'Manager', 'Name', 'Employee']);
      const iScm = wfmHIndex_(hmap, ['SCM', 'Sr Manager', 'Sr. Manager', 'Senior Manager', 'Manager Manager', 'Managers Manager']);
      const iDept = wfmHIndex_(hmap, ['Department', 'Dept']);
      const iBucket = wfmHIndex_(hmap, ['Bucket', 'Team', 'Bucket/Team']);
      const iEmail = wfmHIndex_(hmap, ['Email', 'Work Email']);

      for (let r = 1; r < values.length; r++) {
        const row = values[r] || [];
        const managerName = String((iName != null ? row[iName] : row[0]) || '').trim();
        if (!managerName) continue;
        const scm = String((iScm != null ? row[iScm] : '') || '').trim();
        const department = String((iDept != null ? row[iDept] : '') || '').trim();
        const bucket = String((iBucket != null ? row[iBucket] : '') || '').trim();
        const managerEmail = String((iEmail != null ? row[iEmail] : '') || '').toLowerCase().trim();

        const managerRec = {
          bucket: bucket,
          department: department,
          scm: scm,
          email: managerEmail
        };
        managerMeta[managerName] = managerRec;
        managerMetaNorm[normalizePersonKey_(managerName)] = managerRec;
        out.managerParents[managerName] = scm;

        allManagersSet.add(managerName);
        if (department) managerDepartmentSet.add(department);
        if (bucket) bucketSet.add(bucket);
      }
    }

    if (!isWfmUser) {
      Object.keys(managerMeta).some(name => {
        const info = managerMeta[name];
        if (info.email && info.email === email) {
          out.currentManager.name = name;
          out.currentManager.bucket = info.bucket || '';
          return true;
        }
        return false;
      });
    }

    const adjusterBucketMap = {};
    if (adjValues && adjValues.length > 1) {
      const values = adjValues;
      const headers = (values[0] || []).map(h => String(h || '').trim());
      const hmap = wfmHeaderMap_(headers);
      const iAdj = wfmHIndex_(hmap, ['Adjuster', 'Employee', 'Name']);
      const iMgr = wfmHIndex_(hmap, ['Manager']);
      const iDept = wfmHIndex_(hmap, ['Department', 'Dept']);
      const iBucket = wfmHIndex_(hmap, ['Bucket', 'Team', 'Bucket/Team']);
      const iStatus = wfmHIndex_(hmap, ['Status', 'Employment Status', 'Roster Status', 'Active']);

      for (let r = 1; r < values.length; r++) {
        const row = values[r] || [];
        const adjusterName = String((iAdj != null ? row[iAdj] : row[0]) || '').trim();
        if (!adjusterName) continue;
        const managerName = String((iMgr != null ? row[iMgr] : '') || '').trim();
        const managerInfo = managerMeta[managerName] || managerMetaNorm[normalizePersonKey_(managerName)] || {};
        const department = String((iDept != null ? row[iDept] : '') || managerInfo.department || '').trim();
        const bucket = wfmResolveAdjusterBucketFromRow_(row, hmap, managerInfo.bucket || '');
        const scm = String(managerInfo.scm || '').trim();
        const inactive = (typeof ptoRosterRowIsInactive_ === 'function')
          ? ptoRosterRowIsInactive_(row, iStatus, headers[iStatus] || '')
          : false;

        adjusterBucketMap[adjusterName] = bucket;
        adjusterBucketMap[normalizePersonKey_(adjusterName)] = bucket;
        out.adjusterDepartments[adjusterName] = department || '';
        out.adjusterScms[adjusterName] = scm || '';
        out.adjusterManagers[adjusterName] = managerName || '';
        out.adjusterBuckets[adjusterName] = bucket || '';
        out.inactiveAdjusters[adjusterName] = !!inactive;
        if (!inactive) allAdjustersSet.add(adjusterName);
        if (bucket) bucketSet.add(bucket);
      }
    }

    if (holValues && holValues.length > 1) {
      const values = holValues.slice(1).map(r => (r || []).slice(0, 2));
      out.companyHolidays = values
        .map(r => r[1])
        .filter(Boolean)
        .map(v => new Date(v).toDateString());
    }
    out.holidays = (out.companyHolidays || []).slice();
    if (occValues && occValues.length > 1) {
      const values = occValues;
      for (let r = 1; r < values.length; r++) {
        const row = values[r] || [];
        const type = String(row[0] || '').trim();
        if (!type) continue;
        if (!out.occurrenceRules[type]) out.occurrenceRules[type] = [];
        const set = new Set(out.occurrenceRules[type]);
        for (let c = 1; c < row.length; c++) {
          const subtype = String(row[c] || '').trim();
          if (subtype) set.add(subtype);
        }
        out.occurrenceRules[type] = Array.from(set);
      }
    }

    const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
      ? ptoGetAvailabilityCountingRules_(ss)
      : { hasRules: false, rules: [], compiled: [] };
    out.availabilityCountingRules = (typeof ptoGetAvailabilityCountingRulesForClient_ === 'function')
      ? ptoGetAvailabilityCountingRulesForClient_(ss)
      : {
          hasRules: !!availabilityRulesData.hasRules,
          rules: Array.isArray(availabilityRulesData.rules) ? availabilityRulesData.rules.slice() : []
        };
    const countsAgainstAvailability = function(rawType, bucket, department) {
      if (typeof ptoCountsAgainstAvailability_ === 'function') {
        return ptoCountsAgainstAvailability_({
          rawType: rawType,
          bucket: bucket,
          department: department
        }, { ss: ss, rulesData: availabilityRulesData });
      }
      return (typeof ptoIsPtoUsageType_ === 'function')
        ? ptoIsPtoUsageType_(rawType)
        : /^pto$/i.test(String(rawType || '').split(/\s+-\s+/)[0]);
    };
    const countsAgainstPtoCache = Object.create(null);
    const countsAgainstPto = function(rawType, bucket, department, kind) {
      const cacheKey = [
        String(rawType || ''),
        String(bucket || ''),
        String(department || ''),
        String(kind || '')
      ].join('|');
      if (Object.prototype.hasOwnProperty.call(countsAgainstPtoCache, cacheKey)) {
        return countsAgainstPtoCache[cacheKey];
      }
      const out = wfmCountsAgainstPtoUsed_(rawType, [], kind, {
        bucket: bucket,
        department: department,
        ss: ss,
        type: rawType
      });
      countsAgainstPtoCache[cacheKey] = !!out;
      return !!out;
    };

    const callOffTypeSet = wfmGetCallOffTypeSet_(ss);
    const incomingIndex = wfmGetIncomingIndex_();
    const incomingEntries = (incomingIndex && incomingIndex.entries) || [];
    incomingEntries.forEach(entry => {
      const adjuster = String(entry.adjuster || '').trim();
      if (!adjuster) return;
      const bucket = String(adjusterBucketMap[adjuster] || adjusterBucketMap[normalizePersonKey_(adjuster)] || '').trim();
      const department = String((out.adjusterDepartments || {})[adjuster] || '').trim();
      const dateText = String(entry.dateText || '').trim();
      const dateIso = String(entry.dateIso || '').trim();
      const dateMdy = String(entry.dateMdy || '').trim();
      const effectiveDate = dateText || dateIso || dateMdy;
      if (!effectiveDate) return;
      const rawType = String(entry.type || 'PTO').trim();
      const kind = normalizeKindServer_(rawType, '', callOffTypeSet);
      const type = kind === 'Call Offs' && !/\bcall\s*off\b/i.test(rawType)
        ? ('Call Offs - ' + rawType)
        : rawType;
      out.requests.push({
        date: effectiveDate,
        dateIso: dateIso,
        dateMdy: dateMdy,
        adjuster: adjuster,
        bucket: bucket,
        department: department,
        type: type,
        status: wfmNormalizeStatus_(entry.status),
        rawCell: String(entry.rawCell || ''),
        countsAgainstAvailability: countsAgainstAvailability(type, bucket, department),
        countsAgainstPto: countsAgainstPto(type, bucket, department, kind)
      });
    });

    out.allManagers = Array.from(allManagersSet).sort((a, b) => a.localeCompare(b));
    out.managerDepartments = Array.from(managerDepartmentSet).sort((a, b) => a.localeCompare(b));
    out.allAdjusters = Array.from(allAdjustersSet).sort((a, b) => a.localeCompare(b));
    out.teamAdjusters = out.allAdjusters.slice();
    out.buckets = Array.from(bucketSet).sort((a, b) => a.localeCompare(b));

    if (!isWfmUser && !out.currentManager.name) {
      out.error = 'Manager record not found for current user.';
    }
  } catch (e) {
    out.error = e && e.message ? e.message : String(e);
    Logger.log('[wfmBuildWfmManagerData_] Error: ' + out.error);
  }

  return out;
}

function wfmBuildWfmSummaryDataFast_() {
  const ss = getConfiguredSpreadsheet_();
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  const roleResult = getUserRole(email);
  if (typeof ptoAssertSiteAvailable_ === 'function') {
    ptoAssertSiteAvailable_({ email: email, roleResult: roleResult });
  }
  const isWfmUser = roleResult.role === 'WFM' || roleResult.role === 'ADMIN';

  const out = {
    currentManager: { email: email, name: isWfmUser ? 'WFM' : null, bucket: '' },
    buckets: [],
    allManagers: [],
    managerDepartments: [],
    holidays: [],
    companyHolidays: [],
    holidayBidDates: [],
    holidayBidOpenDates: [],
    requests: [],
    teamAdjusters: [],
    allAdjusters: [],
    timeOffTypes: {},
    occurrenceRules: {},
    availabilityCountingRules: { hasRules: false, rules: [] },
    managerParents: {},
    adjusterDepartments: {},
    adjusterScms: {},
    adjusterManagers: {},
    adjusterBuckets: {},
    inactiveAdjusters: {},
    error: null
  };

  try {
    const bucketSet = new Set();
    const allManagersSet = new Set();
    const managerDepartmentSet = new Set();
    const allAdjustersSet = new Set();

    const mgrValues = wfmReadSheetValues_(ss, WFMX_MANAGERS_TAB_());
    const adjValues = wfmReadSheetValues_(ss, WFMX_ADJUSTERS_TAB_());
    const holValues = wfmReadSheetValues_(ss, 'Holidays');
    const typeValues = wfmReadSheetValues_(ss, 'Time Off Types');
    const occValues = wfmReadSheetValues_(ss, 'Occurrences');

    const managerMeta = {}; // managerName -> { bucket, department, scm, email }
    const managerMetaNorm = {}; // normalized managerName -> { bucket, department, scm, email }

    if (mgrValues && mgrValues.length > 1) {
      const values = mgrValues;
      const headers = (values[0] || []).map(h => String(h || '').trim());
      const hmap = wfmHeaderMap_(headers);
      const iName = wfmHIndex_(hmap, ['Manager Name', 'Manager', 'Name', 'Employee']);
      const iScm = wfmHIndex_(hmap, ['SCM', 'Sr Manager', 'Sr. Manager', 'Senior Manager', 'Manager Manager', 'Managers Manager']);
      const iDept = wfmHIndex_(hmap, ['Department', 'Dept']);
      const iBucket = wfmHIndex_(hmap, ['Bucket', 'Team', 'Bucket/Team']);
      const iEmail = wfmHIndex_(hmap, ['Email', 'Work Email']);

      for (let r = 1; r < values.length; r++) {
        const row = values[r] || [];
        const managerName = String((iName != null ? row[iName] : row[0]) || '').trim();
        if (!managerName) continue;
        const scm = String((iScm != null ? row[iScm] : '') || '').trim();
        const department = String((iDept != null ? row[iDept] : '') || '').trim();
        const bucket = String((iBucket != null ? row[iBucket] : '') || '').trim();
        const managerEmail = String((iEmail != null ? row[iEmail] : '') || '').toLowerCase().trim();

        const managerRec = {
          bucket: bucket,
          department: department,
          scm: scm,
          email: managerEmail
        };
        managerMeta[managerName] = managerRec;
        managerMetaNorm[normalizePersonKey_(managerName)] = managerRec;
        out.managerParents[managerName] = scm;

        allManagersSet.add(managerName);
        if (department) managerDepartmentSet.add(department);
        if (bucket) bucketSet.add(bucket);
      }
    }

    if (!isWfmUser) {
      Object.keys(managerMeta).some(name => {
        const info = managerMeta[name];
        if (info.email && info.email === email) {
          out.currentManager.name = name;
          out.currentManager.bucket = info.bucket || '';
          return true;
        }
        return false;
      });
    }

    const adjusterBucketMap = {};
    if (adjValues && adjValues.length > 1) {
      const values = adjValues;
      const headers = (values[0] || []).map(h => String(h || '').trim());
      const hmap = wfmHeaderMap_(headers);
      const iAdj = wfmHIndex_(hmap, ['Adjuster', 'Employee', 'Name']);
      const iMgr = wfmHIndex_(hmap, ['Manager']);
      const iDept = wfmHIndex_(hmap, ['Department', 'Dept']);
      const iBucket = wfmHIndex_(hmap, ['Bucket', 'Team', 'Bucket/Team']);
      const iStatus = wfmHIndex_(hmap, ['Status', 'Employment Status', 'Roster Status', 'Active']);

      for (let r = 1; r < values.length; r++) {
        const row = values[r] || [];
        const adjusterName = String((iAdj != null ? row[iAdj] : row[0]) || '').trim();
        if (!adjusterName) continue;
        const managerName = String((iMgr != null ? row[iMgr] : '') || '').trim();
        const managerInfo = managerMeta[managerName] || managerMetaNorm[normalizePersonKey_(managerName)] || {};
        const department = String((iDept != null ? row[iDept] : '') || managerInfo.department || '').trim();
        const bucket = wfmResolveAdjusterBucketFromRow_(row, hmap, managerInfo.bucket || '');
        const scm = String(managerInfo.scm || '').trim();
        const inactive = (typeof ptoRosterRowIsInactive_ === 'function')
          ? ptoRosterRowIsInactive_(row, iStatus, headers[iStatus] || '')
          : false;

        adjusterBucketMap[adjusterName] = bucket;
        adjusterBucketMap[normalizePersonKey_(adjusterName)] = bucket;
        out.adjusterDepartments[adjusterName] = department || '';
        out.adjusterScms[adjusterName] = scm || '';
        out.adjusterManagers[adjusterName] = managerName || '';
        out.adjusterBuckets[adjusterName] = bucket || '';
        out.inactiveAdjusters[adjusterName] = !!inactive;
        if (!inactive) allAdjustersSet.add(adjusterName);
        if (bucket) bucketSet.add(bucket);
      }
    }

    if (holValues && holValues.length > 1) {
      const values = holValues.slice(1).map(r => (r || []).slice(0, 2));
      out.companyHolidays = values
        .map(r => r[1])
        .filter(Boolean)
        .map(v => new Date(v).toDateString());
    }
    out.holidays = (out.companyHolidays || []).slice();
    out.holidayBidDates = getHolidayBidDateStrings_(ss);
    out.holidayBidOpenDates = getHolidayBidOpenDateStrings_(ss);

    if (typeValues && typeValues.length > 1) {
      const values = typeValues;
      for (let r = 1; r < values.length; r++) {
        const row = values[r] || [];
        const type = String(row[0] || '').trim();
        if (!type) continue;
        if (!out.timeOffTypes[type]) out.timeOffTypes[type] = [];
        const set = new Set(out.timeOffTypes[type]);
        for (let c = 1; c < row.length; c++) {
          const subtype = String(row[c] || '').trim();
          if (subtype) set.add(subtype);
        }
        out.timeOffTypes[type] = Array.from(set);
      }
    }

    if (occValues && occValues.length > 1) {
      const values = occValues;
      for (let r = 1; r < values.length; r++) {
        const row = values[r] || [];
        const type = String(row[0] || '').trim();
        if (!type) continue;
        if (!out.occurrenceRules[type]) out.occurrenceRules[type] = [];
        const set = new Set(out.occurrenceRules[type]);
        for (let c = 1; c < row.length; c++) {
          const subtype = String(row[c] || '').trim();
          if (subtype) set.add(subtype);
        }
        out.occurrenceRules[type] = Array.from(set);
      }
    }

    const countsAgainstPtoCache = Object.create(null);
    const countsAgainstPto = function(rawType, bucket, department, kind) {
      const cacheKey = [
        String(rawType || ''),
        String(bucket || ''),
        String(department || ''),
        String(kind || '')
      ].join('|');
      if (Object.prototype.hasOwnProperty.call(countsAgainstPtoCache, cacheKey)) {
        return countsAgainstPtoCache[cacheKey];
      }
      const outValue = wfmCountsAgainstPtoUsed_(rawType, [], kind, {
        bucket: bucket,
        department: department,
        ss: ss,
        type: rawType
      });
      countsAgainstPtoCache[cacheKey] = !!outValue;
      return !!outValue;
    };

    const callOffTypeSet = wfmGetCallOffTypeSet_(ss);
    const summaryEntries = wfmGetIncomingEntriesByStatus_({
      statuses: ['Approved', 'Pending', 'Waitlisted'],
      includeRawCell: false
    });
    summaryEntries.forEach(entry => {
      const adjuster = String(entry.adjuster || '').trim();
      if (!adjuster) return;
      const bucket = String(adjusterBucketMap[adjuster] || adjusterBucketMap[normalizePersonKey_(adjuster)] || '').trim();
      const department = String((out.adjusterDepartments || {})[adjuster] || '').trim();
      const dateText = String(entry.dateText || '').trim();
      const dateIso = String(entry.dateIso || '').trim();
      const dateMdy = String(entry.dateMdy || '').trim();
      const effectiveDate = dateText || dateIso || dateMdy;
      if (!effectiveDate) return;
      const rawType = String(entry.type || 'PTO').trim();
      const kind = normalizeKindServer_(rawType, '', callOffTypeSet);
      const type = kind === 'Call Offs' && !/\bcall\s*off\b/i.test(rawType)
        ? ('Call Offs - ' + rawType)
        : rawType;
      out.requests.push({
        date: effectiveDate,
        dateIso: dateIso,
        dateMdy: dateMdy,
        adjuster: adjuster,
        bucket: bucket,
        department: department,
        type: type,
        status: wfmNormalizeStatus_(entry.status),
        countsAgainstPto: countsAgainstPto(type, bucket, department, kind)
      });
    });

    out.allManagers = Array.from(allManagersSet).sort((a, b) => a.localeCompare(b));
    out.managerDepartments = Array.from(managerDepartmentSet).sort((a, b) => a.localeCompare(b));
    out.allAdjusters = Array.from(allAdjustersSet).sort((a, b) => a.localeCompare(b));
    out.teamAdjusters = out.allAdjusters.slice();
    out.buckets = Array.from(bucketSet).sort((a, b) => a.localeCompare(b));

    if (!isWfmUser && !out.currentManager.name) {
      out.error = 'Manager record not found for current user.';
    }
  } catch (e) {
    out.error = e && e.message ? e.message : String(e);
    Logger.log('[wfmBuildWfmSummaryDataFast_] Error: ' + out.error);
  }

  return out;
}

function wfmParseIncomingRequestCell_(rawCell) {
  if (typeof ptoParseIncomingRequestEntries_ === 'function') {
    return ptoParseIncomingRequestEntries_(rawCell, '').map(function(entry) {
      return {
        date: String(entry.dateText || ''),
        dateIso: String(entry.dateIso || ''),
        type: String(entry.type || 'PTO').trim(),
        status: String(entry.status || '').trim()
      };
    });
  }
  if (!rawCell || typeof rawCell !== 'string' || !rawCell.includes('.')) return [];
  const entries = [];
  const text = String(rawCell).trim();
  const chunks = text.split('|').map(s => String(s || '').trim()).filter(Boolean);
  const source = chunks.length ? chunks : [text];
  source.forEach(chunk => {
    const payload = String(chunk || '').replace(/^[A-Za-z][A-Za-z'\-]*(?:\s+[A-Za-z][A-Za-z'\-]*)*\.(?=\d{1,2}\/\d{1,2}\/\d{4}\.)/, '');
    const full = payload.match(/^(\d{1,2}\/\d{1,2}\/\d{4})\.([^.]*)\.(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)(?:\.(.*))?$/i);
    if (full) {
      entries.push({
        date: wfmParseMdyDateToDateString_(full[1]),
        type: String(full[2] || '').trim(),
        status: wfmNormalizeStatus_(full[4])
      });
      return;
    }
    const legacy = payload.match(/^(\d{1,2}\/\d{1,2}\/\d{4})\.(Approved|Pending|Denied|Cancelled|Waitlist(?:ed)?\d*)\.(\d{1,2}\/\d{1,2}\/\d{4})$/i);
    if (legacy) {
      entries.push({
        date: wfmParseMdyDateToDateString_(legacy[1]),
        type: 'PTO',
        status: wfmNormalizeStatus_(legacy[2])
      });
    }
  });
  return entries;
}

function wfmNormalizeStatus_(value) {
  const v = String(value || '').trim().toLowerCase();
  if (v === 'approved') return 'Approved';
  if (v === 'approve') return 'Approved';
  if (v === 'pending') return 'Pending';
  if (v === 'denied') return 'Denied';
  if (v === 'deny') return 'Denied';
  if (v === 'waitlisted' || v === 'waitlist') return 'Waitlisted';
  if (/^waitlist(?:ed)?\d*$/.test(v)) return 'Waitlisted';
  if (v === 'cancelled' || v === 'canceled') return 'Cancelled';
  return String(value || '').trim();
}

function wfmParseMdyDateToDateString_(mdy) {
  const s = String(mdy || '').trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return new Date(s).toDateString();
  const mm = Number(m[1]);
  const dd = Number(m[2]);
  const yyyy = Number(m[3]);
  if (!mm || !dd || !yyyy) return new Date(s).toDateString();
  return new Date(yyyy, mm - 1, dd).toDateString();
}

function wfmParseDateInputLocal_(value) {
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

function wfmCancelCalendarRequest(payload) {
  wfmRequireRole_();
  const clientTxnId = ptoExtractClientTxnId_(payload, '');
  const ss = getConfiguredSpreadsheet_();
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');

  const adjusterName = String(payload && payload.adjusterName || '').trim();
  const requestDate = String(payload && payload.date || '').trim();
  if (!adjusterName || !requestDate) throw new Error('Adjuster and date are required.');

  const targetDateObj = wfmParseDateInputLocal_(requestDate);
  if (!targetDateObj) throw new Error('Invalid cancellation date.');
  const targetDate = targetDateObj.toDateString();
  if (!targetDate || targetDate === 'Invalid Date') throw new Error('Invalid cancellation date.');
  const targetIso = Utilities.formatDate(targetDateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const allData = wfmReadSheetValues_(ss, 'Incoming Requests');
  let rowIndex = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
    ? (Number(ptoResolveVerifiedIncomingRowIndex_(ss, adjusterName, { reqSheet: reqSheet }) || 0) - 1)
    : ((typeof ptoFindIncomingRowIndex_ === 'function') ? (ptoFindIncomingRowIndex_(ss, adjusterName) - 1) : -1);
  if (rowIndex < 0 || rowIndex >= allData.length) rowIndex = -1;
  if (rowIndex < 0) {
    for (let i = 0; i < allData.length; i++) {
      if (String(allData[i][0] || '').trim() === adjusterName) {
        rowIndex = i;
        break;
      }
    }
  }
  if (rowIndex < 0) throw new Error('Adjuster row not found in Incoming Requests.');

  const row = allData[rowIndex];
  const canonicalName = String((row && row[0]) || adjusterName).trim() || adjusterName;
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(reqSheet, rowIndex + 1, adjusterName);
  }
  let cancelled = false;
  let cancelledTypeDisplay = 'PTO';

  for (let c = 1; c < row.length; c++) {
    const raw = row[c];
    if (typeof raw !== 'string' || !raw.includes('.')) continue;
    if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(raw, canonicalName, wfmParseIncomingRequestCellDetailed_);
    }
    const entries = wfmParseIncomingRequestCellDetailed_(raw, canonicalName);
    if (!entries.length) continue;
    let changed = false;
    entries.forEach(function(entry) {
      const cellDateObj = wfmParseDateInputLocal_(entry.dateMdy);
      if (!cellDateObj) return;
      if (cellDateObj.toDateString() !== targetDate) return;
      if (!/^Approved$/i.test(String(entry.status || '').trim())) return;
      entry.status = 'Cancelled';
      cancelledTypeDisplay = String(entry.type || 'PTO').trim() || 'PTO';
      changed = true;
      cancelled = true;
    });
    if (!changed) continue;
    const rebuilt = wfmFormatIncomingRequestCellDetailed_(entries, canonicalName);
    if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(rebuilt, canonicalName, wfmParseIncomingRequestCellDetailed_);
    }
    reqSheet.getRange(rowIndex + 1, c + 1).setValue(rebuilt);
    break;
  }

  if (!cancelled) throw new Error('No approved request found for that adjuster/date.');
  ptoWriteAuditEvent_({
    action: 'calendar_request_cancelled',
    targetAdjuster: adjusterName,
    targetDate: requestDate,
    requestType: 'PTO',
    fromStatus: 'Approved',
    toStatus: 'Cancelled',
    source: 'wfm.wfmCancelCalendarRequest',
    context: { payload: payload || {} }
  });
  const cancelEmailRes = ptoSendCancelledManagerEmail_({
    ss: ss,
    source: 'wfm',
    adjusterName: adjusterName,
    leaveType: cancelledTypeDisplay,
    leaveTypeDisplay: cancelledTypeDisplay,
    dates: [targetDate],
    requestDetails: [{
      date: targetDate,
      leaveTypeDisplay: cancelledTypeDisplay
    }]
  });
  if (!cancelEmailRes || !cancelEmailRes.ok) {
    Logger.log('[wfmCancelCalendarRequest] Cancel email failed: ' + (cancelEmailRes && cancelEmailRes.message ? cancelEmailRes.message : 'unknown'));
  }
  wfmPromoteWaitlistedAfterCapacityChange_(ss);
  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmCancelApprovedRange');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  else wfmInvalidateDataCaches_();
  return ptoBuildWriteResponse_({
    ok: true,
    status: 'Cancelled',
    adjuster: adjusterName,
    date: targetDate,
    delta: {
      action: 'request_cancelled',
      adjuster: adjusterName,
      dateText: targetDate,
      status: 'Cancelled'
    },
    invalidateKeys: ['incoming_requests', 'wfm_calendar', 'pending_approvals']
  }, { clientTxnId: clientTxnId });
}

function wfmCancelRanges(payload) {
  wfmRequireRole_();
  const p = (payload && typeof payload === 'object') ? payload : {};
  const clientTxnId = ptoExtractClientTxnId_(p, '');
  const adjusterName = String(p.adjusterName || '').trim();
  const startDateRaw = String(p.startDate || '').trim();
  const endDateRaw = String(p.endDate || '').trim();
  const typeFilterRaw = String(p.type || '').trim();
  if (!adjusterName) throw new Error('Adjuster is required.');
  if (!startDateRaw || !endDateRaw) throw new Error('Start date and end date are required.');

  const startObj = wfmParseDateInputLocal_(startDateRaw);
  const endObj = wfmParseDateInputLocal_(endDateRaw);
  if (!startObj || !endObj) throw new Error('Invalid start date or end date.');
  const from = new Date(Math.min(startObj.getTime(), endObj.getTime()));
  const to = new Date(Math.max(startObj.getTime(), endObj.getTime()));
  from.setHours(0, 0, 0, 0);
  to.setHours(0, 0, 0, 0);
  const typeFilter = typeFilterRaw.toLowerCase();

  const ss = getConfiguredSpreadsheet_();
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const values = wfmReadSheetValues_(ss, 'Incoming Requests');
  let targetRow = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
    ? (Number(ptoResolveVerifiedIncomingRowIndex_(ss, adjusterName, { reqSheet: reqSheet }) || 0) - 1)
    : ((typeof ptoFindIncomingRowIndex_ === 'function') ? (ptoFindIncomingRowIndex_(ss, adjusterName) - 1) : -1);
  if (targetRow < 0 || targetRow >= values.length) targetRow = -1;
  if (targetRow < 0) {
    for (let r = 0; r < values.length; r++) {
      if (String((values[r] && values[r][0]) || '').trim() === adjusterName) {
        targetRow = r;
        break;
      }
    }
  }
  if (targetRow < 0) throw new Error('Adjuster row not found in Incoming Requests.');

  const inRange = function(d) {
    return d && !isNaN(d) && d >= from && d <= to;
  };
  const matchesType = function(entryType) {
    if (!typeFilter) return true;
    const full = String(entryType || '').trim().toLowerCase();
    const base = full.split(' - ')[0].trim();
    return full === typeFilter || base === typeFilter;
  };

  const cancelledDates = new Set();
  const cancelledTypes = new Set();
  const cancelledDetails = [];
  let cancelledCount = 0;
  let changedCells = 0;
  const row = values[targetRow] || [];
  const canonicalName = String(row[0] || adjusterName).trim() || adjusterName;
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(reqSheet, targetRow + 1, adjusterName);
  }
  let rowChanged = false;
  for (let c = 1; c < row.length; c++) {
    const raw = String(row[c] || '');
    if (!raw || raw.indexOf('.') < 0) continue;
    if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(raw, canonicalName, wfmParseIncomingRequestCellDetailed_);
    }
    const entries = wfmParseIncomingRequestCellDetailed_(raw, canonicalName);
    if (!entries.length) continue;
    let changed = false;
    entries.forEach(function(e) {
      const dt = wfmParseDateInputLocal_(e.dateMdy);
      if (!inRange(dt)) return;
      const status = String(e.status || '').trim().toLowerCase();
      const canCancel = (status === 'approved' || status === 'pending' || /^waitlist\d+$/i.test(String(e.status || '')));
      if (!canCancel) return;
      if (!matchesType(e.type)) return;
      e.status = 'Cancelled';
      changed = true;
      cancelledCount++;
      cancelledDates.add(dt.toDateString());
      const leaveTypeDisplay = String(e.type || '').trim() || 'PTO';
      cancelledTypes.add(leaveTypeDisplay);
      cancelledDetails.push({
        date: dt.toDateString(),
        leaveTypeDisplay: leaveTypeDisplay
      });
    });
    if (!changed) continue;
    row[c] = wfmFormatIncomingRequestCellDetailed_(entries, canonicalName);
    rowChanged = true;
    changedCells++;
  }
  if (rowChanged) {
    row[0] = canonicalName;
    if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
      ptoAssertIncomingRowMatchesAdjuster_(reqSheet, targetRow + 1, canonicalName);
    }
    if (typeof ptoAssertIncomingRowCellsMatchAdjuster_ === 'function') {
      ptoAssertIncomingRowCellsMatchAdjuster_(row, canonicalName, wfmParseIncomingRequestCellDetailed_);
    }
    reqSheet.getRange(targetRow + 1, 1, 1, row.length).setValues([row]);
  }

  if (!cancelledCount) {
    return ptoBuildWriteResponse_({ ok: false, message: 'No matching requests found to cancel.' }, { clientTxnId: clientTxnId });
  }

  const adjusterIndex = wfmBuildAdjusterIndex_(ss);
  const bucket = String(((adjusterIndex[normalizePersonKey_(adjusterName)] || {}).bucket) || '').trim();
  if (bucket) {
    cancelledDates.forEach(function(dstr) {
      const d = new Date(dstr);
      if (!isNaN(d)) promoteWaitlistedRequestsForBucketDate_(ss, reqSheet, bucket, d, []);
    });
  }

  const cancelledDateList = Array.from(cancelledDates).sort(function(a, b) { return new Date(a) - new Date(b); });
  const emailRes = ptoSendCancelledManagerEmail_({
    ss: ss,
    source: 'wfm',
    adjusterName: adjusterName,
    leaveType: Array.from(cancelledTypes)[0] || 'PTO',
    leaveTypeDisplay: typeFilterRaw || Array.from(cancelledTypes).join(', ') || 'All Types',
    dates: cancelledDateList,
    requestDetails: cancelledDetails
  });
  if (!emailRes || !emailRes.ok) {
    Logger.log('[wfmCancelRanges] Cancel email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
  }

  ptoWriteAuditEvent_({
    action: 'wfm_cancel_range',
    targetAdjuster: adjusterName,
    targetDate: Utilities.formatDate(from, Session.getScriptTimeZone(), 'yyyy-MM-dd') + '..' + Utilities.formatDate(to, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    requestType: typeFilterRaw || 'All Types',
    fromStatus: 'Approved/Pending/Waitlist',
    toStatus: 'Cancelled',
    source: 'wfm.wfmCancelRanges',
    context: {
      changedCells: changedCells,
      cancelledCount: cancelledCount,
      cancelledTypes: Array.from(cancelledTypes)
    }
  });

  if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') ptoInvalidateCachesAndRequestIndexes_('wfmSubmitCalendarRequest');
  else if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  else wfmInvalidateDataCaches_();
  return ptoBuildWriteResponse_({
    ok: true,
    cancelledCount: cancelledCount,
    changedCells: changedCells,
    adjuster: adjusterName,
    startDate: Utilities.formatDate(from, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    endDate: Utilities.formatDate(to, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    type: typeFilterRaw || '',
    dates: cancelledDateList,
    invalidateKeys: ['incoming_requests', 'wfm_calendar', 'pending_approvals']
  }, { clientTxnId: clientTxnId });
}

function wfmLoadCapacityRules_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  let sh = null;
  for (let i = 0; i < WFMX_CAPACITY_TAB_CANDIDATES_().length; i++) {
    sh = workbook.getSheetByName(WFMX_CAPACITY_TAB_CANDIDATES_()[i]);
    if (sh) break;
  }
  if (!sh || sh.getLastRow() < 2) return [];
  return wfmReadSheetValues_(workbook, sh.getName()).slice(1).map(r => (r || []).slice(0, 5)).filter(r => String(r[0] || '').trim() !== '');
}

function wfmPromoteWaitlistedAfterCapacityChange_(ss) {
  try {
    if (typeof promoteAllWaitlistedRequests_ !== 'function') return;
    const workbook = ss || getConfiguredSpreadsheet_();
    const rules = wfmLoadCapacityRules_(workbook);
    promoteAllWaitlistedRequests_(workbook, rules);
  } catch (e) {
    Logger.log('[wfmPromoteWaitlistedAfterCapacityChange_] Error: ' + (e && e.message ? e.message : e));
  }
}

function wfmSubmitCalendarRequest(payload) {
  const response = managerSubmitRequest(payload) || {};
  return ptoBuildWriteResponse_(Object.assign({}, response, {
    ok: response.ok !== false,
    invalidateKeys: ['incoming_requests', 'wfm_calendar', 'pending_approvals']
  }), payload || {});
}

function normalizeCallOffTypeToken_(value) {
  return String(value || '').toLowerCase().trim().replace(/\s+/g, ' ');
}

function wfmGetCallOffTypeSet_(ss) {
  const cache = CacheService.getScriptCache();
  const key = wfmCacheKey_('wfm_calloff_types_v1');
  const hit = cache.get(key);
  if (hit) {
    try { return new Set(JSON.parse(hit)); } catch (e) {}
  }

  const set = new Set();
  try {
    const values = wfmReadSheetValues_(ss, 'Call Off Types');
    if (values && values.length > 0) {
      for (let r = 0; r < values.length; r++) {
        for (let c = 0; c < values[r].length; c++) {
          const token = normalizeCallOffTypeToken_(values[r][c]);
          if (token) set.add(token);
        }
      }
    }
  } catch (e) {
    Logger.log('[wfmGetCallOffTypeSet_] Error: ' + (e && e.message ? e.message : e));
  }

  try { cache.put(key, JSON.stringify(Array.from(set)), 300); } catch (e) {}
  return set;
}

function normalizeKindServer_(rawType, rawSubtype, callOffTypeSet) {
  const t = String(rawType || '').trim().toLowerCase();
  const s = String(rawSubtype || '').trim().toLowerCase();
  const both = (t + ' ' + s).trim();
  const collapsed = both.replace(/[\s_.\/\-]+/g, '');
  const normalizedType = normalizeCallOffTypeToken_(rawType);
  const matchedCallOffType = Array.from(callOffTypeSet || []).some(token => token && normalizedType.includes(token));
  if (collapsed.includes('holidaybid')) return 'Holiday Bid';
  if (collapsed.includes('wed')) return 'WED Days';
  if (!collapsed || collapsed === 'pto') return 'PTO';
  if (collapsed.startsWith('calloff') || /\bcall\s*offs?\b/i.test(both) || matchedCallOffType) return 'Call Offs';
  if (collapsed.includes('leave') || /\bloa\b/i.test(both) || /\bfmla\b/i.test(both) || /\bprotected\b/i.test(both)) return 'Leave';
  return 'Other';
}

function normalizePersonKey_(name) {
  return String(name || '').toLowerCase().normalize('NFKC').replace(/[^a-z0-9]+/g, '').trim();
}

function normalizeBucketName_(s) {
  return String(s || '').normalize('NFKC').toLowerCase().replace(/\s+/g, '').replace(/[._\-\/\\()]/g, '');
}

function wfmGetBucketOptionList_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const options = [];
  const seen = new Set();
  const addBucketOption = function(value) {
    const bucket = String(value || '').trim();
    if (!bucket || bucket.toLowerCase() === 'all') return;
    const norm = normalizeBucketName_(bucket);
    if (!norm || seen.has(norm)) return;
    seen.add(norm);
    options.push(bucket);
  };
  const parsed = (typeof managerGetBucketCapacities_ === 'function')
    ? (managerGetBucketCapacities_(workbook) || {})
    : {};
  Object.keys(parsed || {}).forEach(function(key) {
    const bucket = String(key || '').trim();
    if (!bucket || bucket === '__norm' || bucket === '_GLOBAL') return;
    addBucketOption(bucket);
  });

  const sh = getFirstExistingSheet_(workbook, WFMX_CAPACITY_TAB_CANDIDATES_());
  if (sh && sh.getLastRow() >= 2) {
    const values = wfmReadSheetValues_(workbook, sh.getName());
    if (values && values.length > 1) {
      const headers = (values[0] || []).map(function(h) { return String(h || '').trim(); });
      const hmap = wfmHeaderMap_(headers);
      const iBucket = wfmHIndex_(hmap, ['Bucket', 'Team', 'Bucket/Team']);
      if (iBucket != null) {
        for (let r = 1; r < values.length; r++) {
          addBucketOption(values[r] && values[r][iBucket]);
        }
      }
    }
  }

  const managerIndex = wfmBuildManagerIndex_(workbook);
  Object.keys(managerIndex || {}).forEach(function(key) {
    addBucketOption(((managerIndex || {})[key] || {}).bucket);
  });

  const adjusterIndex = wfmBuildAdjusterIndex_(workbook);
  Object.keys(adjusterIndex || {}).forEach(function(key) {
    addBucketOption(((adjusterIndex || {})[key] || {}).bucket);
  });

  return options.sort(function(a, b) { return String(a).localeCompare(String(b)); });
}

function wfmAdjusterBucketOverrideHeaders_() {
  return ['Bucket Override', 'BucketOverride'];
}

function wfmResolveAdjusterBucketFromRow_(row, hmap, managerBucket) {
  const values = Array.isArray(row) ? row : [];
  const headers = hmap || {};
  const iOverride = wfmHIndex_(headers, wfmAdjusterBucketOverrideHeaders_());
  const iBucket = wfmHIndex_(headers, ['Bucket', 'Team', 'Bucket/Team']);
  const overrideBucket = String((iOverride != null ? values[iOverride] : '') || '').trim();
  const legacyBucket = String((iBucket != null ? values[iBucket] : '') || '').trim();
  return String(overrideBucket || legacyBucket || managerBucket || '').trim();
}

function wfmReadStoredAdjusterBucketOverride_(row, hmap) {
  const values = Array.isArray(row) ? row : [];
  const headers = hmap || {};
  const iOverride = wfmHIndex_(headers, wfmAdjusterBucketOverrideHeaders_());
  return String((iOverride != null ? values[iOverride] : '') || '').trim();
}

function wfmEnsureAdjusterBucketOverrideColumn_(sheet) {
  const sh = sheet;
  if (!sh) return { added: false, header: 'Bucket Override', col: -1 };
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const hmap = wfmHeaderMap_(headers);
  let idx = wfmHIndex_(hmap, wfmAdjusterBucketOverrideHeaders_());
  if (idx != null && idx >= 0) {
    return { added: false, header: String(headers[idx] || 'Bucket Override').trim() || 'Bucket Override', col: idx };
  }
  const header = 'Bucket Override';
  sh.getRange(1, lastCol + 1).setValue(header);
  return { added: true, header: header, col: lastCol };
}

function wfmEnsureAdjusterFinalWrittenWarningHeader_(sheet) {
  const sh = sheet;
  if (!sh) return { renamed: false, header: '', col: -1 };
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const idx = wfmHeaderIndexByAliases_(headers, wfmFinalWrittenWarningHeaderAliases_());
  if (idx < 0) return { renamed: false, header: '', col: -1 };
  const current = String(headers[idx] || '').trim();
  const target = WFMX_FINAL_WRITTEN_WARNING_SHEET_HEADER_();
  if (current === target) return { renamed: false, header: target, col: idx };
  sh.getRange(1, idx + 1).setValue(target);
  return { renamed: true, header: target, col: idx };
}

function wfmHeaderIndexByAliases_(headers, aliases) {
  const hmap = wfmHeaderMap_(headers || []);
  const idx = wfmHIndex_(hmap, aliases || []);
  return idx == null ? -1 : idx;
}

function wfmResolveHeaderNameByAliases_(headers, aliases) {
  const idx = wfmHeaderIndexByAliases_(headers, aliases);
  if (idx < 0) return '';
  return String((headers || [])[idx] || '').trim();
}

function wfmRosterDisplayHeaderName_(sheetName, headerName) {
  const raw = String(headerName || '').trim();
  if (String(sheetName || '').trim() === WFMX_ADJUSTERS_TAB_() && wfmHeaderIndexByAliases_([raw], wfmFinalWrittenWarningHeaderAliases_()) >= 0) {
    return WFMX_FINAL_WRITTEN_WARNING_DISPLAY_HEADER_();
  }
  return raw;
}

function wfmDisplayCheckboxHeaders_(sheetName, headers) {
  const seen = {};
  return (headers || []).map(header => wfmRosterDisplayHeaderName_(sheetName, header)).filter(header => {
    const key = wfmNormKey_(header);
    if (seen[key]) return false;
    seen[key] = true;
    return true;
  });
}

function wfmNormalizeRosterInputObject_(sheetName, obj, headers) {
  const out = Object.assign({}, obj || {});
  if (String(sheetName || '').trim() !== WFMX_ADJUSTERS_TAB_()) return out;
  const actualHeader = wfmResolveHeaderNameByAliases_(headers, wfmFinalWrittenWarningHeaderAliases_());
  const displayHeader = WFMX_FINAL_WRITTEN_WARNING_DISPLAY_HEADER_();
  if (!actualHeader) return out;
  if (Object.prototype.hasOwnProperty.call(out, displayHeader) && !Object.prototype.hasOwnProperty.call(out, actualHeader)) {
    out[actualHeader] = out[displayHeader];
  }
  return out;
}

function wfmBuildAdjusterIndex_(ss) {
  const out = {};
  const sh = ss.getSheetByName(WFMX_ADJUSTERS_TAB_());
  if (!sh || sh.getLastRow() < 2) return out;

  const values = wfmReadSheetValues_(ss, WFMX_ADJUSTERS_TAB_());
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const hmap = wfmHeaderMap_(headers);

  const iAdj = wfmHIndex_(hmap, ['Adjuster', 'Employee', 'Name']);
  const iMgr = wfmHIndex_(hmap, ['Manager']);
  const iDept = wfmHIndex_(hmap, ['Department', 'Dept']);
  const managerIndex = wfmBuildManagerIndex_(ss);

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const name = String((iAdj != null ? row[iAdj] : row[0]) || '').trim();
    if (!name) continue;
    const managerName = String((iMgr != null ? row[iMgr] : '') || '').trim();
    const managerBucket = String((((managerIndex || {})[normalizePersonKey_(managerName)] || {}).bucket) || '').trim();
    out[normalizePersonKey_(name)] = {
      name: name,
      manager: managerName,
      bucket: wfmResolveAdjusterBucketFromRow_(row, hmap, managerBucket),
      department: String((iDept != null ? row[iDept] : '') || '').trim(),
    };
  }
  return out;
}

function wfmBuildManagerIndex_(ss) {
  const out = {};
  const sh = ss.getSheetByName(WFMX_MANAGERS_TAB_());
  if (!sh || sh.getLastRow() < 2) return out;

  const values = wfmReadSheetValues_(ss, WFMX_MANAGERS_TAB_());
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const hmap = wfmHeaderMap_(headers);

  const iMgr = wfmHIndex_(hmap, ['Manager Name', 'Manager', 'Name']);
  const iScm = wfmHIndex_(hmap, ['SCM', 'Sr. Manager', 'Senior Manager', 'Sr Manager']);
  const iDept = wfmHIndex_(hmap, ['Department', 'Dept']);
  const iBucket = wfmHIndex_(hmap, ['Bucket', 'Team', 'Bucket/Team']);

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const name = String((iMgr != null ? row[iMgr] : row[0]) || '').trim();
    if (!name) continue;
    out[normalizePersonKey_(name)] = {
      scm: String((iScm != null ? row[iScm] : '') || '').trim(),
      department: String((iDept != null ? row[iDept] : '') || '').trim(),
      bucket: String((iBucket != null ? row[iBucket] : '') || '').trim(),
    };
  }
  return out;
}

function wfmInterpretState_(raw) {
  const v = String(raw || '').trim().toLowerCase();
  if (!v) return 'pending';
  if (v.includes('approved')) return 'approved';
  if (v.includes('denied') || v.includes('rejected')) return 'denied';
  if (v.includes('waitlist')) return 'waitlisted';
  if (v.includes('pending')) return 'pending';
  return 'pending';
}

function wfmDateToISO_(v) {
  const d = wfmAsDate_(v);
  return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '';
}

function wfmAsDate_(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number') {
    const excelEpoch = new Date(Date.UTC(1899, 11, 30));
    return new Date(excelEpoch.getTime() + Math.round(v * 86400000));
  }
  const s = String(v || '').trim();
  if (!s) return null;
  const parsed = new Date(s);
  if (!isNaN(parsed)) return parsed;
  return null;
}

function wfmHeaderMap_(headers) {
  const map = {};
  headers.forEach((h, i) => { map[wfmNormKey_(h)] = i; });
  return map;
}

function wfmHIndex_(hmap, names) {
  for (let i = 0; i < names.length; i++) {
    const idx = hmap[wfmNormKey_(names[i])];
    if (idx != null) return idx;
  }
  return null;
}

function wfmNormKey_(k) {
  return String(k || '').normalize('NFKC').replace(/\s+/g, '').replace(/[._\-\/\\]/g, '').toLowerCase();
}

function wfmStringifyCell_(v) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (v == null) return '';
  return String(v);
}

function wfmToBoolean_(v) {
  if (typeof v === 'boolean') return v;
  const s = String(v == null ? '' : v).trim().toLowerCase();
  if (!s) return false;
  return s === 'true' || s === 'yes' || s === 'y' || s === '1' || s === 'checked';
}

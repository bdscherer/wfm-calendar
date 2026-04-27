/* PerformanceIndexes.gs - Fast request write engine and async side effects */

function PTO_FAST_REQUEST_FLAG_KEY_() { return 'UseFastRequestWritesV1'; }
function PTO_FAST_REQUEST_ROW_INDEX_SHEET_() { return 'Request Row Index'; }
function PTO_FAST_REQUEST_DAILY_INDEX_SHEET_() { return 'Request Daily Index'; }
function PTO_FAST_REQUEST_TOTALS_SHEET_() { return 'Request Adjuster Totals'; }
function PTO_FAST_REQUEST_ENTRY_INDEX_SHEET_() { return 'Request Entry Index'; }
function PTO_FAST_REQUEST_QUEUE_SHEET_() { return 'Request Async Queue'; }
function PTO_FAST_REQUEST_STATE_SHEET_() { return 'Request Index State'; }
function PTO_FAST_REQUEST_LAYOUT_VERSION_() { return 'packed_v1'; }
function PTO_FAST_REQUEST_LAYOUT_STATE_KEY_() { return 'incoming_layout_version'; }
function PTO_FAST_REQUEST_LAYOUT_BACKUP_KEY_() { return 'incoming_layout_backup_sheet'; }
function PTO_FAST_REQUEST_SEGMENT_MAX_CHARS_() { return 8000; }
function PTO_FAST_REQUEST_SEGMENT_MAX_ENTRIES_() { return 120; }

function ptoFastRequestSupportSpecs_() {
  return [
    {
      name: PTO_FAST_REQUEST_ROW_INDEX_SHEET_(),
      headers: ['adjuster_key', 'adjuster_name', 'row_num', 'next_free_col', 'tail_col', 'tail_entry_count', 'tail_length', 'updated_at_iso']
    },
    {
      name: PTO_FAST_REQUEST_DAILY_INDEX_SHEET_(),
      headers: ['bucket_key', 'date_iso', 'held_units', 'waitlist_max_rank', 'half_day_am_units', 'half_day_pm_units', 'updated_at_iso']
    },
    {
      name: PTO_FAST_REQUEST_TOTALS_SHEET_(),
      headers: ['adjuster_key', 'year', 'approved_pto_units', 'approved_any_units', 'updated_at_iso']
    },
    {
      name: PTO_FAST_REQUEST_ENTRY_INDEX_SHEET_(),
      headers: ['entry_key', 'adjuster_key', 'adjuster_name', 'date_iso', 'date_mdy', 'type', 'submitted_mdy', 'status_norm', 'raw_status', 'row_num', 'col_num', 'entry_index', 'active_flag', 'updated_at_iso']
    },
    {
      name: PTO_FAST_REQUEST_QUEUE_SHEET_(),
      headers: ['job_id', 'job_type', 'status', 'payload_json', 'attempt_count', 'next_run_at_iso', 'last_error']
    },
    {
      name: PTO_FAST_REQUEST_STATE_SHEET_(),
      headers: ['key', 'value']
    }
  ];
}

function ptoFastRequestRelevantSheetNames_() {
  return new Set([
    'incoming requests',
    'adjusters',
    'managers',
    'bucket capacity',
    'bucketcapacity',
    'configuration',
    'holidays',
    'occurrences',
    'time off types',
    'adjuster leave rules',
    'availability counting rules',
    'call off types'
  ]);
}

function ptoFastRequestNowIso_() {
  return new Date().toISOString();
}

function ptoFastRequestSupportMemo_() {
  const root = (typeof ptoExecMemo_ === 'function')
    ? ptoExecMemo_()
    : {};
  if (!root.fastRequestSupport || typeof root.fastRequestSupport !== 'object') {
    root.fastRequestSupport = {
      sheetStateByKey: Object.create(null),
      derivedByKey: Object.create(null),
      supportSheetsByWorkbook: Object.create(null)
    };
  }
  if (!root.fastRequestSupport.supportSheetsByWorkbook) {
    root.fastRequestSupport.supportSheetsByWorkbook = Object.create(null);
  }
  return root.fastRequestSupport;
}

function ptoFastRequestSupportSheetMemoPrefix_(sheet) {
  const sh = sheet || null;
  if (!sh || typeof sh.getName !== 'function') return '';
  const workbook = (typeof sh.getParent === 'function') ? sh.getParent() : null;
  const workbookId = (workbook && typeof workbook.getId === 'function')
    ? String(workbook.getId() || '').trim()
    : '';
  return [workbookId, String(sh.getName() || '').trim(), ''].join('|');
}

function ptoFastRequestSupportSheetMemoKey_(sheet, suffix) {
  return ptoFastRequestSupportSheetMemoPrefix_(sheet) + String(suffix || '').trim();
}

function ptoFastRequestClearSupportSheetMemo_(sheet) {
  const prefix = ptoFastRequestSupportSheetMemoPrefix_(sheet);
  if (!prefix) return;
  const memo = ptoFastRequestSupportMemo_();
  Object.keys(memo.sheetStateByKey || {}).forEach(function(key) {
    if (key.indexOf(prefix) === 0) delete memo.sheetStateByKey[key];
  });
  Object.keys(memo.derivedByKey || {}).forEach(function(key) {
    if (key.indexOf(prefix) === 0) delete memo.derivedByKey[key];
  });
}

function ptoFastRequestSupportSheetState_(sheet, keyIndexes) {
  const sh = sheet || null;
  if (!sh) return null;
  const indexes = Array.isArray(keyIndexes) ? keyIndexes.map(function(idx) { return Number(idx); }) : [];
  const memo = ptoFastRequestSupportMemo_();
  const memoKey = ptoFastRequestSupportSheetMemoKey_(sh, 'state:' + indexes.join(','));
  if (memo.sheetStateByKey[memoKey]) return memo.sheetStateByKey[memoKey];
  const values = ptoReadSheetValuesDirect_(sh);
  const makeKey = function(row) {
    return indexes.map(function(idx) {
      return String((row && row[idx]) || '').trim();
    }).join('|');
  };
  const rowNumByKey = Object.create(null);
  for (let r = 1; r < values.length; r++) {
    const rowKey = makeKey(values[r]);
    if (rowKey && !Object.prototype.hasOwnProperty.call(rowNumByKey, rowKey)) {
      rowNumByKey[rowKey] = r + 1;
    }
  }
  const state = {
    sheet: sh,
    values: values,
    width: Math.max(Number(sh.getLastColumn() || 0), 1),
    keyIndexes: indexes,
    makeKey: makeKey,
    rowNumByKey: rowNumByKey
  };
  memo.sheetStateByKey[memoKey] = state;
  return state;
}

function ptoFastRequestWriteRowGroups_(sheet, width, updates) {
  const sh = sheet || null;
  const rowWidth = Math.max(Number(width || 0), 1);
  const list = Array.isArray(updates) ? updates.slice() : [];
  if (!sh || !list.length) return;
  list.sort(function(a, b) { return Number(a.rowNum || 0) - Number(b.rowNum || 0); });
  let groupStart = 0;
  let groupRows = [];
  let lastRowNum = 0;
  const flushGroup = function() {
    if (!(groupStart > 0) || !groupRows.length) return;
    sh.getRange(groupStart, 1, groupRows.length, rowWidth).setValues(groupRows);
    groupStart = 0;
    groupRows = [];
    lastRowNum = 0;
  };
  for (let i = 0; i < list.length; i++) {
    const update = list[i] || {};
    const rowNum = Number(update.rowNum || 0);
    if (!(rowNum > 1)) continue;
    if (!(groupStart > 0)) {
      groupStart = rowNum;
      groupRows = [update.row];
      lastRowNum = rowNum;
      continue;
    }
    if (rowNum === lastRowNum + 1) {
      groupRows.push(update.row);
      lastRowNum = rowNum;
      continue;
    }
    flushGroup();
    groupStart = rowNum;
    groupRows = [update.row];
    lastRowNum = rowNum;
  }
  flushGroup();
}

function ptoFastRequestStateValue_(ss, key, fallback) {
  const valueKey = String(key || '').trim();
  if (!valueKey) return fallback;
  const state = ptoFastRequestStateMap_(ss || getConfiguredSpreadsheet_());
  if (!Object.prototype.hasOwnProperty.call(state, valueKey)) return fallback;
  return state[valueKey];
}

function ptoFastRequestIncomingLayoutVersion_(ss) {
  return String(
    ptoFastRequestStateValue_(ss || getConfiguredSpreadsheet_(), PTO_FAST_REQUEST_LAYOUT_STATE_KEY_(), '')
    || ''
  ).trim();
}

function ptoFastRequestIncomingLayoutIsPacked_(ss) {
  return ptoFastRequestIncomingLayoutVersion_(ss || getConfiguredSpreadsheet_()) === PTO_FAST_REQUEST_LAYOUT_VERSION_();
}

function ptoFastRequestSerializeEntry_(entry, defaultAdjuster) {
  const row = (entry && typeof entry === 'object') ? entry : {};
  const adjuster = String(row.adjuster || defaultAdjuster || '').trim();
  if (typeof ptoFormatIncomingRequestEntryForWrite_ === 'function') {
    return ptoFormatIncomingRequestEntryForWrite_(row, adjuster);
  }
  const dateMdy = String(row.dateMdy || '').trim();
  const type = String(row.type || 'PTO').trim() || 'PTO';
  const submittedMdy = String(row.submittedMdy || '').trim();
  const status = String(row.rawStatus || row.status || '').trim();
  const srDirectorName = String(row.srDirectorName || '').trim();
  const srSuffix = (status.toLowerCase() === 'approved' && srDirectorName) ? ('.' + srDirectorName) : '';
  return [adjuster, dateMdy, type, submittedMdy, status].join('.') + srSuffix;
}

function ptoFastRequestSegmentCanAccept_(serializedEntries, nextSerialized) {
  const current = Array.isArray(serializedEntries) ? serializedEntries : [];
  const incoming = String(nextSerialized || '').trim();
  if (!incoming) return false;
  if (!current.length) {
    return incoming.length <= PTO_FAST_REQUEST_SEGMENT_MAX_CHARS_();
  }
  const nextLength = current.join(' | ').length + 3 + incoming.length;
  return nextLength <= PTO_FAST_REQUEST_SEGMENT_MAX_CHARS_()
    && (current.length + 1) <= PTO_FAST_REQUEST_SEGMENT_MAX_ENTRIES_();
}

function ptoFastRequestPackSerializedEntries_(serializedEntries) {
  const entries = Array.isArray(serializedEntries) ? serializedEntries.map(function(v) {
    return String(v || '').trim();
  }).filter(Boolean) : [];
  const out = [];
  let current = [];
  const flushCurrent = function() {
    if (!current.length) return;
    out.push(current.join(' | '));
    current = [];
  };
  for (let i = 0; i < entries.length; i++) {
    const serialized = entries[i];
    if (!ptoFastRequestSegmentCanAccept_(current, serialized)) flushCurrent();
    current.push(serialized);
  }
  flushCurrent();
  return out;
}

function ptoFastRequestRepackRowSegments_(canonicalAdjuster, rowValues) {
  const row = Array.isArray(rowValues) ? rowValues : [];
  const adjuster = String(canonicalAdjuster || row[0] || '').trim();
  const out = [];
  let pendingSerialized = [];
  const flushPending = function() {
    if (!pendingSerialized.length) return;
    const packed = ptoFastRequestPackSerializedEntries_(pendingSerialized);
    for (let i = 0; i < packed.length; i++) out.push(packed[i]);
    pendingSerialized = [];
  };
  for (let c = 1; c < row.length; c++) {
    const raw = String(row[c] == null ? '' : row[c]).trim();
    if (!raw) continue;
    const parsed = (typeof ptoParseIncomingRequestEntries_ === 'function')
      ? ptoParseIncomingRequestEntries_(raw, adjuster)
      : [];
    if (!parsed.length) {
      flushPending();
      out.push(raw);
      continue;
    }
    for (let i = 0; i < parsed.length; i++) {
      pendingSerialized.push(ptoFastRequestSerializeEntry_(parsed[i], adjuster));
    }
  }
  flushPending();
  return out;
}

function ptoFastRequestCollectSerializedEntriesFromRow_(canonicalAdjuster, rowValues) {
  const row = Array.isArray(rowValues) ? rowValues : [];
  const adjuster = String(canonicalAdjuster || row[0] || '').trim();
  const serialized = [];
  for (let c = 1; c < row.length; c++) {
    const raw = String(row[c] == null ? '' : row[c]).trim();
    if (!raw) continue;
    const parsed = (typeof ptoParseIncomingRequestEntries_ === 'function')
      ? ptoParseIncomingRequestEntries_(raw, adjuster)
      : [];
    for (let i = 0; i < parsed.length; i++) {
      serialized.push(ptoFastRequestSerializeEntry_(parsed[i], adjuster));
    }
  }
  return serialized;
}

function ptoFastRequestReadTailMetaFromRow_(rowValues) {
  const row = Array.isArray(rowValues) ? rowValues : [];
  let tailCol = 0;
  let tailEntryCount = 0;
  let tailLength = 0;
  for (let c = 1; c < row.length; c++) {
    const raw = String(row[c] == null ? '' : row[c]).trim();
    if (!raw) continue;
    tailCol = c + 1;
    tailLength = raw.length;
    const parsed = (typeof ptoParseIncomingRequestEntries_ === 'function')
      ? ptoParseIncomingRequestEntries_(raw, String(row[0] || '').trim())
      : [];
    tailEntryCount = parsed.length;
  }
  return {
    nextFreeCol: tailCol > 0 ? (tailCol + 1) : 2,
    tailCol: tailCol,
    tailEntryCount: tailEntryCount,
    tailLength: tailLength
  };
}

function ptoFastRequestBuildPackedIncomingValues_(incomingValues) {
  const values = Array.isArray(incomingValues) ? incomingValues : [];
  const rows = [];
  let maxSegments = 0;
  for (let r = 0; r < values.length; r++) {
    const sourceRow = values[r] || [];
    const adjuster = String(sourceRow[0] || '').trim();
    if (!adjuster) continue;
    if (r === 0 && ptoFastRequestNormalizeAdjusterKey_(adjuster) === 'adjuster') continue;
    const packedSegments = ptoFastRequestPackSerializedEntries_(
      ptoFastRequestCollectSerializedEntriesFromRow_(adjuster, sourceRow)
    );
    maxSegments = Math.max(maxSegments, packedSegments.length);
    rows.push([adjuster].concat(packedSegments));
  }
  const header = ['Adjuster'];
  for (let i = 0; i < maxSegments; i++) header.push('Segment ' + (i + 1));
  return [header].concat(rows);
}

function ptoFastRequestMatrixEquals_(left, right) {
  const a = Array.isArray(left) ? left : [];
  const b = Array.isArray(right) ? right : [];
  if (a.length !== b.length) return false;
  for (let r = 0; r < a.length; r++) {
    const rowA = Array.isArray(a[r]) ? a[r] : [];
    const rowB = Array.isArray(b[r]) ? b[r] : [];
    if (rowA.length !== rowB.length) return false;
    for (let c = 0; c < rowA.length; c++) {
      if (String(rowA[c] == null ? '' : rowA[c]) !== String(rowB[c] == null ? '' : rowB[c])) return false;
    }
  }
  return true;
}

function ptoFastRequestCountSequence_(items) {
  const counts = Object.create(null);
  (Array.isArray(items) ? items : []).forEach(function(item) {
    const token = String(item || '').trim();
    if (!token) return;
    counts[token] = Number(counts[token] || 0) + 1;
  });
  return counts;
}

function ptoFastRequestAppendMissingSequenceItems_(target, source) {
  const out = Array.isArray(target) ? target.slice() : [];
  const counts = ptoFastRequestCountSequence_(out);
  const sourceCounts = ptoFastRequestCountSequence_(source);
  let added = 0;
  (Array.isArray(source) ? source : []).forEach(function(item) {
    const token = String(item || '').trim();
    if (!token) return;
    const sourceCount = Number(sourceCounts[token] || 0);
    if (Number(counts[token] || 0) < sourceCount) {
      out.push(token);
      counts[token] = Number(counts[token] || 0) + 1;
      added++;
    }
  });
  return {
    items: out,
    added: added
  };
}

function ptoFastRequestCollectIncomingSheetState_(incomingValues) {
  const values = Array.isArray(incomingValues) ? incomingValues : [];
  const out = {
    order: [],
    byKey: Object.create(null)
  };
  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;
    if (r === 0 && ptoFastRequestNormalizeAdjusterKey_(adjuster) === 'adjuster') continue;
    const adjusterKey = ptoFastRequestNormalizeAdjusterKey_(adjuster);
    if (!adjusterKey) continue;
    if (!out.byKey[adjusterKey]) {
      out.byKey[adjusterKey] = {
        adjusterKey: adjusterKey,
        adjusterName: adjuster,
        serializedEntries: [],
        rawCells: []
      };
      out.order.push(adjusterKey);
    }
    const rec = out.byKey[adjusterKey];
    if (!String(rec.adjusterName || '').trim()) rec.adjusterName = adjuster;
    for (let c = 1; c < row.length; c++) {
      const raw = String(row[c] == null ? '' : row[c]).trim();
      if (!raw) continue;
      const parsed = (typeof ptoParseIncomingRequestEntries_ === 'function')
        ? ptoParseIncomingRequestEntries_(raw, rec.adjusterName || adjuster)
        : [];
      if (!parsed.length) {
        rec.rawCells.push(raw);
        continue;
      }
      for (let i = 0; i < parsed.length; i++) {
        rec.serializedEntries.push(ptoFastRequestSerializeEntry_(parsed[i], rec.adjusterName || adjuster));
      }
    }
  }
  return out;
}

function ptoFastRequestAssertIncomingReplacementPreservesData_(currentValues, nextValues) {
  const before = ptoFastRequestCollectIncomingSheetState_(currentValues);
  const after = ptoFastRequestCollectIncomingSheetState_(nextValues);
  before.order.forEach(function(key) {
    if (!after.byKey[key]) {
      throw new Error('Incoming Requests replacement would remove adjuster row ' + String((before.byKey[key] || {}).adjusterName || key) + '. Write blocked.');
    }
  });
  const countTokens = function(state) {
    const counts = Object.create(null);
    (state.order || []).forEach(function(key) {
      const rec = state.byKey[key] || {};
      (rec.serializedEntries || []).forEach(function(item) {
        const token = 'entry:' + String(item || '').trim();
        if (!token.replace(/^entry:/, '')) return;
        counts[token] = Number(counts[token] || 0) + 1;
      });
      (rec.rawCells || []).forEach(function(item) {
        const token = 'raw:' + String(item || '').trim();
        if (!token.replace(/^raw:/, '')) return;
        counts[token] = Number(counts[token] || 0) + 1;
      });
    });
    return counts;
  };
  const beforeCounts = countTokens(before);
  const afterCounts = countTokens(after);
  Object.keys(beforeCounts).forEach(function(token) {
    if (Number(afterCounts[token] || 0) < Number(beforeCounts[token] || 0)) {
      throw new Error('Incoming Requests replacement would remove existing request data. Write blocked.');
    }
  });
  return true;
}

function ptoFastRequestBuildMergedIncomingValues_(currentValues, backupValues) {
  const currentState = ptoFastRequestCollectIncomingSheetState_(currentValues);
  const backupState = ptoFastRequestCollectIncomingSheetState_(backupValues);
  const order = currentState.order.slice();
  backupState.order.forEach(function(key) {
    if (order.indexOf(key) < 0) order.push(key);
  });
  const rows = [];
  let maxSegments = 0;
  let addedSerializedCount = 0;
  order.forEach(function(key) {
    const live = currentState.byKey[key] || {
      adjusterName: '',
      serializedEntries: []
    };
    const backup = backupState.byKey[key] || {
      adjusterName: '',
      serializedEntries: []
    };
    const adjusterName = String(live.adjusterName || backup.adjusterName || '').trim();
    if (!adjusterName) return;
    const mergedSerialized = ptoFastRequestAppendMissingSequenceItems_(live.serializedEntries, backup.serializedEntries);
    addedSerializedCount += Number(mergedSerialized.added || 0);
    const packedSegments = ptoFastRequestPackSerializedEntries_(mergedSerialized.items);
    const row = [adjusterName].concat(packedSegments);
    maxSegments = Math.max(maxSegments, Math.max(0, row.length - 1));
    rows.push(row);
  });
  const header = ['Adjuster'];
  for (let i = 0; i < maxSegments; i++) header.push('Segment ' + (i + 1));
  const values = [header].concat(rows.map(function(row) {
    const outRow = row.slice();
    while (outRow.length < header.length) outRow.push('');
    return outRow;
  }));
  return {
    values: values,
    addedSerializedCount: addedSerializedCount,
    addedRawCount: 0,
    addedEntryCount: addedSerializedCount
  };
}

function ptoFastRequestImportBackupIntoIncomingRequests_(ss, backupSheetName, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const opts = (options && typeof options === 'object') ? options : {};
  const requestedName = String(backupSheetName || '').trim();
  const resolvedName = requestedName || String(ptoFastRequestStateValue_(workbook, PTO_FAST_REQUEST_LAYOUT_BACKUP_KEY_(), '') || '').trim();
  if (!resolvedName) {
    return { ok: true, changed: false, skipped: true, reason: 'no_backup_sheet' };
  }
  const importedName = String(ptoFastRequestStateValue_(workbook, 'incoming_layout_backup_imported_sheet', '') || '').trim();
  if (!opts.force && importedName && importedName === resolvedName) {
    return { ok: true, changed: false, skipped: true, reason: 'already_imported', sheetName: resolvedName };
  }
  const backupSheet = workbook.getSheetByName(resolvedName);
  if (!backupSheet) {
    if (opts.throwIfMissing) throw new Error('Incoming Requests backup sheet not found: ' + resolvedName);
    return { ok: true, changed: false, skipped: true, reason: 'missing_backup_sheet', sheetName: resolvedName };
  }
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const currentValues = ptoReadSheetValuesDirect_(reqSheet);
  const backupValues = ptoReadSheetValuesDirect_(backupSheet);
  const merged = ptoFastRequestBuildMergedIncomingValues_(currentValues, backupValues);
  const changed = !ptoFastRequestMatrixEquals_(currentValues, merged.values);
  if (changed) {
    ptoFastRequestReplaceSheetValues_(reqSheet, merged.values);
  }
  ptoFastRequestWriteStatePatch_(workbook, {
    incoming_layout_backup_sheet: resolvedName,
    incoming_layout_backup_imported_sheet: resolvedName,
    incoming_layout_backup_imported_at_iso: ptoFastRequestNowIso_(),
    incoming_layout_backup_added_entries: String(Number(merged.addedEntryCount || 0))
  });
  return {
    ok: true,
    changed: changed,
    sheetName: resolvedName,
    addedSerializedCount: Number(merged.addedSerializedCount || 0),
    addedRawCount: Number(merged.addedRawCount || 0),
    addedEntryCount: Number(merged.addedEntryCount || 0),
    rowCount: Math.max(0, merged.values.length - 1),
    segmentColumns: Math.max(0, ((merged.values[0] || []).length - 1))
  };
}

function ptoFastRequestUniqueSheetName_(ss, baseName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const base = String(baseName || '').trim() || 'Sheet';
  if (!workbook.getSheetByName(base)) return base;
  for (let i = 2; i < 1000; i++) {
    const candidate = base + ' ' + i;
    if (!workbook.getSheetByName(candidate)) return candidate;
  }
  return base + ' ' + Date.now();
}

function ptoFastRequestBackupIncomingRequests_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const existingName = String(ptoFastRequestStateValue_(workbook, PTO_FAST_REQUEST_LAYOUT_BACKUP_KEY_(), '') || '').trim();
  if (existingName && workbook.getSheetByName(existingName)) {
    return { ok: true, sheetName: existingName, reused: true };
  }
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const values = ptoReadSheetValuesDirect_(reqSheet);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
  const sheetName = ptoFastRequestUniqueSheetName_(workbook, 'Incoming Requests Backup ' + stamp);
  const backup = workbook.insertSheet(sheetName);
  if (values.length && values[0].length) {
    backup.getRange(1, 1, values.length, values[0].length).setValues(values);
  } else {
    backup.getRange(1, 1, 1, 1).setValues([['Adjuster']]);
  }
  ptoFastRequestWriteStatePatch_(workbook, {
    incoming_layout_backup_sheet: sheetName
  });
  return { ok: true, sheetName: sheetName, reused: false };
}

function ptoFastRequestReplaceSheetValues_(sheet, values) {
  const sh = sheet || null;
  if (!sh) return { ok: false };
  const payload = Array.isArray(values) && values.length ? values : [['Adjuster']];
  const isIncomingRequests = String((sh.getName && sh.getName()) || '').trim().toLowerCase() === 'incoming requests';
  if (isIncomingRequests && typeof ptoFastRequestAssertIncomingReplacementPreservesData_ === 'function') {
    ptoFastRequestAssertIncomingReplacementPreservesData_(ptoReadSheetValuesDirect_(sh), payload);
  }
  const targetRows = payload.length;
  const targetCols = Math.max((payload[0] && payload[0].length) || 0, 1);
  const lastRow = Math.max(Number(sh.getLastRow() || 0), 0);
  const lastCol = Math.max(Number(sh.getLastColumn() || 0), targetCols, 1);
  const maxCols = Math.max(Number(sh.getMaxColumns() || 0), lastCol, 1);
  if (targetCols > maxCols && typeof sh.insertColumnsAfter === 'function') {
    sh.insertColumnsAfter(maxCols, targetCols - maxCols);
  }
  if (isIncomingRequests) {
    sh.getRange(1, 1, targetRows, targetCols).setValues(payload);
    if (lastCol > targetCols && targetRows > 0) {
      sh.getRange(1, targetCols + 1, Math.max(targetRows, 1), lastCol - targetCols).clearContent();
    }
    if (lastRow > targetRows) {
      sh.getRange(targetRows + 1, 1, lastRow - targetRows, Math.max(lastCol, targetCols)).clearContent();
    }
    return { ok: true, rows: targetRows, cols: targetCols, preservedSheetSize: true };
  }
  if (lastRow > 0) {
    sh.getRange(1, 1, lastRow, Math.max(lastCol, targetCols)).clearContent();
  }
  sh.getRange(1, 1, targetRows, targetCols).setValues(payload);
  if (lastRow > targetRows && typeof sh.deleteRows === 'function') {
    sh.deleteRows(targetRows + 1, lastRow - targetRows);
  }
  const extraCols = Math.max(0, Math.max(Number(sh.getMaxColumns() || 0), targetCols) - targetCols);
  if (extraCols > 0 && typeof sh.deleteColumns === 'function') {
    sh.deleteColumns(targetCols + 1, extraCols);
  }
  return { ok: true, rows: targetRows, cols: targetCols };
}

function ptoFastRequestCompactIncomingRequestsPackedOnly_(ss, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const opts = (options && typeof options === 'object') ? options : {};
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const currentValues = ptoReadSheetValuesDirect_(reqSheet);
  const packedValues = ptoFastRequestBuildPackedIncomingValues_(currentValues);
  const changed = !ptoFastRequestMatrixEquals_(currentValues, packedValues);
  if (changed) {
    ptoFastRequestAssertIncomingReplacementPreservesData_(currentValues, packedValues);
    ptoFastRequestReplaceSheetValues_(reqSheet, packedValues);
  }
  const patch = {
    incoming_layout_version: PTO_FAST_REQUEST_LAYOUT_VERSION_(),
    incoming_layout_compacted_at_iso: ptoFastRequestNowIso_()
  };
  if (opts.recordRepair) patch.last_repair_at_iso = String(patch.incoming_layout_compacted_at_iso || '');
  ptoFastRequestWriteStatePatch_(workbook, patch);
  return {
    ok: true,
    changed: changed,
    rowCount: Math.max(0, packedValues.length - 1),
    segmentColumns: Math.max(0, (packedValues[0] || []).length - 1)
  };
}

function ptoFastRequestMigrateIncomingRequestsToPackedLayout_(ss, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const opts = (options && typeof options === 'object') ? options : {};
  if (!opts.force && ptoFastRequestIncomingLayoutIsPacked_(workbook)) {
    return {
      ok: true,
      migrated: false,
      layoutVersion: PTO_FAST_REQUEST_LAYOUT_VERSION_(),
      backupSheetName: String(ptoFastRequestStateValue_(workbook, PTO_FAST_REQUEST_LAYOUT_BACKUP_KEY_(), '') || '').trim()
    };
  }
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const backup = ptoFastRequestBackupIncomingRequests_(workbook);
  const compacted = ptoFastRequestCompactIncomingRequestsPackedOnly_(workbook, { recordRepair: false });
  ptoFastRequestWriteStatePatch_(workbook, {
    incoming_layout_migrated_at_iso: ptoFastRequestNowIso_(),
    incoming_layout_backup_sheet: String((backup && backup.sheetName) || '').trim()
  });
  return {
    ok: true,
    migrated: true,
    rowCount: Number(compacted.rowCount || 0),
    segmentColumns: Number(compacted.segmentColumns || 0),
    backupSheetName: String((backup && backup.sheetName) || '').trim(),
    layoutVersion: PTO_FAST_REQUEST_LAYOUT_VERSION_()
  };
}

function ptoFastFindHeaderIndex_(headers, candidates, fallback) {
  const normalized = (headers || []).map(function(header) {
    return String(header || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  });
  const list = Array.isArray(candidates) ? candidates : [];
  for (let i = 0; i < list.length; i++) {
    const token = String(list[i] || '').toLowerCase().replace(/[^a-z0-9]/g, '');
    const idx = normalized.indexOf(token);
    if (idx >= 0) return idx;
  }
  return (typeof fallback === 'number') ? fallback : -1;
}

function ptoFastRequestNormalizeBucketKey_(value) {
  if (typeof adjusterNormalizeBucketKey_ === 'function') return adjusterNormalizeBucketKey_(value);
  return String(value || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/\s+/g, '')
    .replace(/[._\-\/\\()]/g, '');
}

function ptoFastRequestNormalizeAdjusterKey_(value) {
  return (typeof ptoNormalizePersonKey_ === 'function')
    ? ptoNormalizePersonKey_(value)
    : String(value || '').toLowerCase().normalize('NFKC').replace(/\s+/g, ' ').trim();
}

function ptoFastRequestParseEntriesDetailed_(rawCell, defaultAdjuster) {
  if (typeof parseIncomingRequestCellDetailed_ === 'function') {
    return (parseIncomingRequestCellDetailed_(rawCell, defaultAdjuster) || []).map(function(entry) {
      return {
        entryIndex: Number(entry.entryIndex || 0),
        adjuster: String(entry.adjuster || defaultAdjuster || '').trim(),
        dateMdy: String(entry.dateMdy || '').trim(),
        dateIso: String(entry.dateIso || '').trim(),
        type: String(entry.type || 'PTO').trim() || 'PTO',
        submittedMdy: String(entry.submittedMdy || '').trim(),
        rawStatus: String(entry.rawStatus || entry.status || '').trim(),
        status: String(entry.rawStatus || entry.status || '').trim()
      };
    });
  }
  if (typeof ptoParseIncomingRequestEntries_ === 'function') {
    return ptoParseIncomingRequestEntries_(rawCell, defaultAdjuster).map(function(entry) {
      return {
        entryIndex: Number(entry.entryIndex || 0),
        adjuster: String(entry.adjuster || defaultAdjuster || '').trim(),
        dateMdy: String(entry.dateMdy || '').trim(),
        dateIso: String(entry.dateIso || '').trim(),
        type: String(entry.type || 'PTO').trim() || 'PTO',
        submittedMdy: String(entry.submittedMdy || '').trim(),
        rawStatus: String(entry.rawStatus || entry.status || '').trim(),
        status: String(entry.rawStatus || entry.status || '').trim()
      };
    });
  }
  return [];
}

function ptoFastRequestWeight_(rawType) {
  if (typeof adjusterRequestWeight_ === 'function') return Number(adjusterRequestWeight_(rawType) || 0);
  return /half|partial|0\.5/i.test(String(rawType || '')) ? 0.5 : 1;
}

function ptoFastRequestHalfDaySide_(rawType) {
  if (typeof adjusterParseHalfDaySide_ === 'function') return adjusterParseHalfDaySide_(rawType);
  const text = String(rawType || '').toLowerCase();
  const hasAm = /\bam\b|\bmorning\b/.test(text);
  const hasPm = /\bpm\b|\bafternoon\b/.test(text);
  if (hasAm && !hasPm) return 'AM';
  if (hasPm && !hasAm) return 'PM';
  return '';
}

function ptoFastRequestWaitlistRank_(status) {
  const match = String(status || '').trim().match(/^Waitlist(?:ed)?(\d+)?$/i);
  return match ? Number(match[1] || 1) : 0;
}

function ptoFastRequestIsApprovedStatus_(status) {
  return /^approved$/i.test(String(status || '').trim());
}

function ptoFastRequestStatusHoldsCapacity_(status) {
  return /^(Approved|Pending)$/i.test(String(status || '').trim());
}

function ptoFastRequestCountsAgainstAvailability_(rawType, bucket, department, ss, rulesData) {
  try {
    if (typeof ptoCountsAgainstAvailability_ === 'function') {
      return !!ptoCountsAgainstAvailability_({
        rawType: rawType,
        bucket: String(bucket || '').trim(),
        department: String(department || '').trim()
      }, {
        ss: ss || getConfiguredSpreadsheet_(),
        rulesData: rulesData || ((typeof ptoGetAvailabilityCountingRules_ === 'function')
          ? ptoGetAvailabilityCountingRules_(ss || getConfiguredSpreadsheet_())
          : { hasRules: false, rules: [], compiled: [] })
      });
    }
  } catch (_) {}
  return (typeof ptoIsPtoUsageType_ === 'function')
    ? !!ptoIsPtoUsageType_(rawType)
    : /^pto$/i.test(String(rawType || ''));
}

function ptoFastRequestCountsTowardApprovedPto_(rawType, userContext, ss, rulesData) {
  const ctx = (userContext && typeof userContext === 'object') ? userContext : {};
  try {
    if (typeof ptoCountsAgainstPto_ === 'function') {
      return !!ptoCountsAgainstPto_({
        rawType: rawType,
        bucket: String(ctx.bucket || '').trim(),
        department: String(ctx.department || '').trim()
      }, {
        ss: ss || getConfiguredSpreadsheet_()
      });
    }
    if (typeof adjusterCountsTowardApprovedPto_ === 'function') {
      return !!adjusterCountsTowardApprovedPto_(
        rawType,
        ctx,
        {},
        rulesData || { hasRules: false, rules: [], compiled: [] },
        ss || getConfiguredSpreadsheet_()
      );
    }
  } catch (_) {}
  return (typeof ptoIsPtoUsageType_ === 'function')
    ? !!ptoIsPtoUsageType_(rawType)
    : /^pto$/i.test(String(rawType || ''));
}

function ptoReadSheetValuesDirect_(sheet) {
  const sh = sheet || null;
  if (!sh) return [];
  const lastRow = Number(sh.getLastRow() || 0);
  const lastCol = Math.max(Number(sh.getLastColumn() || 0), 1);
  if (lastRow < 1) return [];
  return sh.getRange(1, 1, lastRow, lastCol).getValues();
}

function ptoFastRequestHideSheet_(sheet) {
  const sh = sheet || null;
  if (!sh || typeof sh.hideSheet !== 'function') return;
  try {
    if (typeof sh.isSheetHidden === 'function' && sh.isSheetHidden()) return;
    sh.hideSheet();
  } catch (_) {}
}

function ptoFastRequestConfigSheet_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  let sh = getFirstExistingSheet_(workbook, ['Configuration', 'Days']);
  if (sh) return sh;
  sh = ptoEnsureSheetWithHeaders_('Configuration', ['Setting', 'Value']);
  return sh;
}

function ptoFastRequestSetConfigFlag_(ss, enabled) {
  const sh = ptoFastRequestConfigSheet_(ss);
  const values = ptoReadSheetValuesDirect_(sh);
  const normalizedKey = String(PTO_FAST_REQUEST_FLAG_KEY_()).toLowerCase().replace(/[^a-z0-9]/g, '');
  let rowNum = -1;
  for (let r = 0; r < values.length; r++) {
    const key = String((values[r] && values[r][0]) || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
    if (key !== normalizedKey) continue;
    rowNum = r + 1;
    break;
  }
  const output = [[PTO_FAST_REQUEST_FLAG_KEY_(), enabled ? 'TRUE' : 'FALSE']];
  if (rowNum > 0) sh.getRange(rowNum, 1, 1, 2).setValues(output);
  else sh.getRange(Math.max(sh.getLastRow(), 0) + 1, 1, 1, 2).setValues(output);
  return { ok: true, enabled: !!enabled };
}

function ptoFastRequestGetConfigFlag_(ss) {
  const sh = ptoFastRequestConfigSheet_(ss);
  const values = ptoReadSheetValuesDirect_(sh);
  const normalizedKey = String(PTO_FAST_REQUEST_FLAG_KEY_()).toLowerCase().replace(/[^a-z0-9]/g, '');
  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const key = String(row[0] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
    if (key !== normalizedKey) continue;
    return ptoConfigBoolean_(row[1], false);
  }
  ptoFastRequestSetConfigFlag_(ss || getConfiguredSpreadsheet_(), false);
  return false;
}

function ptoEnsureFastRequestSupportSheets_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const memo = ptoFastRequestSupportMemo_();
  const workbookKey = (workbook && typeof workbook.getId === 'function')
    ? String(workbook.getId() || '').trim()
    : '';
  if (workbookKey && memo.supportSheetsByWorkbook[workbookKey]) {
    return memo.supportSheetsByWorkbook[workbookKey];
  }
  const specs = ptoFastRequestSupportSpecs_();
  const out = Object.create(null);
  for (let i = 0; i < specs.length; i++) {
    const spec = specs[i];
    const sh = ptoEnsureSheetWithHeaders_(spec.name, spec.headers);
    ptoFastRequestHideSheet_(sh);
    out[spec.name] = sh;
  }
  if (workbookKey) memo.supportSheetsByWorkbook[workbookKey] = out;
  return out;
}

function ptoFastRequestStateMap_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  ptoEnsureFastRequestSupportSheets_(workbook);
  const sh = workbook.getSheetByName(PTO_FAST_REQUEST_STATE_SHEET_());
  const values = ptoReadSheetValuesDirect_(sh);
  const out = Object.create(null);
  for (let r = 1; r < values.length; r++) {
    const key = String((values[r] && values[r][0]) || '').trim();
    if (!key) continue;
    out[key] = String((values[r] && values[r][1]) || '').trim();
  }
  return out;
}

function ptoFastRequestStateBool_(stateMap, key, fallback) {
  const map = stateMap || {};
  if (!Object.prototype.hasOwnProperty.call(map, key)) return !!fallback;
  return ptoConfigBoolean_(map[key], fallback);
}

function ptoFastRequestWriteStatePatch_(ss, patch) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sheets = ptoEnsureFastRequestSupportSheets_(workbook);
  const sh = sheets[PTO_FAST_REQUEST_STATE_SHEET_()];
  const values = ptoReadSheetValuesDirect_(sh);
  const byKey = Object.create(null);
  for (let r = 1; r < values.length; r++) {
    const key = String((values[r] && values[r][0]) || '').trim();
    if (key && !Object.prototype.hasOwnProperty.call(byKey, key)) byKey[key] = r + 1;
  }
  const entries = Object.keys(patch || {});
  const appendRows = [];
  for (let i = 0; i < entries.length; i++) {
    const key = String(entries[i] || '').trim();
    if (!key) continue;
    const row = [[key, String((patch || {})[key] == null ? '' : (patch || {})[key])]];
    if (byKey[key]) sh.getRange(byKey[key], 1, 1, 2).setValues(row);
    else appendRows.push(row[0]);
  }
  if (appendRows.length) {
    sh.getRange(Math.max(sh.getLastRow(), 0) + 1, 1, appendRows.length, 2).setValues(appendRows);
  }
  return { ok: true, updated: entries.length };
}

function ptoFastRequestMutationDepth_() {
  if (!Number.isFinite(Number(ptoFastRequestMutationDepth_._value))) ptoFastRequestMutationDepth_._value = 0;
  return Number(ptoFastRequestMutationDepth_._value || 0);
}

function ptoFastRequestMutationSuspended_() {
  return ptoFastRequestMutationDepth_() > 0;
}

function ptoWithFastRequestIndexMutation_(fn) {
  ptoFastRequestMutationDepth_._value = ptoFastRequestMutationDepth_() + 1;
  try {
    return (typeof fn === 'function') ? fn() : null;
  } finally {
    ptoFastRequestMutationDepth_._value = Math.max(0, ptoFastRequestMutationDepth_() - 1);
  }
}

function ptoFastRequestSanitizeQueuePayload_(value, stack) {
  if (value == null) return value;
  if (value instanceof Date) return value.toISOString();
  const valueType = typeof value;
  if (valueType === 'string' || valueType === 'number' || valueType === 'boolean') return value;
  if (valueType === 'undefined' || valueType === 'function') return undefined;
  const seen = Array.isArray(stack) ? stack : [];
  if (seen.indexOf(value) >= 0) return undefined;
  if (Array.isArray(value)) {
    seen.push(value);
    try {
      return value.map(function(item) {
        return ptoFastRequestSanitizeQueuePayload_(item, seen);
      });
    } finally {
      seen.pop();
    }
  }
  if (valueType === 'object') {
    if (typeof value.getId === 'function' && typeof value.getSheetByName === 'function') return undefined;
    seen.push(value);
    try {
      const out = {};
      Object.keys(value).forEach(function(key) {
        if (key === 'ss' || key === 'spreadsheet') return;
        const sanitized = ptoFastRequestSanitizeQueuePayload_(value[key], seen);
        if (sanitized !== undefined) out[key] = sanitized;
      });
      return out;
    } finally {
      seen.pop();
    }
  }
  return String(value);
}

function ptoFastRequestQueueJobId_(jobType, payload, clientTxnId, explicitId) {
  const direct = String(explicitId || '').trim();
  if (direct) return direct;
  const txnId = String(clientTxnId || '').trim();
  const payloadJson = JSON.stringify(ptoFastRequestSanitizeQueuePayload_(payload));
  const raw = `${String(jobType || '').trim()}|${txnId}|${payloadJson}`;
  return String(jobType || 'job') + ':' + ptoHashText_(raw);
}

function ptoFastRequestQueueSheet_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  ptoEnsureFastRequestSupportSheets_(workbook);
  return workbook.getSheetByName(PTO_FAST_REQUEST_QUEUE_SHEET_());
}

function ptoFastRequestQueueCompactionConfig_() {
  return {
    maxRowsBeforeCompact: 500,
    keepDoneRows: 100
  };
}

function ptoFastRequestShouldInlineQueueJob_(jobType, payload) {
  const type = String(jobType || '').trim();
  const data = (payload && typeof payload === 'object') ? payload : {};
  if (data.deferOnly === true || data.inlineDispatch === false) return false;
  return type === 'manager_status_email' || type === 'audit_event';
}

function ptoFastRequestTryInlineQueueJob_(ss, jobType, payload) {
  const workbook = ss || getConfiguredSpreadsheet_();
  try {
    const result = ptoFastRequestDispatchQueueJob_(workbook, jobType, payload);
    return { ok: true, result: result || null };
  } catch (e) {
    return {
      ok: false,
      message: (e && e.message) ? e.message : String(e)
    };
  }
}

function ptoFastRequestCompactQueueValues_(values, options) {
  const rows = Array.isArray(values) ? values : [];
  if (!rows.length) return { changed: false, values: rows, prunedCount: 0 };
  const opts = Object.assign({}, ptoFastRequestQueueCompactionConfig_(), options || {});
  const body = rows.slice(1);
  const pendingRows = [];
  const doneRows = [];
  body.forEach(function(row) {
    const status = String((row && row[2]) || '').trim().toUpperCase();
    if (status === 'DONE') doneRows.push(Array.isArray(row) ? row.slice() : []);
    else pendingRows.push(Array.isArray(row) ? row.slice() : []);
  });
  if (rows.length <= Number(opts.maxRowsBeforeCompact || 500) && doneRows.length <= Number(opts.keepDoneRows || 100)) {
    return { changed: false, values: rows, prunedCount: 0 };
  }
  const keptDone = doneRows.slice(-Math.max(0, Number(opts.keepDoneRows || 100)));
  const nextRows = [Array.isArray(rows[0]) ? rows[0].slice() : []].concat(pendingRows, keptDone);
  return {
    changed: nextRows.length !== rows.length,
    values: nextRows,
    prunedCount: Math.max(0, rows.length - nextRows.length)
  };
}

function ptoFastRequestMaybeCompactQueue_(ss, queueSheet, values, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sh = queueSheet || ptoFastRequestQueueSheet_(workbook);
  const compacted = ptoFastRequestCompactQueueValues_(values, options);
  if (compacted.changed) {
    ptoFastRequestReplaceSheetBody_(sh, compacted.values.slice(1));
  }
  return compacted.values;
}

function ptoFastRequestQueueJobs_(ss, jobs, sharedOptions) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sh = ptoFastRequestQueueSheet_(workbook);
  const specs = Array.isArray(jobs) ? jobs : [];
  if (!specs.length) return { ok: true, results: [], queuedCount: 0 };
  const shared = (sharedOptions && typeof sharedOptions === 'object') ? sharedOptions : {};
  const values = ptoFastRequestMaybeCompactQueue_(
    workbook,
    sh,
    ptoReadSheetValuesDirect_(sh),
    shared.compactionOptions
  );
  const existingByJobId = Object.create(null);
  for (let r = 1; r < values.length; r++) {
    const existingId = String((values[r] && values[r][0]) || '').trim();
    if (existingId && !Object.prototype.hasOwnProperty.call(existingByJobId, existingId)) {
      existingByJobId[existingId] = r + 1;
    }
  }
  const appendRows = [];
  const results = [];
  const appendStartRow = Math.max(Number(sh.getLastRow() || 0), 0) + 1;
  for (let i = 0; i < specs.length; i++) {
    const spec = (specs[i] && typeof specs[i] === 'object') ? specs[i] : {};
    const opts = Object.assign({}, shared, (spec.options && typeof spec.options === 'object') ? spec.options : {});
    const jobType = String(spec.jobType || spec.type || '').trim();
    const payload = (spec && Object.prototype.hasOwnProperty.call(spec, 'payload')) ? spec.payload : {};
    const safePayload = ptoFastRequestSanitizeQueuePayload_(payload);
    const payloadJson = JSON.stringify(safePayload);
    const jobId = ptoFastRequestQueueJobId_(jobType, payload, opts.clientTxnId, opts.jobId);
    if (Object.prototype.hasOwnProperty.call(existingByJobId, jobId)) {
      results.push({ ok: true, queued: false, jobId: jobId, rowNum: existingByJobId[jobId] });
      continue;
    }
    let status = 'PENDING';
    let attempts = 0;
    let nextRunAtIso = ptoFastRequestNowIso_();
    let lastError = '';
    let inlineDispatched = false;
    if (ptoFastRequestShouldInlineQueueJob_(jobType, safePayload)) {
      const inlineRes = ptoFastRequestTryInlineQueueJob_(workbook, jobType, safePayload);
      if (inlineRes && inlineRes.ok) {
        status = 'DONE';
        inlineDispatched = true;
      } else {
        attempts = 1;
        nextRunAtIso = ptoFastRequestNowIso_();
        lastError = String((inlineRes && inlineRes.message) || 'Inline dispatch failed.');
        try {
          if (typeof ptoFastRequestEnsureSupportInfra_ === 'function') ptoFastRequestEnsureSupportInfra_(workbook);
          else if (typeof ptoFastRequestEnsureTriggers_ === 'function') ptoFastRequestEnsureTriggers_(workbook);
        } catch (_) {}
      }
    }
    appendRows.push([
      jobId,
      jobType,
      status,
      payloadJson,
      attempts,
      nextRunAtIso,
      lastError
    ]);
    const rowNum = appendStartRow + appendRows.length - 1;
    existingByJobId[jobId] = rowNum;
    results.push({
      ok: true,
      queued: true,
      inlineDispatched: inlineDispatched,
      jobId: jobId,
      rowNum: rowNum
    });
  }
  if (appendRows.length) {
    sh.getRange(appendStartRow, 1, appendRows.length, 7).setValues(appendRows);
    ptoFastRequestClearSupportSheetMemo_(sh);
  }
  return {
    ok: true,
    results: results,
    queuedCount: appendRows.length
  };
}

function ptoFastRequestQueueJob_(ss, jobType, payload, options) {
  const batch = ptoFastRequestQueueJobs_(ss, [{
    jobType: jobType,
    payload: payload,
    options: options
  }], options);
  if (!batch || batch.ok === false) {
    return { ok: false, message: String((batch && batch.message) || 'Unable to queue job.') };
  }
  return (batch.results && batch.results[0]) || { ok: true, queued: false, jobId: '' };
}

function ptoQueueFastRequestIndexRebuild_(ss, reason) {
  const workbook = ss || getConfiguredSpreadsheet_();
  return ptoFastRequestQueueJob_(workbook, 'rebuild_indexes', {
    reason: String(reason || '').trim(),
    requestedAtIso: ptoFastRequestNowIso_()
  }, {
    jobId: 'rebuild_indexes'
  });
}

function ptoFastRequestMarkDirty_(reason, options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const workbook = opts.ss || getConfiguredSpreadsheet_();
  ptoFastRequestWriteStatePatch_(workbook, {
    ready: 'TRUE',
    dirty: 'TRUE',
    last_dirty_at_iso: ptoFastRequestNowIso_(),
    last_dirty_reason: String(reason || '').trim()
  });
  if (opts.queueRebuild !== false) ptoQueueFastRequestIndexRebuild_(workbook, reason);
  return { ok: true, dirty: true };
}

function ptoHandleDataInvalidation_(info) {
  if (ptoFastRequestMutationSuspended_()) return;
  const source = String(((info && info.source) || 'data_invalidation') || '').trim();
  try {
    ptoFastRequestMarkDirty_(source, { queueRebuild: true });
  } catch (_) {}
}

function ptoFastRequestGetPathStatus_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const enabled = ptoFastRequestGetConfigFlag_(workbook);
  const state = ptoFastRequestStateMap_(workbook);
  const ready = ptoFastRequestStateBool_(state, 'ready', false);
  const dirty = ptoFastRequestStateBool_(state, 'dirty', true);
  const lastDirtyReason = String(state.last_dirty_reason || '').trim();
  if (!enabled) return { ok: false, reason: 'flag_disabled', enabled: false, ready: ready, dirty: dirty, queueRebuild: false, lastDirtyReason: lastDirtyReason };
  if (!ready) return { ok: false, reason: 'indexes_not_ready', enabled: true, ready: ready, dirty: dirty, queueRebuild: true, lastDirtyReason: lastDirtyReason };
  if (dirty) return { ok: false, reason: 'indexes_dirty', enabled: true, ready: ready, dirty: dirty, queueRebuild: true, lastDirtyReason: lastDirtyReason };
  return { ok: true, reason: '', enabled: true, ready: true, dirty: false, queueRebuild: false, lastDirtyReason: lastDirtyReason };
}

function ptoFastRequestPreparePath_(ss, currentStatus) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const status = currentStatus || ptoFastRequestGetPathStatus_(workbook);
  if (status && status.ok) return status;
  const reason = String((status && status.reason) || '').trim();
  if (reason !== 'flag_disabled' && reason !== 'indexes_not_ready' && reason !== 'indexes_dirty') {
    return status;
  }
  try {
    ptoEnsureFastRequestSupportSheets_(workbook);
    ptoRebuildFastRequestIndexesInternal_(workbook, { enableFlag: true });
    try { ptoFastRequestEnsureTriggers_(workbook); } catch (_) {}
    return ptoFastRequestGetPathStatus_(workbook);
  } catch (e) {
    const next = ptoFastRequestGetPathStatus_(workbook);
    if (next && !next.ok) {
      next.prepareError = (e && e.message) ? e.message : String(e);
    }
    return next;
  }
}

function ptoFastRequestEnsureSupportInfra_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  ptoEnsureFastRequestSupportSheets_(workbook);
  try { ptoFastRequestEnsureTriggers_(workbook); } catch (_) {}
  return { ok: true };
}

function ptoFastRequestDirtyReasonTouchesIncoming_(reason) {
  const text = String(reason || '').trim().toLowerCase();
  if (!text) return false;
  return text === 'incoming_layout_rollback'
    || text.indexOf('legacy_append_incoming_requests') === 0
    || text.indexOf('legacy_mutate_incoming_requests') === 0
    || text.indexOf('edit:incoming requests') === 0
    || text.indexOf('incoming_requests') >= 0;
}

function ptoFastRequestShouldTrustIndexedRowInfo_(pathStatus, rowInfo) {
  const info = (rowInfo && typeof rowInfo === 'object') ? rowInfo : null;
  if (!info || !(Number(info.rowNum || 0) > 0) || !(Number(info.tailCol || 0) > 1)) return false;
  const status = (pathStatus && typeof pathStatus === 'object') ? pathStatus : {};
  if (String(status.reason || '').trim() === 'indexes_dirty' && ptoFastRequestDirtyReasonTouchesIncoming_(status.lastDirtyReason)) {
    return false;
  }
  return true;
}

function ptoFastRequestMakeFallbackError_(message) {
  const err = new Error(String(message || 'Fast request write unavailable.'));
  err.ptoFastFallback = true;
  return err;
}

function ptoFastRequestQueueProcessorLock_() {
  if (typeof LockService === 'undefined') return null;
  try {
    if (typeof LockService.getScriptLock === 'function') {
      const lock = LockService.getScriptLock();
      if (lock) return lock;
    }
  } catch (_) {}
  try {
    if (typeof LockService.getDocumentLock === 'function') {
      const lock = LockService.getDocumentLock();
      if (lock) return lock;
    }
  } catch (_) {}
  return null;
}

function ptoFastRequestIsSpreadsheetBusyError_(err) {
  const message = String((err && err.message) ? err.message : err || '').trim().toLowerCase();
  if (!message) return false;
  return (
    /too many simultaneous invocations/i.test(message) && /spreadsheet/i.test(message)
  ) || /service invoked too many times.*spreadsheet/i.test(message);
}

function ptoFastRequestEnsureTriggers_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const triggers = (typeof ScriptApp !== 'undefined' && ScriptApp.getProjectTriggers)
    ? (ScriptApp.getProjectTriggers() || [])
    : [];
  let hasQueue = false;
  let hasEdit = false;
  for (let i = 0; i < triggers.length; i++) {
    const handler = String((triggers[i] && triggers[i].getHandlerFunction && triggers[i].getHandlerFunction()) || '').trim();
    if (handler === 'processFastRequestSideEffects') hasQueue = true;
    if (handler === 'ptoOnFastRequestWorkbookEdit_') hasEdit = true;
  }
  const created = [];
  if (!hasQueue && typeof ScriptApp !== 'undefined' && ScriptApp.newTrigger) {
    const trigger = ScriptApp.newTrigger('processFastRequestSideEffects').timeBased().everyMinutes(1).create();
    created.push({
      handler: 'processFastRequestSideEffects',
      triggerId: (trigger && trigger.getUniqueId) ? String(trigger.getUniqueId() || '') : ''
    });
  }
  if (!hasEdit && typeof ScriptApp !== 'undefined' && ScriptApp.newTrigger) {
    const builder = ScriptApp.newTrigger('ptoOnFastRequestWorkbookEdit_');
    if (builder && typeof builder.forSpreadsheet === 'function') {
      const trigger = builder.forSpreadsheet(workbook).onEdit().create();
      created.push({
        handler: 'ptoOnFastRequestWorkbookEdit_',
        triggerId: (trigger && trigger.getUniqueId) ? String(trigger.getUniqueId() || '') : ''
      });
    }
  }
  return { ok: true, created: created };
}

function ptoOnFastRequestWorkbookEdit_(e) {
  try {
    const range = e && e.range;
    const sheet = range && typeof range.getSheet === 'function' ? range.getSheet() : null;
    const name = String((sheet && sheet.getName && sheet.getName()) || '').trim().toLowerCase();
    if (!name || !ptoFastRequestRelevantSheetNames_().has(name)) return;
    ptoFastRequestMarkDirty_('edit:' + name, { queueRebuild: true });
    try { ptoInvalidateAllCaches_(); } catch (_) {}
  } catch (_) {}
}

function ptoFastRequestReplaceSheetBody_(sheet, rows) {
  const sh = sheet || null;
  if (!sh) return { ok: false, rows: 0 };
  const width = Math.max(Number(sh.getLastColumn() || 0), 1);
  const oldBodyRows = Math.max(Number(sh.getLastRow() || 0) - 1, 0);
  if (oldBodyRows > 0) sh.getRange(2, 1, oldBodyRows, width).clearContent();
  const payload = Array.isArray(rows) ? rows : [];
  if (payload.length) {
    sh.getRange(2, 1, payload.length, payload[0].length).setValues(payload);
  }
  const extraRows = Math.max(0, oldBodyRows - payload.length);
  if (extraRows > 0 && typeof sh.deleteRows === 'function') {
    sh.deleteRows(payload.length + 2, extraRows);
  }
  ptoFastRequestClearSupportSheetMemo_(sh);
  return { ok: true, rows: payload.length };
}

function ptoFastRequestReadAdjusterContextMaps_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const bucketMap = (typeof getAdjusterBucketMap_ === 'function') ? (getAdjusterBucketMap_(workbook) || {}) : {};
  const departmentMap = (typeof getAdjusterDepartmentMap_ === 'function') ? (getAdjusterDepartmentMap_(workbook) || {}) : {};
  return {
    bucketMap: bucketMap,
    departmentMap: departmentMap
  };
}

function ptoFastRequestFirstEmptyCol_(rowValues) {
  if (typeof ptoFindIncomingAppendColumn_ === 'function') {
    return ptoFindIncomingAppendColumn_(rowValues);
  }
  const row = Array.isArray(rowValues) ? rowValues : [];
  let lastDataCol = 1;
  for (let c = 1; c < row.length; c++) {
    const value = row[c];
    if (value == null || String(value).trim() === '') continue;
    lastDataCol = c + 1;
  }
  return Math.max(2, lastDataCol + 1);
}

function ptoFastRequestBuildRowIndexRows_(incomingValues) {
  const values = Array.isArray(incomingValues) ? incomingValues : [];
  const nowIso = ptoFastRequestNowIso_();
  const rows = [];
  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;
    if (r === 0 && ptoFastRequestNormalizeAdjusterKey_(adjuster) === 'adjuster') continue;
    const tail = ptoFastRequestReadTailMetaFromRow_(row);
    rows.push([
      ptoFastRequestNormalizeAdjusterKey_(adjuster),
      adjuster,
      r + 1,
      Number(tail.nextFreeCol || 2),
      Number(tail.tailCol || 0),
      Number(tail.tailEntryCount || 0),
      Number(tail.tailLength || 0),
      nowIso
    ]);
  }
  return rows;
}

function ptoFastRequestEntryIndexRow_(entry, rowNum, colNum, updatedAtIso) {
  const rec = (entry && typeof entry === 'object') ? entry : {};
  const adjuster = String(rec.adjuster || '').trim();
  const adjusterKey = ptoFastRequestNormalizeAdjusterKey_(adjuster);
  const dateIso = String(rec.dateIso || '').trim();
  const rawStatus = String(rec.rawStatus || rec.status || '').trim();
  const statusNorm = ptoNormalizeIncomingStatus_(rawStatus || rec.status || '');
  const locationKey = [adjusterKey, dateIso, rowNum, colNum, Number(rec.entryIndex || 0)].join('|');
  const active = !/^(Denied|Cancelled|Canceled)$/i.test(rawStatus || statusNorm);
  return [
    ptoHashText_(locationKey),
    adjusterKey,
    adjuster,
    dateIso,
    String(rec.dateMdy || '').trim(),
    String(rec.type || 'PTO').trim() || 'PTO',
    String(rec.submittedMdy || '').trim(),
    statusNorm,
    rawStatus,
    Number(rowNum || 0),
    Number(colNum || 0),
    Number(rec.entryIndex || 0),
    active ? 'TRUE' : 'FALSE',
    String(updatedAtIso || ptoFastRequestNowIso_())
  ];
}

function ptoFastRequestBuildDailyTotalsAndEntryRows_(ss, incomingValues) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const values = Array.isArray(incomingValues) ? incomingValues : [];
  const nowIso = ptoFastRequestNowIso_();
  const maps = ptoFastRequestReadAdjusterContextMaps_(workbook);
  const bucketMap = maps.bucketMap || {};
  const departmentMap = maps.departmentMap || {};
  const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
    ? ptoGetAvailabilityCountingRules_(workbook)
    : { hasRules: false, rules: [], compiled: [] };
  const leaveRulesData = (typeof ptoGetAdjusterLeaveRules_ === 'function')
    ? ptoGetAdjusterLeaveRules_(workbook)
    : { hasRules: false, rules: [], compiled: [] };
  const dailyMap = Object.create(null);
  const approvedAnyByDate = Object.create(null);
  const approvedPtoByDate = Object.create(null);
  const entryRows = [];

  for (let r = 0; r < values.length; r++) {
    const row = values[r] || [];
    const adjuster = String(row[0] || '').trim();
    if (!adjuster) continue;
    if (r === 0 && ptoFastRequestNormalizeAdjusterKey_(adjuster) === 'adjuster') continue;
    const adjusterKey = ptoFastRequestNormalizeAdjusterKey_(adjuster);
    const bucket = String(bucketMap[adjuster] || bucketMap[adjusterKey] || '').trim();
    const bucketKey = ptoFastRequestNormalizeBucketKey_(bucket);
    const department = String(departmentMap[adjuster] || departmentMap[adjusterKey] || '').trim();
    for (let c = 1; c < row.length; c++) {
      const entries = ptoFastRequestParseEntriesDetailed_(row[c], adjuster);
      if (!entries.length) continue;
      for (let i = 0; i < entries.length; i++) {
        const entry = entries[i] || {};
        entryRows.push(ptoFastRequestEntryIndexRow_(entry, r + 1, c + 1, nowIso));
        const dateIso = String(entry.dateIso || ptoConfigDateIso_(entry.dateMdy, '')).trim();
        if (!dateIso) continue;
        const status = String(entry.status || '').trim();
        const weight = ptoFastRequestWeight_(entry.type || 'PTO');
        const countsAgainstAvailability = bucketKey
          ? ptoFastRequestCountsAgainstAvailability_(entry.type || 'PTO', bucket, department, workbook, availabilityRulesData)
          : false;
        if (bucketKey && countsAgainstAvailability) {
          const dailyKey = `${bucketKey}|${dateIso}`;
          if (!dailyMap[dailyKey]) {
            dailyMap[dailyKey] = {
              bucketKey: bucketKey,
              dateIso: dateIso,
              heldUnits: 0,
              waitlistMaxRank: 0,
              halfDayAmUnits: 0,
              halfDayPmUnits: 0
            };
          }
          if (ptoFastRequestStatusHoldsCapacity_(status)) {
            dailyMap[dailyKey].heldUnits = Number(dailyMap[dailyKey].heldUnits || 0) + weight;
            if (weight === 0.5) {
              const side = ptoFastRequestHalfDaySide_(entry.type || 'PTO');
              if (side === 'AM') dailyMap[dailyKey].halfDayAmUnits = Number(dailyMap[dailyKey].halfDayAmUnits || 0) + 0.5;
              if (side === 'PM') dailyMap[dailyKey].halfDayPmUnits = Number(dailyMap[dailyKey].halfDayPmUnits || 0) + 0.5;
            }
          }
          const rank = ptoFastRequestWaitlistRank_(status);
          if (rank > 0) {
            dailyMap[dailyKey].waitlistMaxRank = Math.max(Number(dailyMap[dailyKey].waitlistMaxRank || 0), rank);
          }
        }
        if (!ptoFastRequestIsApprovedStatus_(status)) continue;
        const anyKey = `${adjusterKey}|${dateIso}`;
        approvedAnyByDate[anyKey] = Math.max(Number(approvedAnyByDate[anyKey] || 0), weight);
        if (ptoFastRequestCountsTowardApprovedPto_(entry.type || 'PTO', {
          bucket: bucket,
          department: department
        }, workbook, leaveRulesData)) {
          approvedPtoByDate[anyKey] = Math.max(Number(approvedPtoByDate[anyKey] || 0), weight);
        }
      }
    }
  }

  const dailyRows = Object.keys(dailyMap).sort().map(function(key) {
    const rec = dailyMap[key] || {};
    return [
      String(rec.bucketKey || ''),
      String(rec.dateIso || ''),
      Number(rec.heldUnits || 0),
      Number(rec.waitlistMaxRank || 0),
      Number(rec.halfDayAmUnits || 0),
      Number(rec.halfDayPmUnits || 0),
      nowIso
    ];
  });

  const totalsMap = Object.create(null);
  Object.keys(approvedAnyByDate).forEach(function(key) {
    const parts = key.split('|');
    const adjusterKey = String(parts[0] || '').trim();
    const dateIso = String(parts[1] || '').trim();
    const year = dateIso.slice(0, 4);
    if (!adjusterKey || !year) return;
    const totalKey = `${adjusterKey}|${year}`;
    if (!totalsMap[totalKey]) {
      totalsMap[totalKey] = {
        adjusterKey: adjusterKey,
        year: year,
        approvedPtoUnits: 0,
        approvedAnyUnits: 0
      };
    }
    totalsMap[totalKey].approvedAnyUnits = Number(totalsMap[totalKey].approvedAnyUnits || 0) + Number(approvedAnyByDate[key] || 0);
  });
  Object.keys(approvedPtoByDate).forEach(function(key) {
    const parts = key.split('|');
    const adjusterKey = String(parts[0] || '').trim();
    const dateIso = String(parts[1] || '').trim();
    const year = dateIso.slice(0, 4);
    if (!adjusterKey || !year) return;
    const totalKey = `${adjusterKey}|${year}`;
    if (!totalsMap[totalKey]) {
      totalsMap[totalKey] = {
        adjusterKey: adjusterKey,
        year: year,
        approvedPtoUnits: 0,
        approvedAnyUnits: 0
      };
    }
    totalsMap[totalKey].approvedPtoUnits = Number(totalsMap[totalKey].approvedPtoUnits || 0) + Number(approvedPtoByDate[key] || 0);
  });

  const totalRows = Object.keys(totalsMap).sort().map(function(key) {
    const rec = totalsMap[key] || {};
    return [
      String(rec.adjusterKey || ''),
      String(rec.year || ''),
      Number(rec.approvedPtoUnits || 0),
      Number(rec.approvedAnyUnits || 0),
      nowIso
    ];
  });

  return {
    dailyRows: dailyRows,
    totalRows: totalRows,
    entryRows: entryRows
  };
}

function ptoFastRequestReadRowIndexMap_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  ptoEnsureFastRequestSupportSheets_(workbook);
  const sh = workbook.getSheetByName(PTO_FAST_REQUEST_ROW_INDEX_SHEET_());
  const memo = ptoFastRequestSupportMemo_();
  const memoKey = ptoFastRequestSupportSheetMemoKey_(sh, 'row_index_map');
  if (memo.derivedByKey[memoKey]) return memo.derivedByKey[memoKey];
  const state = ptoFastRequestSupportSheetState_(sh, [0]);
  const values = (state && state.values) || [];
  const out = {
    exact: Object.create(null),
    normalized: Object.create(null)
  };
  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const adjusterKey = String(row[0] || '').trim();
    const adjusterName = String(row[1] || '').trim();
    const rowNum = Number(row[2] || 0);
    const nextFreeCol = Number(row[3] || 0);
    const tailCol = Number(row[4] || 0);
    const tailEntryCount = Number(row[5] || 0);
    const tailLength = Number(row[6] || 0);
    if (!adjusterName || !(rowNum > 0)) continue;
    const record = {
      adjusterKey: adjusterKey || ptoFastRequestNormalizeAdjusterKey_(adjusterName),
      adjusterName: adjusterName,
      rowNum: rowNum,
      nextFreeCol: nextFreeCol > 0 ? nextFreeCol : 2,
      tailCol: tailCol > 0 ? tailCol : 0,
      tailEntryCount: tailEntryCount > 0 ? tailEntryCount : 0,
      tailLength: tailLength > 0 ? tailLength : 0,
      sheetRowNum: r + 1
    };
    if (!Object.prototype.hasOwnProperty.call(out.exact, adjusterName)) out.exact[adjusterName] = record;
    const normalized = ptoFastRequestNormalizeAdjusterKey_(adjusterName);
    if (normalized && !Object.prototype.hasOwnProperty.call(out.normalized, normalized)) out.normalized[normalized] = record;
  }
  memo.derivedByKey[memoKey] = out;
  return out;
}

function ptoFastRequestReadEntryIndexState_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  ptoEnsureFastRequestSupportSheets_(workbook);
  const sh = workbook.getSheetByName(PTO_FAST_REQUEST_ENTRY_INDEX_SHEET_());
  const memo = ptoFastRequestSupportMemo_();
  const memoKey = ptoFastRequestSupportSheetMemoKey_(sh, 'entry_index_state');
  if (memo.derivedByKey[memoKey]) return memo.derivedByKey[memoKey];
  const state = ptoFastRequestSupportSheetState_(sh, [0]);
  const values = (state && state.values) || [];
  const out = {
    rows: [],
    byLocation: Object.create(null),
    bySegment: Object.create(null),
    byAdjusterDate: Object.create(null)
  };
  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const rec = {
      entryKey: String(row[0] || '').trim(),
      adjusterKey: String(row[1] || '').trim(),
      adjusterName: String(row[2] || '').trim(),
      dateIso: String(row[3] || '').trim(),
      dateMdy: String(row[4] || '').trim(),
      type: String(row[5] || 'PTO').trim() || 'PTO',
      submittedMdy: String(row[6] || '').trim(),
      statusNorm: String(row[7] || '').trim(),
      rawStatus: String(row[8] || '').trim(),
      rowNum: Number(row[9] || 0),
      colNum: Number(row[10] || 0),
      entryIndex: Number(row[11] || 0),
      active: ptoConfigBoolean_(row[12], false),
      sheetRowNum: r + 1
    };
    if (!rec.adjusterName || !rec.dateIso || !(rec.rowNum > 0) || !(rec.colNum > 1)) continue;
    out.rows.push(rec);
    out.byLocation[`${rec.rowNum}|${rec.colNum}|${rec.entryIndex}`] = rec;
    const segmentKey = `${rec.rowNum}|${rec.colNum}`;
    if (!out.bySegment[segmentKey]) out.bySegment[segmentKey] = [];
    out.bySegment[segmentKey].push(rec);
    const adjusterDateKey = `${rec.adjusterKey}|${rec.dateIso}`;
    if (!out.byAdjusterDate[adjusterDateKey]) out.byAdjusterDate[adjusterDateKey] = [];
    out.byAdjusterDate[adjusterDateKey].push(rec);
  }
  memo.derivedByKey[memoKey] = out;
  return out;
}

function ptoFastRequestSupportsIndexedReads_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  if (!ptoFastRequestIncomingLayoutIsPacked_(workbook)) return false;
  const state = ptoFastRequestStateMap_(workbook);
  return ptoFastRequestStateBool_(state, 'ready', false)
    && !ptoFastRequestStateBool_(state, 'dirty', true);
}

function ptoFastRequestReadIncomingSegmentValues_(ss, refs) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) return Object.create(null);
  const list = Array.isArray(refs) ? refs : [];
  const byRow = Object.create(null);
  for (let i = 0; i < list.length; i++) {
    const ref = (list[i] && typeof list[i] === 'object') ? list[i] : {};
    const rowNum = Number(ref.rowNum || ref.row || 0);
    const colNum = Number(ref.colNum || ref.col || 0);
    if (!(rowNum > 0) || !(colNum > 1)) continue;
    if (!byRow[rowNum]) byRow[rowNum] = Object.create(null);
    byRow[rowNum][colNum] = true;
  }
  const out = Object.create(null);
  Object.keys(byRow).forEach(function(rowKey) {
    const rowNum = Number(rowKey || 0);
    const cols = Object.keys(byRow[rowNum] || {})
      .map(function(col) { return Number(col || 0); })
      .filter(function(col) { return col > 1; })
      .sort(function(a, b) { return a - b; });
    if (!cols.length) return;
    let startCol = cols[0];
    let endCol = cols[0];
    const flush = function() {
      if (!(startCol > 1) || !(endCol >= startCol)) return;
      const values = reqSheet.getRange(rowNum, startCol, 1, endCol - startCol + 1).getValues()[0] || [];
      for (let i = 0; i < values.length; i++) {
        out[`${rowNum}|${startCol + i}`] = String(values[i] == null ? '' : values[i]);
      }
    };
    for (let i = 1; i < cols.length; i++) {
      if (cols[i] === endCol + 1) {
        endCol = cols[i];
        continue;
      }
      flush();
      startCol = cols[i];
      endCol = cols[i];
    }
    flush();
  });
  return out;
}

function ptoFastRequestFindIncomingRowDirect_(ss, adjusterName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  const clean = (typeof ptoIncomingRequestExpectedAdjusterName_ === 'function')
    ? ptoIncomingRequestExpectedAdjusterName_(adjusterName)
    : String(adjusterName || '').trim();
  if (!reqSheet || !clean) return null;
  const lastRow = Number(reqSheet.getLastRow() || 0);
  if (lastRow < 1) return null;
  const values = reqSheet.getRange(1, 1, lastRow, 1).getValues();
  const targetKey = ptoFastRequestNormalizeAdjusterKey_(clean);
  let normalizedHit = null;
  for (let r = 0; r < values.length; r++) {
    const rawName = String((values[r] && values[r][0]) || '').trim();
    if (!rawName) continue;
    const rawKey = ptoFastRequestNormalizeAdjusterKey_(rawName);
    if (r === 0 && rawKey === 'adjuster') continue;
    if (rawName === clean) {
      return { rowNum: r + 1, adjusterName: rawName };
    }
    if (!normalizedHit && rawKey && rawKey === targetKey) {
      normalizedHit = { rowNum: r + 1, adjusterName: rawName };
    }
  }
  return normalizedHit;
}

function ptoFastRequestFindTailColDirect_(sheet, rowNum, options) {
  const sh = sheet || null;
  const row = Number(rowNum || 0);
  if (!sh || !(row > 0)) return 0;
  const opts = (options && typeof options === 'object') ? options : {};
  const chunkSize = Math.max(10, Number(opts.chunkSize || 50));
  const maxCol = Math.max(Number(opts.maxCol || 0), Number(sh.getLastColumn() || 0), 1);
  for (let endCol = maxCol; endCol >= 2; endCol -= chunkSize) {
    const startCol = Math.max(2, endCol - chunkSize + 1);
    const width = endCol - startCol + 1;
    const values = sh.getRange(row, startCol, 1, width).getValues()[0] || [];
    for (let i = values.length - 1; i >= 0; i--) {
      if (String(values[i] == null ? '' : values[i]).trim()) return startCol + i;
    }
  }
  return 0;
}

function ptoFastRequestReadEntriesFromRowValues_(rowValues, adjusterName) {
  const row = Array.isArray(rowValues) ? rowValues : [];
  const canonicalName = String(adjusterName || row[0] || '').trim();
  const out = [];
  for (let c = 1; c < row.length; c++) {
    const entries = ptoFastRequestParseEntriesDetailed_(row[c], canonicalName);
    for (let i = 0; i < entries.length; i++) out.push(entries[i]);
  }
  return out;
}

function ptoFastRequestReadEntriesForRowNumDirect_(sheet, rowNum, adjusterName) {
  const sh = sheet || null;
  const row = Number(rowNum || 0);
  const canonicalName = String(adjusterName || '').trim();
  if (!sh || !(row > 0) || !canonicalName) {
    return { tailCol: 0, rowValues: [canonicalName], entries: [] };
  }
  const tailCol = ptoFastRequestFindTailColDirect_(sh, row);
  const rowValues = tailCol > 1
    ? (sh.getRange(row, 1, 1, tailCol).getValues()[0] || [])
    : [canonicalName];
  rowValues[0] = canonicalName;
  return {
    tailCol: tailCol,
    rowValues: rowValues,
    entries: ptoFastRequestReadEntriesFromRowValues_(rowValues, canonicalName)
  };
}

function ptoFastRequestResolveIncomingRowContext_(ss, adjusterName, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const opts = (options && typeof options === 'object') ? options : {};
  let indexedRowInfo = (opts.rowInfo && typeof opts.rowInfo === 'object') ? opts.rowInfo : null;
  if (!indexedRowInfo && !opts.skipIndexedLookup) {
    try { indexedRowInfo = ptoFastRequestLookupRowInfo_(workbook, adjusterName); } catch (_) {}
  }
  const trustIndexedTail = !opts.forceDirectTail && ptoFastRequestShouldTrustIndexedRowInfo_(opts.pathStatus, indexedRowInfo);
  let rowNum = Number((indexedRowInfo && indexedRowInfo.rowNum) || 0);
  let canonicalName = String((indexedRowInfo && indexedRowInfo.adjusterName) || adjusterName || '').trim();
  if (!(rowNum > 0) || !trustIndexedTail || !canonicalName) {
    const direct = ptoFastRequestFindIncomingRowDirect_(workbook, adjusterName);
    if (direct && Number(direct.rowNum || 0) > 0) {
      rowNum = Number(direct.rowNum || 0);
      canonicalName = String(direct.adjusterName || canonicalName || adjusterName || '').trim();
    }
  }
  if (!(rowNum > 0)) return null;
  if (!canonicalName) canonicalName = String(adjusterName || '').trim();
  let tailCol = trustIndexedTail ? Number(indexedRowInfo.tailCol || 0) : 0;
  if (trustIndexedTail && tailCol > 1) {
    const tailRaw = String(reqSheet.getRange(rowNum, tailCol).getValue() || '').trim();
    if (!tailRaw) tailCol = 0;
  }
  if (!(tailCol > 1)) {
    tailCol = ptoFastRequestFindTailColDirect_(reqSheet, rowNum, {
      maxCol: Math.max(Number((indexedRowInfo && indexedRowInfo.nextFreeCol) || 0) - 1, Number(reqSheet.getLastColumn() || 0))
    });
  }
  const rowValues = tailCol > 1
    ? (reqSheet.getRange(rowNum, 1, 1, tailCol).getValues()[0] || [])
    : [canonicalName];
  rowValues[0] = canonicalName;
  const tail = ptoFastRequestReadTailMetaFromRow_(rowValues);
  return {
    rowNum: rowNum,
    canonicalName: canonicalName,
    rowValues: rowValues,
    entries: ptoFastRequestReadEntriesFromRowValues_(rowValues, canonicalName),
    rowInfo: {
      adjusterKey: ptoFastRequestNormalizeAdjusterKey_(canonicalName),
      adjusterName: canonicalName,
      rowNum: rowNum,
      nextFreeCol: Number(tail.nextFreeCol || 2),
      tailCol: Number(tail.tailCol || 0),
      tailEntryCount: Number(tail.tailEntryCount || 0),
      tailLength: Number(tail.tailLength || 0),
      sheetRowNum: Number((indexedRowInfo && indexedRowInfo.sheetRowNum) || 0)
    }
  };
}

function ptoFastRequestLookupEntriesByAdjusterDatesDirect_(ss, adjusterName, isoDates, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const cleanName = String(adjusterName || '').trim();
  const dates = Array.isArray(isoDates)
    ? isoDates.map(function(value) { return String(value || '').trim(); }).filter(Boolean)
    : [];
  if (!cleanName || !dates.length) return [];
  const rowContext = ptoFastRequestResolveIncomingRowContext_(workbook, cleanName, options);
  if (!rowContext || !Array.isArray(rowContext.entries)) return [];
  const opts = (options && typeof options === 'object') ? options : {};
  const dateSet = new Set(dates);
  return rowContext.entries.filter(function(entry) {
    const dateIso = String((entry && entry.dateIso) || '').trim();
    if (!dateSet.has(dateIso)) return false;
    if (opts.activeOnly && !/^(Approved|Pending|Waitlist(?:ed)?\d*)$/i.test(String((entry && entry.rawStatus) || (entry && entry.status) || '').trim())) {
      return false;
    }
    return true;
  }).sort(function(a, b) {
    const dateCmp = String(a.dateIso || '').localeCompare(String(b.dateIso || ''));
    if (dateCmp !== 0) return dateCmp;
    return Number(a.entryIndex || 0) - Number(b.entryIndex || 0);
  });
}

function ptoFastRequestComputeApprovedTotalsByYearFromEntries_(entries, years, userContext, ss, rulesData) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const list = Array.isArray(entries) ? entries : [];
  const yearSet = new Set((Array.isArray(years) ? years : []).map(function(value) {
    return String(value || '').trim();
  }).filter(Boolean));
  const approvedAnyByDate = Object.create(null);
  const approvedPtoByDate = Object.create(null);
  const context = (userContext && typeof userContext === 'object') ? userContext : {};
  for (let i = 0; i < list.length; i++) {
    const entry = list[i] || {};
    const status = String(entry.rawStatus || entry.status || '').trim();
    const dateIso = String(entry.dateIso || '').trim();
    const yearKey = dateIso.slice(0, 4);
    if (!dateIso || (yearSet.size && !yearSet.has(yearKey)) || !ptoFastRequestIsApprovedStatus_(status)) continue;
    const weight = ptoFastRequestWeight_(entry.type || 'PTO');
    approvedAnyByDate[dateIso] = Math.max(Number(approvedAnyByDate[dateIso] || 0), weight);
    if (ptoFastRequestCountsTowardApprovedPto_(entry.type || 'PTO', context, workbook, rulesData)) {
      approvedPtoByDate[dateIso] = Math.max(Number(approvedPtoByDate[dateIso] || 0), weight);
    }
  }
  const out = Object.create(null);
  Object.keys(approvedAnyByDate).forEach(function(dateIso) {
    const yearKey = String(dateIso || '').slice(0, 4);
    if (!out[yearKey]) out[yearKey] = { approvedAnyUnits: 0, approvedPtoUnits: 0 };
    out[yearKey].approvedAnyUnits = Number(out[yearKey].approvedAnyUnits || 0) + Number(approvedAnyByDate[dateIso] || 0);
  });
  Object.keys(approvedPtoByDate).forEach(function(dateIso) {
    const yearKey = String(dateIso || '').slice(0, 4);
    if (!out[yearKey]) out[yearKey] = { approvedAnyUnits: 0, approvedPtoUnits: 0 };
    out[yearKey].approvedPtoUnits = Number(out[yearKey].approvedPtoUnits || 0) + Number(approvedPtoByDate[dateIso] || 0);
  });
  return out;
}

function ptoFastRequestComputeDailyRecordsFromEntryRows_(entryRows, bucket, isoDates, ss, rulesData) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const dates = Array.isArray(isoDates)
    ? isoDates.map(function(value) { return String(value || '').trim(); }).filter(Boolean)
    : [];
  const bucketKey = ptoFastRequestNormalizeBucketKey_(bucket);
  const dateSet = new Set(dates);
  const maps = ptoFastRequestReadAdjusterContextMaps_(workbook);
  const bucketMap = maps.bucketMap || {};
  const departmentMap = maps.departmentMap || {};
  const out = Object.create(null);
  dates.forEach(function(dateIso) {
    out[`${bucketKey}|${dateIso}`] = {
      bucketKey: bucketKey,
      dateIso: dateIso,
      heldUnits: 0,
      waitlistMaxRank: 0,
      halfDayAmUnits: 0,
      halfDayPmUnits: 0
    };
  });
  const rows = Array.isArray(entryRows) ? entryRows : [];
  for (let i = 0; i < rows.length; i++) {
    const rec = rows[i] || {};
    const dateIso = String(rec.dateIso || '').trim();
    if (!dateSet.has(dateIso)) continue;
    const adjuster = String(rec.adjusterName || rec.adjuster || '').trim();
    if (!adjuster) continue;
    const adjusterKey = ptoFastRequestNormalizeAdjusterKey_(adjuster);
    const rowBucket = String(bucketMap[adjuster] || bucketMap[adjusterKey] || '').trim();
    if (ptoFastRequestNormalizeBucketKey_(rowBucket) !== bucketKey) continue;
    const department = String(departmentMap[adjuster] || departmentMap[adjusterKey] || '').trim();
    if (!ptoFastRequestCountsAgainstAvailability_(rec.type || 'PTO', rowBucket, department, workbook, rulesData)) continue;
    const dailyKey = `${bucketKey}|${dateIso}`;
    const dailyRecord = out[dailyKey] || {
      bucketKey: bucketKey,
      dateIso: dateIso,
      heldUnits: 0,
      waitlistMaxRank: 0,
      halfDayAmUnits: 0,
      halfDayPmUnits: 0
    };
    const status = String(rec.rawStatus || rec.status || '').trim();
    const weight = ptoFastRequestWeight_(rec.type || 'PTO');
    if (ptoFastRequestStatusHoldsCapacity_(status)) {
      dailyRecord.heldUnits = Number(dailyRecord.heldUnits || 0) + weight;
      if (weight === 0.5) {
        const side = ptoFastRequestHalfDaySide_(rec.type || 'PTO');
        if (side === 'AM') dailyRecord.halfDayAmUnits = Number(dailyRecord.halfDayAmUnits || 0) + 0.5;
        if (side === 'PM') dailyRecord.halfDayPmUnits = Number(dailyRecord.halfDayPmUnits || 0) + 0.5;
      }
    }
    const rank = ptoFastRequestWaitlistRank_(status);
    if (rank > 0) {
      dailyRecord.waitlistMaxRank = Math.max(Number(dailyRecord.waitlistMaxRank || 0), rank);
    }
    out[dailyKey] = dailyRecord;
  }
  return out;
}

function ptoFastRequestComputeDailyRecordsFromEntryIndex_(ss, bucket, isoDates, rulesData) {
  const workbook = ss || getConfiguredSpreadsheet_();
  let state = null;
  try { state = ptoFastRequestReadEntryIndexState_(workbook); } catch (_) {}
  const rows = (state && Array.isArray(state.rows)) ? state.rows : [];
  if (!rows.length) return null;
  return ptoFastRequestComputeDailyRecordsFromEntryRows_(rows, bucket, isoDates, workbook, rulesData);
}

function ptoFastRequestComputeDailyRecordsDirect_(ss, bucket, isoDates, rulesData) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) return Object.create(null);
  const bucketKey = ptoFastRequestNormalizeBucketKey_(bucket);
  const maps = ptoFastRequestReadAdjusterContextMaps_(workbook);
  const bucketMap = maps.bucketMap || {};
  const lastRow = Number(reqSheet.getLastRow() || 0);
  if (lastRow < 2) {
    return ptoFastRequestComputeDailyRecordsFromEntryRows_([], bucket, isoDates, workbook, rulesData);
  }
  const colA = reqSheet.getRange(1, 1, lastRow, 1).getValues();
  const entryRows = [];
  for (let r = 1; r < colA.length; r++) {
    const adjuster = String((colA[r] && colA[r][0]) || '').trim();
    if (!adjuster) continue;
    const adjusterKey = ptoFastRequestNormalizeAdjusterKey_(adjuster);
    const rowBucket = String(bucketMap[adjuster] || bucketMap[adjusterKey] || '').trim();
    if (ptoFastRequestNormalizeBucketKey_(rowBucket) !== bucketKey) continue;
    const direct = ptoFastRequestReadEntriesForRowNumDirect_(reqSheet, r + 1, adjuster);
    const entries = Array.isArray(direct.entries) ? direct.entries : [];
    for (let i = 0; i < entries.length; i++) entryRows.push(entries[i]);
  }
  return ptoFastRequestComputeDailyRecordsFromEntryRows_(entryRows, bucket, isoDates, workbook, rulesData);
}

function ptoFastRequestReadAppendRowContext_(ss, rowInfo) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const info = (rowInfo && typeof rowInfo === 'object') ? rowInfo : {};
  const canonicalName = String(info.adjusterName || '').trim();
  const rowNum = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
    ? Number(ptoResolveVerifiedIncomingRowIndex_(workbook, canonicalName, {
        rowNum: Number(info.rowNum || 0),
        reqSheet: reqSheet,
        lockAlreadyHeld: true
      }) || 0)
    : Number(info.rowNum || 0);
  if (!(rowNum > 0)) throw ptoFastRequestMakeFallbackError_('Incoming Requests row is missing from the fast write index.');
  const rowValues = [];
  rowValues[0] = canonicalName;
  const tailCol = Number(info.tailCol || 0);
  if (tailCol > 1) {
    rowValues[tailCol - 1] = String(reqSheet.getRange(rowNum, tailCol).getValue() || '');
  }
  return {
    rowNum: rowNum,
    canonicalName: canonicalName,
    rowValues: rowValues
  };
}

function ptoFastRequestBuildRowIndexUpsertRow_(rowInfo, canonicalName, writeInfo, updatedAtIso) {
  const info = (rowInfo && typeof rowInfo === 'object') ? rowInfo : {};
  const write = (writeInfo && typeof writeInfo === 'object') ? writeInfo : {};
  const name = String(canonicalName || info.adjusterName || '').trim();
  return [
    ptoFastRequestNormalizeAdjusterKey_(name),
    name,
    Number(write.rowNum || info.rowNum || 0),
    Number(write.nextFreeCol || info.nextFreeCol || 2),
    Number(write.tailCol || info.tailCol || 0),
    Number(write.tailEntryCount || info.tailEntryCount || 0),
    Number(write.tailLength || info.tailLength || 0),
    String(updatedAtIso || ptoFastRequestNowIso_())
  ];
}

function ptoFastRequestBuildEntryIndexRowsFromAppends_(appendedEntries, canonicalName, updatedAtIso) {
  const rows = [];
  const list = Array.isArray(appendedEntries) ? appendedEntries : [];
  for (let i = 0; i < list.length; i++) {
    const append = (list[i] && typeof list[i] === 'object') ? list[i] : {};
    const parsed = (append.entry && typeof append.entry === 'object' && String(append.entry.dateIso || append.entry.dateMdy || '').trim())
      ? append.entry
      : ((ptoFastRequestParseEntriesDetailed_(append.rawEntry, canonicalName)[0]) || {});
    if (!String(parsed.dateIso || parsed.dateMdy || '').trim()) continue;
    rows.push(ptoFastRequestEntryIndexRow_({
      adjuster: String(parsed.adjuster || canonicalName || '').trim(),
      dateIso: String(parsed.dateIso || '').trim(),
      dateMdy: String(parsed.dateMdy || '').trim(),
      type: String(parsed.type || 'PTO').trim() || 'PTO',
      submittedMdy: String(parsed.submittedMdy || '').trim(),
      rawStatus: String(parsed.rawStatus || parsed.status || '').trim(),
      status: String(parsed.status || parsed.rawStatus || '').trim(),
      entryIndex: Number(append.entryIndex || 0)
    }, Number(append.rowNum || 0), Number(append.colNum || 0), updatedAtIso));
  }
  return rows;
}

function ptoFastRequestLookupEntriesByAdjusterDates_(ss, adjusterName, isoDates, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const cleanName = String(adjusterName || '').trim();
  if (!cleanName) return [];
  const dates = Array.isArray(isoDates)
    ? isoDates.map(function(value) { return String(value || '').trim(); }).filter(Boolean)
    : [];
  if (!dates.length) return [];
  const opts = (options && typeof options === 'object') ? options : {};
  const adjusterKey = ptoFastRequestNormalizeAdjusterKey_(cleanName);
  const state = ptoFastRequestReadEntryIndexState_(workbook);
  const out = [];
  for (let i = 0; i < dates.length; i++) {
    const key = `${adjusterKey}|${dates[i]}`;
    const hits = state.byAdjusterDate[key] || [];
    for (let j = 0; j < hits.length; j++) {
      const rec = hits[j] || {};
      if (opts.activeOnly && !rec.active) continue;
      out.push(rec);
    }
  }
  out.sort(function(a, b) {
    const dateCmp = String(a.dateIso || '').localeCompare(String(b.dateIso || ''));
    if (dateCmp !== 0) return dateCmp;
    const rowCmp = Number(a.rowNum || 0) - Number(b.rowNum || 0);
    if (rowCmp !== 0) return rowCmp;
    const colCmp = Number(a.colNum || 0) - Number(b.colNum || 0);
    if (colCmp !== 0) return colCmp;
    return Number(a.entryIndex || 0) - Number(b.entryIndex || 0);
  });
  return out;
}

function ptoFastRequestReadDailyIndexMap_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  ptoEnsureFastRequestSupportSheets_(workbook);
  const sh = workbook.getSheetByName(PTO_FAST_REQUEST_DAILY_INDEX_SHEET_());
  const memo = ptoFastRequestSupportMemo_();
  const memoKey = ptoFastRequestSupportSheetMemoKey_(sh, 'daily_index_map');
  if (memo.derivedByKey[memoKey]) return memo.derivedByKey[memoKey];
  const state = ptoFastRequestSupportSheetState_(sh, [0, 1]);
  const values = (state && state.values) || [];
  const out = Object.create(null);
  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const bucketKey = String(row[0] || '').trim();
    const dateIso = String(row[1] || '').trim();
    if (!bucketKey || !dateIso) continue;
    out[`${bucketKey}|${dateIso}`] = {
      bucketKey: bucketKey,
      dateIso: dateIso,
      heldUnits: Number(row[2] || 0),
      waitlistMaxRank: Number(row[3] || 0),
      halfDayAmUnits: Number(row[4] || 0),
      halfDayPmUnits: Number(row[5] || 0),
      sheetRowNum: r + 1
    };
  }
  memo.derivedByKey[memoKey] = out;
  return out;
}

function ptoFastRequestReadTotalsIndexMap_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  ptoEnsureFastRequestSupportSheets_(workbook);
  const sh = workbook.getSheetByName(PTO_FAST_REQUEST_TOTALS_SHEET_());
  const memo = ptoFastRequestSupportMemo_();
  const memoKey = ptoFastRequestSupportSheetMemoKey_(sh, 'totals_index_map');
  if (memo.derivedByKey[memoKey]) return memo.derivedByKey[memoKey];
  const state = ptoFastRequestSupportSheetState_(sh, [0, 1]);
  const values = (state && state.values) || [];
  const out = Object.create(null);
  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const adjusterKey = String(row[0] || '').trim();
    const year = String(row[1] || '').trim();
    if (!adjusterKey || !year) continue;
    out[`${adjusterKey}|${year}`] = {
      adjusterKey: adjusterKey,
      year: year,
      approvedPtoUnits: Number(row[2] || 0),
      approvedAnyUnits: Number(row[3] || 0),
      sheetRowNum: r + 1
    };
  }
  memo.derivedByKey[memoKey] = out;
  return out;
}

function ptoFastRequestEnsureDailyRecord_(dailyIndex, bucketKey, dateIso) {
  const map = dailyIndex || Object.create(null);
  const key = `${String(bucketKey || '').trim()}|${String(dateIso || '').trim()}`;
  if (!map[key]) {
    map[key] = {
      bucketKey: String(bucketKey || '').trim(),
      dateIso: String(dateIso || '').trim(),
      heldUnits: 0,
      waitlistMaxRank: 0,
      halfDayAmUnits: 0,
      halfDayPmUnits: 0
    };
  }
  return map[key];
}

function ptoFastRequestEnsureTotalsRecord_(totalsIndex, adjusterKey, year) {
  const map = totalsIndex || Object.create(null);
  const key = `${String(adjusterKey || '').trim()}|${String(year || '').trim()}`;
  if (!map[key]) {
    map[key] = {
      adjusterKey: String(adjusterKey || '').trim(),
      year: String(year || '').trim(),
      approvedPtoUnits: 0,
      approvedAnyUnits: 0
    };
  }
  return map[key];
}

function ptoFastRequestUpsertRows_(sheet, keyIndexes, rows) {
  const sh = sheet || null;
  const payload = Array.isArray(rows) ? rows : [];
  if (!sh || !payload.length) return { ok: true, updated: 0, appended: 0 };
  const state = ptoFastRequestSupportSheetState_(sh, keyIndexes || []);
  const makeKey = (state && typeof state.makeKey === 'function')
    ? state.makeKey
    : function(row) {
        return (keyIndexes || []).map(function(idx) {
          return String((row && row[idx]) || '').trim();
        }).join('|');
      };
  const width = Math.max(Number((state && state.width) || 0), Number(sh.getLastColumn() || 0), payload[0].length, 1);
  const currentMaxCols = Math.max(Number(sh.getMaxColumns() || 0), Number(sh.getLastColumn() || 0), 1);
  if (width > currentMaxCols && typeof sh.insertColumnsAfter === 'function') {
    sh.insertColumnsAfter(currentMaxCols, width - currentMaxCols);
  }
  const updates = [];
  const appendRows = [];
  for (let i = 0; i < payload.length; i++) {
    const rowOut = new Array(width).fill('');
    for (let c = 0; c < payload[i].length; c++) rowOut[c] = payload[i][c];
    const key = makeKey(rowOut);
    const existingRowNum = key ? Number((((state || {}).rowNumByKey) || {})[key] || 0) : 0;
    if (key && existingRowNum > 1) {
      updates.push({ rowNum: existingRowNum, row: rowOut });
    } else {
      appendRows.push(rowOut);
    }
  }
  if (updates.length) ptoFastRequestWriteRowGroups_(sh, width, updates);
  if (appendRows.length) {
    sh.getRange(Math.max(sh.getLastRow(), 0) + 1, 1, appendRows.length, width).setValues(appendRows);
  }
  ptoFastRequestClearSupportSheetMemo_(sh);
  return { ok: true, updated: updates.length, appended: appendRows.length };
}

function ptoFastRequestFinalizeMutation_() {
  return ptoWithFastRequestIndexMutation_(function() {
    if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    return ptoGetDataVersion_();
  });
}

function ptoRebuildFastRequestIndexesInternal_(ss, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const opts = (options && typeof options === 'object') ? options : {};
  const startedAt = Date.now();
  const sheets = ptoEnsureFastRequestSupportSheets_(workbook);
  const migration = ptoFastRequestMigrateIncomingRequestsToPackedLayout_(workbook, { force: false });
  const backupImport = ptoFastRequestImportBackupIntoIncomingRequests_(workbook, '', { force: false, throwIfMissing: false });
  const compaction = ptoFastRequestCompactIncomingRequestsPackedOnly_(workbook, { recordRepair: false });
  const incomingSh = workbook.getSheetByName('Incoming Requests');
  if (!incomingSh) throw new Error('Incoming Requests sheet not found.');
  const incomingValues = ptoReadSheetValuesDirect_(incomingSh);
  const rowIndexRows = ptoFastRequestBuildRowIndexRows_(incomingValues);
  const computed = ptoFastRequestBuildDailyTotalsAndEntryRows_(workbook, incomingValues);

  ptoFastRequestReplaceSheetBody_(sheets[PTO_FAST_REQUEST_ROW_INDEX_SHEET_()], rowIndexRows);
  ptoFastRequestReplaceSheetBody_(sheets[PTO_FAST_REQUEST_DAILY_INDEX_SHEET_()], computed.dailyRows);
  ptoFastRequestReplaceSheetBody_(sheets[PTO_FAST_REQUEST_TOTALS_SHEET_()], computed.totalRows);
  ptoFastRequestReplaceSheetBody_(sheets[PTO_FAST_REQUEST_ENTRY_INDEX_SHEET_()], computed.entryRows);
  ptoFastRequestWriteStatePatch_(workbook, {
    ready: 'TRUE',
    dirty: 'FALSE',
    last_rebuild_at_iso: ptoFastRequestNowIso_(),
    last_rebuild_duration_ms: String(Date.now() - startedAt),
    last_dirty_reason: ''
  });
  if (opts.enableFlag !== false) ptoFastRequestSetConfigFlag_(workbook, true);
  ptoFastRequestFinalizeMutation_();
  return {
    ok: true,
    migration: migration,
    backupImport: backupImport,
    compaction: compaction,
    rowIndexCount: rowIndexRows.length,
    dailyIndexCount: computed.dailyRows.length,
    totalsCount: computed.totalRows.length,
    entryIndexCount: computed.entryRows.length,
    tookMs: Date.now() - startedAt
  };
}

function rebuildFastRequestIndexes() {
  ptoRequireRole_(['ADMIN', 'WFM']);
  return ptoRebuildFastRequestIndexesInternal_(getConfiguredSpreadsheet_(), { enableFlag: true });
}

function setupFastRequestWriteEngine() {
  ptoRequireRole_(['ADMIN', 'WFM']);
  const ss = getConfiguredSpreadsheet_();
  ptoEnsureFastRequestSupportSheets_(ss);
  ptoFastRequestSetConfigFlag_(ss, false);
  const rebuild = ptoRebuildFastRequestIndexesInternal_(ss, { enableFlag: true });
  const triggerRes = ptoFastRequestEnsureTriggers_(ss);
  return {
    ok: true,
    rebuild: rebuild,
    triggers: triggerRes,
    enabled: ptoFastRequestGetConfigFlag_(ss)
  };
}

function migrateIncomingRequestsToPackedLayout() {
  ptoRequireRole_(['ADMIN', 'WFM']);
  const ss = getConfiguredSpreadsheet_();
  const migrated = ptoFastRequestMigrateIncomingRequestsToPackedLayout_(ss, { force: false });
  const rebuild = ptoRebuildFastRequestIndexesInternal_(ss, { enableFlag: true });
  return {
    ok: true,
    migrated: migrated,
    rebuild: rebuild,
    layoutVersion: ptoFastRequestIncomingLayoutVersion_(ss)
  };
}

function importIncomingRequestsBackupSheet(sheetName) {
  ptoRequireRole_(['ADMIN', 'WFM']);
  const ss = getConfiguredSpreadsheet_();
  const imported = ptoFastRequestImportBackupIntoIncomingRequests_(ss, sheetName, {
    force: true,
    throwIfMissing: true
  });
  const rebuild = ptoRebuildFastRequestIndexesInternal_(ss, { enableFlag: true });
  return {
    ok: true,
    imported: imported,
    rebuild: rebuild,
    layoutVersion: ptoFastRequestIncomingLayoutVersion_(ss)
  };
}

function repairFastRequestWritePath() {
  ptoRequireRole_(['ADMIN', 'WFM']);
  const ss = getConfiguredSpreadsheet_();
  ptoFastRequestEnsureSupportInfra_(ss);
  const compacted = ptoFastRequestCompactIncomingRequestsPackedOnly_(ss, { recordRepair: true });
  const rebuild = ptoRebuildFastRequestIndexesInternal_(ss, { enableFlag: true });
  return {
    ok: true,
    compacted: compacted,
    rebuild: rebuild,
    health: getFastRequestWriteHealth()
  };
}

function getFastRequestWriteHealth() {
  ptoRequireRole_(['ADMIN', 'WFM']);
  const ss = getConfiguredSpreadsheet_();
  const state = ptoFastRequestStateMap_(ss);
  return {
    ok: true,
    enabled: ptoFastRequestGetConfigFlag_(ss),
    ready: ptoFastRequestStateBool_(state, 'ready', false),
    dirty: ptoFastRequestStateBool_(state, 'dirty', true),
    layoutVersion: ptoFastRequestIncomingLayoutVersion_(ss),
    queueDepth: ptoFastRequestQueueDepth_(ss),
    lastRebuildAtIso: String(state.last_rebuild_at_iso || '').trim(),
    lastRebuildDurationMs: Number(state.last_rebuild_duration_ms || 0),
    lastDirtyReason: String(state.last_dirty_reason || '').trim(),
    lastRepairAtIso: String(state.last_repair_at_iso || '').trim()
  };
}

function rollbackIncomingRequestsPackedLayout() {
  ptoRequireRole_(['ADMIN', 'WFM']);
  const ss = getConfiguredSpreadsheet_();
  const backupName = String(ptoFastRequestStateValue_(ss, PTO_FAST_REQUEST_LAYOUT_BACKUP_KEY_(), '') || '').trim();
  if (!backupName) throw new Error('No Incoming Requests backup is recorded for rollback.');
  const backupSheet = ss.getSheetByName(backupName);
  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!backupSheet || !reqSheet) throw new Error('Incoming Requests rollback sheets are unavailable.');
  const backupValues = ptoReadSheetValuesDirect_(backupSheet);
  const currentValues = ptoReadSheetValuesDirect_(reqSheet);
  const merged = ptoFastRequestBuildMergedIncomingValues_(currentValues, backupValues);
  ptoFastRequestReplaceSheetValues_(reqSheet, merged.values);
  ptoFastRequestSetConfigFlag_(ss, false);
  ptoFastRequestWriteStatePatch_(ss, {
    incoming_layout_version: '',
    incoming_layout_rolled_back_at_iso: ptoFastRequestNowIso_(),
    incoming_layout_backup_imported_sheet: '',
    incoming_layout_backup_imported_at_iso: '',
    ready: 'FALSE',
    dirty: 'TRUE',
    last_dirty_reason: 'incoming_layout_rollback'
  });
  ptoFastRequestFinalizeMutation_();
  return {
    ok: true,
    restoredFromSheet: backupName,
    mergedCurrentEntries: true,
    addedEntryCount: Number(merged.addedEntryCount || 0),
    enabled: ptoFastRequestGetConfigFlag_(ss),
    layoutVersion: ptoFastRequestIncomingLayoutVersion_(ss)
  };
}

function ptoFastRequestQueueDepth_(ss) {
  const sh = ptoFastRequestQueueSheet_(ss || getConfiguredSpreadsheet_());
  const values = ptoReadSheetValuesDirect_(sh);
  let pending = 0;
  for (let r = 1; r < values.length; r++) {
    const status = String((values[r] && values[r][2]) || '').trim().toUpperCase();
    if (status !== 'DONE') pending++;
  }
  return pending;
}

function ptoFastRequestDispatchQueueJob_(ss, jobType, payload) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const type = String(jobType || '').trim();
  const data = (payload && typeof payload === 'object') ? payload : {};
  if (type === 'audit_event') {
    ptoWriteAuditEvent_(data.event || data);
    return { ok: true, type: type };
  }
  if (type === 'manager_status_email') {
    const action = String(data.action || '').trim().toLowerCase();
    const params = Object.assign(
      {},
      ((data.params && typeof data.params === 'object') ? data.params : data),
      { __queueDispatch: true }
    );
    let res = null;
    if (action === 'approved') res = ptoSendApprovalManagerEmail_(params);
    else if (action === 'denied') res = ptoSendDeniedManagerEmail_(params);
    else if (action === 'cancelled') res = ptoSendCancelledManagerEmail_(params);
    else if (action === 'waitlisted') res = ptoSendWaitlistedManagerEmail_(params);
    else throw new Error('Unsupported queue email action: ' + action);
    if (!res || res.ok === false) throw new Error((res && res.message) || 'Queued email send failed.');
    return { ok: true, type: type, action: action };
  }
  if (type === 'rebuild_indexes') {
    return ptoRebuildFastRequestIndexesInternal_(workbook, { enableFlag: true });
  }
  if (type === 'manager_bulk_calloff_override') {
    if (typeof managerProcessQueuedBulkCallOffsOverride_ !== 'function') {
      throw new Error('Bulk call-off processor is unavailable.');
    }
    return managerProcessQueuedBulkCallOffsOverride_(data);
  }
  throw new Error('Unsupported queue job type: ' + type);
}

function processFastRequestSideEffects(limit) {
  if (typeof ptoShouldAbortForSiteRestart_ === 'function' && ptoShouldAbortForSiteRestart_()) {
    return {
      ok: true,
      skipped: true,
      reason: 'site_restart',
      processed: 0,
      succeeded: 0,
      retried: 0,
      queueDepth: null
    };
  }
  const lock = ptoFastRequestQueueProcessorLock_();
  let lockAcquired = false;
  try {
    if (lock) {
      if (typeof lock.tryLock === 'function') {
        lockAcquired = lock.tryLock(500);
      } else if (typeof lock.waitLock === 'function') {
        lock.waitLock(500);
        lockAcquired = true;
      } else {
        lockAcquired = true;
      }
    } else {
      lockAcquired = true;
    }
    if (!lockAcquired) {
      return {
        ok: true,
        skipped: true,
        reason: 'queue_locked',
        processed: 0,
        succeeded: 0,
        retried: 0,
        queueDepth: null
      };
    }

    let ss;
    try {
      ss = getConfiguredSpreadsheet_();
    } catch (e) {
      if (ptoFastRequestIsSpreadsheetBusyError_(e)) {
        return {
          ok: true,
          skipped: true,
          reason: 'spreadsheet_busy',
          processed: 0,
          succeeded: 0,
          retried: 0,
          queueDepth: null
        };
      }
      throw e;
    }
    const sh = ptoFastRequestQueueSheet_(ss);
    const values = ptoReadSheetValuesDirect_(sh);
    const maxJobs = Math.max(1, Number(limit || 25));
    const now = new Date();
    let processed = 0;
    let succeeded = 0;
    let retried = 0;
    for (let r = 1; r < values.length && processed < maxJobs; r++) {
      if (typeof ptoShouldAbortForSiteRestart_ === 'function' && ptoShouldAbortForSiteRestart_()) {
        return {
          ok: true,
          skipped: true,
          reason: 'site_restart',
          processed: processed,
          succeeded: succeeded,
          retried: retried,
          queueDepth: ptoFastRequestQueueDepth_(ss)
        };
      }
      const rowNum = r + 1;
      const row = values[r] || [];
      const status = String(row[2] || '').trim().toUpperCase();
      if (status === 'DONE' || status === 'PROCESSING') continue;
      const nextRunAtIso = String(row[5] || '').trim();
      if (nextRunAtIso) {
        const nextRun = new Date(nextRunAtIso);
        if (!isNaN(nextRun) && nextRun > now) continue;
      }
      const jobType = String(row[1] || '').trim();
      let payload = {};
      try { payload = JSON.parse(String(row[3] || '{}')); } catch (_) { payload = {}; }
      sh.getRange(rowNum, 3, 1, 5).setValues([['PROCESSING', String(row[3] || '{}'), Number(row[4] || 0), ptoFastRequestNowIso_(), '']]);
      try {
        ptoFastRequestDispatchQueueJob_(ss, jobType, payload);
        sh.getRange(rowNum, 3, 1, 5).setValues([['DONE', String(row[3] || '{}'), Number(row[4] || 0), ptoFastRequestNowIso_(), '']]);
        succeeded++;
      } catch (e) {
        const attempts = Number(row[4] || 0) + 1;
        const delayMinutes = Math.min(60, Math.max(1, attempts));
        const nextRun = new Date(Date.now() + delayMinutes * 60000).toISOString();
        sh.getRange(rowNum, 3, 1, 5).setValues([[
          'PENDING',
          String(row[3] || '{}'),
          attempts,
          nextRun,
          (e && e.message) ? e.message : String(e)
        ]]);
        retried++;
      }
      processed++;
    }
    return {
      ok: true,
      processed: processed,
      succeeded: succeeded,
      retried: retried,
      queueDepth: ptoFastRequestQueueDepth_(ss)
    };
  } finally {
    if (lockAcquired && lock && typeof lock.releaseLock === 'function') {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function ptoFastRequestLookupRowInfo_(ss, adjusterName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const map = ptoFastRequestReadRowIndexMap_(workbook);
  const clean = (typeof ptoIncomingRequestExpectedAdjusterName_ === 'function')
    ? ptoIncomingRequestExpectedAdjusterName_(adjusterName)
    : String(adjusterName || '').trim();
  if (!clean) return null;
  if (Object.prototype.hasOwnProperty.call(map.exact, clean)) return map.exact[clean];
  const normalized = ptoFastRequestNormalizeAdjusterKey_(clean);
  if (normalized && Object.prototype.hasOwnProperty.call(map.normalized, normalized)) return map.normalized[normalized];
  return null;
}

function ptoFastRequestRunWithWriteLock_(fn) {
  const lock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
    ? ptoGetIncomingRequestWriteLock_()
    : ((typeof LockService !== 'undefined' && typeof LockService.getScriptLock === 'function')
        ? LockService.getScriptLock()
        : null);
  if (!lock) return (typeof fn === 'function') ? fn() : null;
  let lockAcquired = false;
  try {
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
      throw ptoFastRequestMakeFallbackError_('Another PTO update is still in progress. Please retry in a moment.');
    }
    return (typeof fn === 'function') ? fn() : null;
  } finally {
    if (lockAcquired && lock && typeof lock.releaseLock === 'function') {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function ptoFastRequestVerifyIncomingWrite_(sheet, rowNum, startCol, expectedCells) {
  const sh = sheet || null;
  const expected = Array.isArray(expectedCells) ? expectedCells.slice() : [];
  if (!sh || !(rowNum > 0) || !(startCol > 0) || !expected.length) return true;
  try {
    if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.flush === 'function') {
      SpreadsheetApp.flush();
    }
  } catch (_) {}
  const actual = sh.getRange(rowNum, startCol, 1, expected.length).getValues()[0] || [];
  for (let i = 0; i < expected.length; i++) {
    const expectedValue = String(expected[i] == null ? '' : expected[i]);
    const actualValue = String(actual[i] == null ? '' : actual[i]);
    if (actualValue !== expectedValue) {
      throw ptoFastRequestMakeFallbackError_(
        `Incoming Requests write verification failed at row ${rowNum}, col ${startCol + i}.`
      );
    }
  }
  return true;
}

function ptoFastRequestAppendCellsToIncomingRow_(ss, rowNum, rowValues, newCells, rowInfo) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const currentInfo = (rowInfo && typeof rowInfo === 'object') ? rowInfo : {};
  const requestedAdjuster = (typeof ptoIncomingRequestExpectedAdjusterName_ === 'function')
    ? ptoIncomingRequestExpectedAdjusterName_(currentInfo.adjusterName || (rowValues && rowValues[0]) || '')
    : String(currentInfo.adjusterName || (rowValues && rowValues[0]) || '').trim();
  const verifiedRowNum = (typeof ptoResolveVerifiedIncomingRowIndex_ === 'function')
    ? Number(ptoResolveVerifiedIncomingRowIndex_(workbook, requestedAdjuster, {
        rowNum: rowNum,
        reqSheet: reqSheet,
        lockAlreadyHeld: true
      }) || 0)
    : Number(rowNum || 0);
  if (!(verifiedRowNum > 0)) {
    throw ptoFastRequestMakeFallbackError_('Incoming Requests row is missing from the fast write index.');
  }
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(reqSheet, verifiedRowNum, requestedAdjuster);
  }
  const cells = Array.isArray(newCells) ? newCells.slice() : [];
  let row = Array.isArray(rowValues) ? rowValues.slice() : [];
  if (Number(verifiedRowNum || 0) !== Number(rowNum || 0) || !row.length) {
    const lastCol = Math.max(Number(reqSheet.getLastColumn() || 0), 1);
    row = reqSheet.getRange(verifiedRowNum, 1, 1, lastCol).getValues()[0] || [];
  }
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_([row], 1, requestedAdjuster);
  }
  if (typeof ptoAssertIncomingRowCellsMatchAdjuster_ === 'function') {
    ptoAssertIncomingRowCellsMatchAdjuster_(row, String(row[0] || requestedAdjuster).trim(), ptoFastRequestParseEntriesDetailed_);
  }
  if (!cells.length) {
    const tail = ptoFastRequestReadTailMetaFromRow_(row);
    return {
      rowNum: verifiedRowNum,
      startCol: 0,
      nextFreeCol: Number(tail.nextFreeCol || 2),
      tailCol: Number(tail.tailCol || 0),
      tailEntryCount: Number(tail.tailEntryCount || 0),
      tailLength: Number(tail.tailLength || 0),
      touchedCols: [],
      appendedEntries: []
    };
  }
  const rowTail = ptoFastRequestReadTailMetaFromRow_(row);
  let tailCol = Number(rowTail.tailCol || 0);
  let tailRaw = tailCol > 1 ? String(row[tailCol - 1] || '').trim() : '';
  let tailEntries = tailRaw
    ? ptoFastRequestParseEntriesDetailed_(tailRaw, String(row[0] || '').trim())
    : [];
  if (tailRaw && !tailEntries.length) {
    tailCol = 0;
    tailRaw = '';
  }
  let currentCol = tailCol > 1 ? tailCol : 2;
  let currentSerializedEntries = tailEntries.length
    ? tailEntries.map(function(entry) { return ptoFastRequestSerializeEntry_(entry, String(row[0] || '').trim()); })
    : [];
  const writesByCol = Object.create(null);
  const touchedCols = [];
  const appendedEntries = [];
  const flushCurrentSegment = function() {
    if (!(currentCol > 1)) currentCol = 2;
    if (!currentSerializedEntries.length) return;
    const packed = currentSerializedEntries.join(' | ');
    writesByCol[currentCol] = packed;
    if (touchedCols.indexOf(currentCol) < 0) touchedCols.push(currentCol);
  };
  const moveToNextSegment = function() {
    flushCurrentSegment();
    currentCol = currentCol + 1;
    currentSerializedEntries = [];
  };
  for (let i = 0; i < cells.length; i++) {
    const rawEntry = (typeof ptoSanitizeIncomingRequestCellForWrite_ === 'function')
      ? ptoSanitizeIncomingRequestCellForWrite_(cells[i])
      : String(cells[i] || '').trim();
    if (!rawEntry) continue;
    if (currentSerializedEntries.length && !ptoFastRequestSegmentCanAccept_(currentSerializedEntries, rawEntry)) {
      moveToNextSegment();
    }
    if (!currentSerializedEntries.length && rawEntry.length > PTO_FAST_REQUEST_SEGMENT_MAX_CHARS_()) {
      throw new Error('Incoming Requests segment write exceeded the maximum packed size.');
    }
    if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
      ptoAssertIncomingCellMatchesAdjuster_(rawEntry, String(row[0] || requestedAdjuster).trim(), ptoFastRequestParseEntriesDetailed_);
    }
    currentSerializedEntries.push(rawEntry);
    const parsedEntry = ptoFastRequestParseEntriesDetailed_(rawEntry, String(row[0] || '').trim())[0] || {};
    appendedEntries.push({
      rowNum: Number(verifiedRowNum || 0),
      colNum: Number(currentCol || 0),
      entryIndex: currentSerializedEntries.length - 1,
      entry: parsedEntry,
      rawEntry: rawEntry
    });
  }
  flushCurrentSegment();
  const orderedCols = touchedCols.slice().sort(function(a, b) { return a - b; });
  const startCol = orderedCols[0];
  const endCol = orderedCols[orderedCols.length - 1];
  const requiredLastCol = endCol;
  const maxCols = Math.max(Number(reqSheet.getMaxColumns() || 0), Number(reqSheet.getLastColumn() || 0), 1);
  if (requiredLastCol > maxCols && typeof reqSheet.insertColumnsAfter === 'function') {
    reqSheet.insertColumnsAfter(maxCols, requiredLastCol - maxCols);
  }
  const expected = [];
  for (let col = startCol; col <= endCol; col++) {
    expected.push(Object.prototype.hasOwnProperty.call(writesByCol, col) ? writesByCol[col] : String(row[col - 1] || ''));
  }
  reqSheet.getRange(verifiedRowNum, startCol, 1, expected.length).setValues([expected]);
  ptoFastRequestVerifyIncomingWrite_(reqSheet, verifiedRowNum, startCol, expected);
  const tailColOut = endCol;
  const tailRawOut = String(writesByCol[tailColOut] || '').trim();
  const tailEntriesOut = tailRawOut
    ? ptoFastRequestParseEntriesDetailed_(tailRawOut, String(row[0] || '').trim())
    : [];
  return {
    rowNum: verifiedRowNum,
    startCol: startCol,
    nextFreeCol: endCol + 1,
    tailCol: tailColOut,
    tailEntryCount: tailEntriesOut.length,
    tailLength: tailRawOut.length,
    touchedCols: orderedCols,
    appendedEntries: appendedEntries
  };
}

function ptoFastRequestBuildMeta_(source, dataVersion, startedAt, path, partial) {
  const featureFlags = (typeof ptoGetFeatureFlags_ === 'function')
    ? ptoGetFeatureFlags_(getConfiguredSpreadsheet_())
    : { EnableCommandPalette: true, EnableSmartWorkbench: true, EnableWorkspaceMemory: true };
  return ptoBuildResponseMeta_({
    partial: partial !== false,
    source: source,
    dataVersion: dataVersion,
    featureFlags: featureFlags,
    serverMs: Date.now() - Number(startedAt || Date.now()),
    path: path || ''
  });
}

function ptoFastRequestCollectHolidaySet_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sh = workbook.getSheetByName('Holidays');
  const out = new Set();
  if (!sh || sh.getLastRow() < 2) return out;
  const values = ptoReadSheetValuesDirect_(sh);
  for (let r = 1; r < values.length; r++) {
    const dateCell = values[r] && values[r][1];
    const dateObj = new Date(dateCell);
    if (isNaN(dateObj)) continue;
    dateObj.setHours(0, 0, 0, 0);
    out.add(dateObj.toDateString());
  }
  return out;
}

function ptoFastRequestReadCapacityRules_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const primary = workbook.getSheetByName('Bucket Capacity');
  const alternate = workbook.getSheetByName('BucketCapacity');
  const sh = primary || alternate;
  if (!sh || sh.getLastRow() < 2) return [];
  const values = ptoReadSheetValuesDirect_(sh);
  return values.slice(1).map(function(row) { return (row || []).slice(0, 5); }).filter(function(row) {
    return String(row[0] || '').trim() !== '';
  });
}

function ptoBuildAdjusterFastSubmitContext_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const auth = (typeof ptoAdjusterRequireAccess_ === 'function')
    ? ptoAdjusterRequireAccess_()
    : ptoRequireRole_(['ADJUSTER', 'ADMIN']);
  const email = String((auth && auth.email) || Session.getActiveUser().getEmail() || '').trim();
  const role = String((auth && auth.role) || getUserRole(email).role || '').trim().toUpperCase();
  const adjusterValues = ptoReadSheetValuesDirect_(workbook.getSheetByName('Adjusters'));
  const managerValues = ptoReadSheetValuesDirect_(workbook.getSheetByName('Managers'));
  if (!adjusterValues || adjusterValues.length < 2) throw new Error('Adjusters sheet not found.');
  const managerBucketMap = Object.create(null);
  if (managerValues.length > 1) {
    const mgrHeaders = (managerValues[0] || []).map(function(header) { return String(header || '').trim(); });
    const mgrNameIdx = ptoFastFindHeaderIndex_(mgrHeaders, ['Manager Name', 'Manager', 'Name'], 0);
    const mgrBucketIdx = ptoFastFindHeaderIndex_(mgrHeaders, ['Bucket', 'Team', 'Bucket/Team'], 3);
    for (let r = 1; r < managerValues.length; r++) {
      const row = managerValues[r] || [];
      const managerName = String(row[mgrNameIdx] || '').trim();
      if (!managerName) continue;
      managerBucketMap[managerName] = String(row[mgrBucketIdx] || '').trim();
      managerBucketMap[ptoFastRequestNormalizeAdjusterKey_(managerName)] = String(row[mgrBucketIdx] || '').trim();
    }
  }
  const headers = (adjusterValues[0] || []).map(function(header) { return String(header || '').trim(); });
  const nameIdx = ptoFastFindHeaderIndex_(headers, ['Adjuster', 'Employee', 'Name'], 0);
  const managerIdx = ptoFastFindHeaderIndex_(headers, ['Manager'], 1);
  const emailIdx = ptoFastFindHeaderIndex_(headers, ['Work Email', 'Email'], 2);
  const departmentIdx = ptoFastFindHeaderIndex_(headers, ['Department', 'Dept'], -1);
  const finalWrittenIdx = ptoFastFindHeaderIndex_(headers, ['Final Written', 'FinalWritten'], -1);
  const bucketIdx = ptoFastFindHeaderIndex_(headers, ['Bucket', 'Team', 'Bucket/Team'], -1);
  const bucketOverrideIdx = ptoFastFindHeaderIndex_(headers, ['Bucket Override', 'BucketOverride'], -1);
  const statusIdx = ptoFastFindHeaderIndex_(headers, ['Status', 'Employment Status', 'Roster Status', 'Active'], -1);
  const bodyRows = adjusterValues.slice(1);

  let userRow = null;
  if (auth && auth.access && Array.isArray(auth.access.row)) {
    userRow = auth.access.row;
  }
  if (!userRow && role === 'ADMIN') {
    const wanted = (typeof adminGetAdjusterContext_ === 'function')
      ? String(adminGetAdjusterContext_() || '').trim().toLowerCase()
      : '';
    if (wanted) {
      for (let i = 0; i < bodyRows.length; i++) {
        const candidate = bodyRows[i] || [];
        if (String(candidate[nameIdx] || '').trim().toLowerCase() === wanted) {
          userRow = candidate;
          break;
        }
      }
    }
    if (!userRow && typeof adminResolveProxyAdjuster_ === 'function') {
      userRow = adminResolveProxyAdjuster_(bodyRows, nameIdx);
    }
  }
  if (!userRow && emailIdx >= 0) {
    const cleanEmail = String(email || '').toLowerCase().trim();
    for (let i = 0; i < bodyRows.length; i++) {
      const candidate = bodyRows[i] || [];
      if (String(candidate[emailIdx] || '').toLowerCase().trim() === cleanEmail) {
        userRow = candidate;
        break;
      }
    }
  }
  if (!userRow) throw new Error((typeof ptoAdjusterNoAccessMessage_ === 'function') ? ptoAdjusterNoAccessMessage_() : 'No access. See your manager if needed.');
  if (typeof ptoRosterRowIsInactive_ === 'function' && ptoRosterRowIsInactive_(userRow, statusIdx, headers[statusIdx] || '')) {
    throw new Error((typeof ptoAdjusterInactiveMessage_ === 'function') ? ptoAdjusterInactiveMessage_() : 'Marked inactive. See your manager for access.');
  }

  const userName = String(userRow[nameIdx] || '').trim();
  const managerName = String(userRow[managerIdx] || '').trim();
  const directBucket = String(
    (bucketOverrideIdx >= 0 ? userRow[bucketOverrideIdx] : '')
    || (bucketIdx >= 0 ? userRow[bucketIdx] : '')
    || ''
  ).trim();
  const managerBucket = String(managerBucketMap[managerName] || managerBucketMap[ptoFastRequestNormalizeAdjusterKey_(managerName)] || '').trim();
  const department = departmentIdx >= 0 ? String(userRow[departmentIdx] || '').trim() : '';
  const finalWrittenValue = finalWrittenIdx >= 0 ? userRow[finalWrittenIdx] : false;
  const finalWrittenText = String(finalWrittenValue == null ? '' : finalWrittenValue).trim().toLowerCase();
  const finalWritten = (finalWrittenValue === true || finalWrittenText === 'true' || finalWrittenText === 'yes' || finalWrittenText === 'y' || finalWrittenText === '1');

  const approvalCriteria = (typeof ptoGetApprovalCriteria_ === 'function')
    ? (ptoGetApprovalCriteria_(workbook) || {})
    : {};
  const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
    ? ptoGetAvailabilityCountingRules_(workbook)
    : { hasRules: false, rules: [], compiled: [] };
  const leaveRulesData = (typeof ptoGetAdjusterLeaveRules_ === 'function')
    ? ptoGetAdjusterLeaveRules_(workbook)
    : { hasRules: false, rules: [], compiled: [] };
  return {
    auth: auth,
    email: email,
    role: role,
    user: {
      name: userName,
      bucket: directBucket || managerBucket,
      department: department,
      finalWritten: finalWritten
    },
    config: {
      autoApprovalLimit: Number(approvalCriteria.autoApprovalDays || 12),
      minimumDaysBefore: Number(approvalCriteria.minimumDaysBefore || 1),
      noRequestsAfterIso: String(approvalCriteria.noRequestsAfterIso || '').trim()
    },
    availabilityRulesData: availabilityRulesData,
    leaveRulesData: leaveRulesData,
    holidaySet: ptoFastRequestCollectHolidaySet_(workbook),
    capacityRules: ptoFastRequestReadCapacityRules_(workbook)
  };
}

function ptoMaybeFastAdjusterSubmitRequest_(payload) {
  const startedAt = (typeof adjusterPerfNow_ === 'function') ? adjusterPerfNow_() : Date.now();
  const ss = getConfiguredSpreadsheet_();
  const pathStatus = ptoFastRequestGetPathStatus_(ss);
  try {
    const pathMode = pathStatus.ok ? 'fast' : 'degraded_fast';
    if (!pathStatus.ok) ptoFastRequestEnsureSupportInfra_(ss);
    const ctx = ptoBuildAdjusterFastSubmitContext_(ss);
    return ptoFastAdjusterSubmitRequestInternal_(ss, payload, ctx, startedAt, {
      pathMode: pathMode,
      pathStatus: pathStatus
    });
  } catch (e) {
    if (e && e.ptoFastFallback) {
      ptoFastRequestMarkDirty_(String(e.message || 'fast_adjuster_fallback'), { ss: ss, queueRebuild: true });
      return null;
    }
    throw e;
  }
}

function ptoFastAdjusterSubmitRequestInternal_(ss, payload, ctx, startedAt, options) {
  return ptoFastRequestRunWithWriteLock_(function() {
    const workbook = ss || getConfiguredSpreadsheet_();
    const opts = (options && typeof options === 'object') ? options : {};
    const pathMode = String(opts.pathMode || 'fast').trim() || 'fast';
    const pathStatus = (opts.pathStatus && typeof opts.pathStatus === 'object') ? opts.pathStatus : { ok: true };
    const request = Array.isArray(payload) ? { dates: payload } : ((payload && typeof payload === 'object') ? Object.assign({}, payload) : {});
    const dates = Array.isArray(request.dates) ? request.dates : [];
    const duration = String(request.duration || 'full').toLowerCase() === 'half' ? 'half' : 'full';
    let halfDaySide = String(request.halfDaySide || '').trim().toUpperCase();
    if (duration === 'half' && halfDaySide !== 'AM' && halfDaySide !== 'PM') {
      throw new Error('AM or PM is required for half-day requests.');
    }
    const selectedLeaveTypeRaw = String(request.leaveType || 'PTO').trim() || 'PTO';
    const selectedLeave = (typeof ptoResolveAdjusterLeaveType_ === 'function')
      ? ptoResolveAdjusterLeaveType_(selectedLeaveTypeRaw, {
          bucket: String((((ctx || {}).user || {}).bucket) || '').trim(),
          department: String((((ctx || {}).user || {}).department) || '').trim()
        }, {
          ss: workbook,
          rulesData: ctx.leaveRulesData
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
    const finalWrittenMessage = leaveType === 'PTO'
      ? 'Unable to review any PTO requests at this time, please see your manager.'
      : ('Unable to review any ' + leaveType + ' requests at this time, please see your manager.');
    const user = (ctx && ctx.user) || {};
    const actorEmail = String((ctx && ctx.email) || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
    if (!user.name || !user.bucket) throw ptoFastRequestMakeFallbackError_('Unable to resolve adjuster submit context.');

  const blockedDates = (dates || [])
    .map(function(v) { return new Date(v); })
    .filter(function(dateObj) { return !isNaN(dateObj); })
    .map(function(dateObj) {
      dateObj.setHours(0, 0, 0, 0);
      return dateObj;
    })
    .filter(function(dateObj) {
      if (typeof hbCanAdjusterRequestDate_ === 'function') return !hbCanAdjusterRequestDate_(workbook, dateObj);
      return false;
    })
    .map(function(dateObj) { return dateObj.toDateString(); });
  if (blockedDates.length) {
    const uniq = Array.from(new Set(blockedDates)).sort(function(a, b) { return new Date(a) - new Date(b); });
    throw new Error('Holiday Bid dates are not currently open for requests: ' + uniq.join(', '));
  }

  const currentYear = new Date().getFullYear();
  const now = new Date();
  const minimumDaysBefore = Math.max(0, Number((((ctx || {}).config || {}).minimumDaysBefore) || 1));
  const holidaySet = (ctx && ctx.holidaySet) || new Set();
  const noRequestsAfterIso = String((((ctx || {}).config || {}).noRequestsAfterIso) || '').trim();
  const submittedDateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'M/d/yyyy');
  const submittedAtIso = new Date().toISOString();
  const duplicateApprovedReason = (typeof ptoAutoDenyApprovedDuplicateReason_ === 'function')
    ? ptoAutoDenyApprovedDuplicateReason_()
    : 'Adjuster is already off this date. Please cancel if time-off needs to be resubmitted differently.';
  const requestedDatesIso = (dates || []).map(function(v) {
    const dateObj = new Date(v);
    return isNaN(dateObj) ? '' : Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }).filter(Boolean);
  const rowContext = (pathMode === 'degraded_fast')
    ? ptoFastRequestResolveIncomingRowContext_(workbook, user.name, {
        rowInfo: ptoFastRequestLookupRowInfo_(workbook, user.name),
        pathStatus: pathStatus
      })
    : null;
  const rowInfo = (rowContext && rowContext.rowInfo)
    ? rowContext.rowInfo
    : ptoFastRequestLookupRowInfo_(workbook, user.name);
  if (!rowInfo || !(Number(rowInfo.rowNum || 0) > 0)) {
    throw ptoFastRequestMakeFallbackError_('Adjuster row missing from request row index.');
  }
  const rowCtx = rowContext || ptoFastRequestReadAppendRowContext_(workbook, rowInfo);
  const rowValues = rowCtx.rowValues || [];
  const canonicalName = String(rowCtx.canonicalName || user.name).trim() || user.name;
  const adjusterKey = ptoFastRequestNormalizeAdjusterKey_(canonicalName);
  const preferIndexedDailyRecalc = !ptoFastRequestDirtyReasonTouchesIncoming_(pathStatus.lastDirtyReason);
  const dailyIndex = (pathMode === 'degraded_fast')
    ? ((preferIndexedDailyRecalc
          ? ptoFastRequestComputeDailyRecordsFromEntryIndex_(workbook, user.bucket, requestedDatesIso, ctx.availabilityRulesData)
          : null)
        || ptoFastRequestComputeDailyRecordsDirect_(workbook, user.bucket, requestedDatesIso, ctx.availabilityRulesData))
    : ptoFastRequestReadDailyIndexMap_(workbook);
  const totalsIndex = (function() {
    if (pathMode !== 'degraded_fast') return ptoFastRequestReadTotalsIndexMap_(workbook);
    const totalsOut = Object.create(null);
    const totalsByYear = ptoFastRequestComputeApprovedTotalsByYearFromEntries_(
      rowCtx.entries || [],
      [String(currentYear)],
      user,
      workbook,
      ctx.leaveRulesData
    );
    const currentKey = `${adjusterKey}|${String(currentYear)}`;
    const currentTotals = totalsByYear[String(currentYear)] || { approvedPtoUnits: 0, approvedAnyUnits: 0 };
    totalsOut[currentKey] = {
      adjusterKey: adjusterKey,
      year: String(currentYear),
      approvedPtoUnits: Number(currentTotals.approvedPtoUnits || 0),
      approvedAnyUnits: Number(currentTotals.approvedAnyUnits || 0)
    };
    return totalsOut;
  })();
  const currentYearTotals = totalsIndex[`${adjusterKey}|${String(currentYear)}`] || { approvedPtoUnits: 0 };
  let approvedCount = Number(currentYearTotals.approvedPtoUnits || 0);
  const bucketKey = ptoFastRequestNormalizeBucketKey_(user.bucket);
  const requestedDayCount = requestedDatesIso.length;
  const requestedUnits = Number(requestedDayCount * requestWeight);
  const requestedHours = Number(requestedUnits * 8);
  const dayPortion = duration === 'half'
    ? ('Partial Day' + (halfDaySide ? (' (' + halfDaySide + ')') : ''))
    : 'Full Day';
  const countsTowardApprovedPto = ptoFastRequestCountsTowardApprovedPto_(requestType, user, workbook, ctx.leaveRulesData);

  if (user.finalWritten) {
    const deniedType = duration === 'half'
      ? (`${requestType} - Final Written`)
      : (leaveType + ' - Final Written');
    const deniedCells = [];
    const results = [];
    for (let i = 0; i < dates.length; i++) {
      const dateObj = new Date(dates[i]);
      if (isNaN(dateObj)) continue;
      const reqDateFormatted = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'M/d/yyyy');
      deniedCells.push(`${canonicalName}.${reqDateFormatted}.${deniedType}.${submittedDateStr}.Denied`);
      results.push({ date: dates[i], status: 'Denied', type: deniedType });
    }
    const writeInfo = ptoFastRequestAppendCellsToIncomingRow_(workbook, Number(rowInfo.rowNum), rowValues, deniedCells, rowInfo);
    const updatedAtIso = ptoFastRequestNowIso_();
    const rowSheet = workbook.getSheetByName(PTO_FAST_REQUEST_ROW_INDEX_SHEET_());
    ptoFastRequestUpsertRows_(rowSheet, [0], [
      ptoFastRequestBuildRowIndexUpsertRow_(rowInfo, canonicalName, writeInfo, updatedAtIso)
    ]);
    const entrySheet = workbook.getSheetByName(PTO_FAST_REQUEST_ENTRY_INDEX_SHEET_());
    ptoFastRequestUpsertRows_(entrySheet, [0], ptoFastRequestBuildEntryIndexRowsFromAppends_(writeInfo.appendedEntries, canonicalName, updatedAtIso));
    const finalWrittenTxnId = ptoExtractClientTxnId_(request, '');
    ptoFastRequestQueueJobs_(workbook, [
      {
        jobType: 'manager_status_email',
        payload: {
          action: 'denied',
          params: {
            ss: workbook,
            source: 'auto',
            actorEmail: actorEmail,
            adjusterName: canonicalName,
            leaveType: leaveType,
            leaveTypeDisplay: deniedType,
            dates: results.map(function(result) { return result.date; }),
            requestDetails: results.map(function(result) {
              return {
                date: result && result.date,
                leaveTypeDisplay: result && result.type
              };
            })
          }
        },
        options: {
          clientTxnId: finalWrittenTxnId
        }
      },
      {
        jobType: 'audit_event',
        payload: {
          event: {
            action: 'adjuster_request_submitted',
            targetAdjuster: canonicalName,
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
          }
        },
        options: {
          clientTxnId: finalWrittenTxnId
        }
      }
    ]);
    if (pathMode === 'degraded_fast') {
      ptoQueueFastRequestIndexRebuild_(workbook, String(pathStatus.reason || 'degraded_adjuster_write').trim() || 'degraded_adjuster_write');
    }
    const dataVersion = ptoFastRequestFinalizeMutation_();
    return {
      blocked: true,
      message: finalWrittenMessage,
      results: results,
      meta: ptoFastRequestBuildMeta_('adjuster_write', dataVersion, startedAt, pathMode, true)
    };
  }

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
      if (isBusinessDay(dayStart)) totalMs += Math.max(0, segEnd.getTime() - cursor.getTime());
      cursor = new Date(segEnd);
    }
    return totalMs / 3600000;
  };

  const sameDayDates = [];
  const results = [];
  const newCells = [];
  const touchedDailyKeys = new Set();
  const touchedTotalKeys = new Set();
  const existingEntries = Array.isArray(rowCtx.entries) && rowCtx.entries.length
    ? rowCtx.entries.slice()
    : ((typeof ptoCollectIncomingRowEntriesForAdjuster_ === 'function')
        ? ((ptoCollectIncomingRowEntriesForAdjuster_(workbook, canonicalName) || {}).entries || []).slice()
        : []);
  for (let i = 0; i < dates.length; i++) {
    const dateObj = new Date(dates[i]);
    if (isNaN(dateObj)) continue;
    dateObj.setHours(0, 0, 0, 0);
    const today = new Date(now);
    today.setHours(0, 0, 0, 0);
    if (dateObj.getTime() === today.getTime()) sameDayDates.push(Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'M/d/yyyy'));
  }
  if (sameDayDates.length) {
    throw new Error('Same-day PTO requests are not allowed. Remove: ' + Array.from(new Set(sameDayDates)).join(', '));
  }
  if (noRequestsAfterIso) {
    const blockedAfter = dates.filter(function(dateValue) {
      const dateObj = new Date(dateValue);
      if (isNaN(dateObj)) return false;
      if (typeof hbIsOpenHolidayBidDate_ === 'function' && hbIsOpenHolidayBidDate_(workbook, dateObj)) return false;
      const iso = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      return iso > noRequestsAfterIso;
    }).map(function(dateValue) {
      return Utilities.formatDate(new Date(dateValue), Session.getScriptTimeZone(), 'M/d/yyyy');
    });
    if (blockedAfter.length) {
      throw new Error('Requests are not allowed after ' + noRequestsAfterIso + '. Remove: ' + Array.from(new Set(blockedAfter)).join(', '));
    }
  }

  for (let i = 0; i < dates.length; i++) {
    const dateObj = new Date(dates[i]);
    if (isNaN(dateObj)) continue;
    dateObj.setHours(0, 0, 0, 0);
    const reqDateFormatted = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'M/d/yyyy');
    const duplicateDateKey = (typeof ptoNormalizeRequestDateKey_ === 'function')
      ? ptoNormalizeRequestDateKey_(dates[i])
      : reqDateFormatted;
    const requestIso = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (noRequestsAfterIso && requestIso > noRequestsAfterIso && !(typeof hbIsOpenHolidayBidDate_ === 'function' && hbIsOpenHolidayBidDate_(workbook, dateObj))) {
      throw new Error('Requests are not allowed after ' + noRequestsAfterIso + '. Remove: ' + reqDateFormatted);
    }
    const bidPeriod = (typeof hbGetPeriodForDate_ === 'function') ? hbGetPeriodForDate_(workbook, dateObj) : null;
    const holidayBidNeedsAdmin = !!(bidPeriod && !bidPeriod.approved);
    const blocksImmediateApprovalForHolidayBid = !!bidPeriod;
    const dailyRecord = ptoFastRequestEnsureDailyRecord_(dailyIndex, bucketKey, requestIso);
    touchedDailyKeys.add(`${bucketKey}|${requestIso}`);
    const cap = Number(getCap(user.bucket, dateObj, ctx.capacityRules || [])) || 0;
    const used = Number(dailyRecord.heldUnits || 0);
    const remaining = Number(cap || 0) - used;
    let status = 'Pending';
    let resultReason = '';
    const hasWaitlistAhead = Number(dailyRecord.waitlistMaxRank || 0) > 0;
    const leadHours = businessHoursBetween(now, dateObj);
    const meetsLeadTime = leadHours >= (minimumDaysBefore * 24);
    if (duration === 'half' && remaining >= 0.5) {
      const onlySide = (typeof adjusterInferAvailableHalfDaySide_ === 'function')
        ? adjusterInferAvailableHalfDaySide_({ AM: dailyRecord.halfDayAmUnits, PM: dailyRecord.halfDayPmUnits })
        : '';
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
      dailyRecord.heldUnits = used + requestWeight;
      if (requestWeight === 0.5) {
        if (halfDaySide === 'AM') dailyRecord.halfDayAmUnits = Number(dailyRecord.halfDayAmUnits || 0) + 0.5;
        if (halfDaySide === 'PM') dailyRecord.halfDayPmUnits = Number(dailyRecord.halfDayPmUnits || 0) + 0.5;
      }
    } else if (!blocksImmediateApprovalForHolidayBid && forceAutoApproveByType) {
      status = 'Approved';
      dailyRecord.heldUnits = used + requestWeight;
      if (requestWeight === 0.5) {
        if (halfDaySide === 'AM') dailyRecord.halfDayAmUnits = Number(dailyRecord.halfDayAmUnits || 0) + 0.5;
        if (halfDaySide === 'PM') dailyRecord.halfDayPmUnits = Number(dailyRecord.halfDayPmUnits || 0) + 0.5;
      }
    } else if (
      !blocksImmediateApprovalForHolidayBid &&
      countsTowardApprovedPto &&
      dateObj.getFullYear() === currentYear &&
      meetsLeadTime &&
      ptoExceedsAutoApprovalLimit_(approvedCount, requestWeight, Number(ctx.config.autoApprovalLimit || 12))
    ) {
      status = 'Pending';
      dailyRecord.heldUnits = used + requestWeight;
      if (requestWeight === 0.5) {
        if (halfDaySide === 'AM') dailyRecord.halfDayAmUnits = Number(dailyRecord.halfDayAmUnits || 0) + 0.5;
        if (halfDaySide === 'PM') dailyRecord.halfDayPmUnits = Number(dailyRecord.halfDayPmUnits || 0) + 0.5;
      }
    } else if (hasWaitlistAhead) {
      const nextRank = Number(dailyRecord.waitlistMaxRank || 0) + 1;
      dailyRecord.waitlistMaxRank = nextRank;
      status = `Waitlist${nextRank}`;
    } else if (
      !blocksImmediateApprovalForHolidayBid &&
      countsTowardApprovedPto &&
      remaining >= requestWeight &&
      dateObj.getFullYear() === currentYear &&
      meetsLeadTime &&
      ptoWithinAutoApprovalLimit_(approvedCount, requestWeight, Number(ctx.config.autoApprovalLimit || 12))
    ) {
      status = 'Approved';
      approvedCount = ptoProjectedApprovedUnits_(approvedCount, requestWeight);
      dailyRecord.heldUnits = used + requestWeight;
      if (requestWeight === 0.5) {
        if (halfDaySide === 'AM') dailyRecord.halfDayAmUnits = Number(dailyRecord.halfDayAmUnits || 0) + 0.5;
        if (halfDaySide === 'PM') dailyRecord.halfDayPmUnits = Number(dailyRecord.halfDayPmUnits || 0) + 0.5;
      }
    } else if (remaining >= requestWeight) {
      status = 'Pending';
      dailyRecord.heldUnits = used + requestWeight;
      if (requestWeight === 0.5) {
        if (halfDaySide === 'AM') dailyRecord.halfDayAmUnits = Number(dailyRecord.halfDayAmUnits || 0) + 0.5;
        if (halfDaySide === 'PM') dailyRecord.halfDayPmUnits = Number(dailyRecord.halfDayPmUnits || 0) + 0.5;
      }
    } else {
      const nextRank = Number(dailyRecord.waitlistMaxRank || 0) + 1;
      dailyRecord.waitlistMaxRank = nextRank;
      status = `Waitlist${nextRank}`;
    }

    newCells.push(`${canonicalName}.${reqDateFormatted}.${requestType}.${submittedDateStr}.${status}`);
    results.push({ date: dates[i], status: status, type: requestType, reason: resultReason });
    existingEntries.push({
      adjuster: canonicalName,
      dateMdy: duplicateDateKey,
      type: requestType,
      submittedMdy: submittedDateStr,
      status: status
    });
    if (status === 'Approved') {
      const totalRecord = ptoFastRequestEnsureTotalsRecord_(totalsIndex, adjusterKey, String(requestIso || '').slice(0, 4));
      totalRecord.approvedAnyUnits = Number(totalRecord.approvedAnyUnits || 0) + requestWeight;
      if (countsTowardApprovedPto) totalRecord.approvedPtoUnits = Number(totalRecord.approvedPtoUnits || 0) + requestWeight;
      touchedTotalKeys.add(`${adjusterKey}|${String(requestIso || '').slice(0, 4)}`);
    }
  }

  const writeInfo = ptoFastRequestAppendCellsToIncomingRow_(workbook, Number(rowInfo.rowNum), rowValues, newCells, rowInfo);
  const updatedAtIso = ptoFastRequestNowIso_();
  const rowSheet = workbook.getSheetByName(PTO_FAST_REQUEST_ROW_INDEX_SHEET_());
  ptoFastRequestUpsertRows_(rowSheet, [0], [
    ptoFastRequestBuildRowIndexUpsertRow_(rowInfo, canonicalName, writeInfo, updatedAtIso)
  ]);
  const entrySheet = workbook.getSheetByName(PTO_FAST_REQUEST_ENTRY_INDEX_SHEET_());
  ptoFastRequestUpsertRows_(entrySheet, [0], ptoFastRequestBuildEntryIndexRowsFromAppends_(writeInfo.appendedEntries, canonicalName, updatedAtIso));

  const dailySheet = workbook.getSheetByName(PTO_FAST_REQUEST_DAILY_INDEX_SHEET_());
  const dailyRows = Array.from(touchedDailyKeys).map(function(key) {
    const rec = dailyIndex[key] || {};
    return [
      String(rec.bucketKey || ''),
      String(rec.dateIso || ''),
      Number(rec.heldUnits || 0),
      Number(rec.waitlistMaxRank || 0),
      Number(rec.halfDayAmUnits || 0),
      Number(rec.halfDayPmUnits || 0),
      updatedAtIso
    ];
  }).filter(function(row) { return row[0] && row[1]; });
  ptoFastRequestUpsertRows_(dailySheet, [0, 1], dailyRows);

  const totalsSheet = workbook.getSheetByName(PTO_FAST_REQUEST_TOTALS_SHEET_());
  const totalRows = Array.from(touchedTotalKeys).map(function(key) {
    const rec = totalsIndex[key] || {};
    return [
      String(rec.adjusterKey || ''),
      String(rec.year || ''),
      Number(rec.approvedPtoUnits || 0),
      Number(rec.approvedAnyUnits || 0),
      updatedAtIso
    ];
  }).filter(function(row) { return row[0] && row[1]; });
  ptoFastRequestUpsertRows_(totalsSheet, [0, 1], totalRows);

  const autoApprovedDetails = results.filter(function(result) {
    return String((result && result.status) || '').trim() === 'Approved';
  }).map(function(result) {
    return {
      date: String((result && result.date) || '').trim(),
      leaveTypeDisplay: String((result && result.type) || requestType).trim() || requestType
    };
  }).filter(function(detail) { return !!detail.date; });
  const waitlistedDetails = results.filter(function(result) {
    return /^Waitlist(?:ed)?/i.test(String((result && result.status) || '').trim());
  }).map(function(result) {
    return {
      date: String((result && result.date) || '').trim(),
      leaveTypeDisplay: String((result && result.type) || requestType).trim() || requestType
    };
  }).filter(function(detail) { return !!detail.date; });
  const clientTxnId = ptoExtractClientTxnId_(request, '');
  const statusSet = Array.from(new Set(results.map(function(result) {
    return String((result && result.status) || '').trim();
  }).filter(Boolean)));
  const queuedSideEffects = [];
  if (autoApprovedDetails.length) {
    queuedSideEffects.push({
      jobType: 'manager_status_email',
      payload: {
        action: 'approved',
        params: {
          ss: workbook,
          source: 'auto',
          actorEmail: actorEmail,
          adjusterName: canonicalName,
          leaveType: leaveType,
          leaveTypeDisplay: requestType,
          dates: autoApprovedDetails.map(function(detail) { return detail.date; }),
          requestDetails: autoApprovedDetails
        }
      },
      options: { clientTxnId: clientTxnId }
    });
  }
  if (waitlistedDetails.length) {
    queuedSideEffects.push({
      jobType: 'manager_status_email',
      payload: {
        action: 'waitlisted',
        params: {
          ss: workbook,
          source: 'adjuster',
          actorEmail: actorEmail,
          adjusterName: canonicalName,
          leaveType: leaveType,
          leaveTypeDisplay: requestType,
          dates: waitlistedDetails.map(function(detail) { return detail.date; }),
          requestDetails: waitlistedDetails
        }
      },
      options: { clientTxnId: clientTxnId }
    });
  }
  const deniedDetails = results.filter(function(result) {
    return String((result && result.status) || '').trim() === 'Denied';
  }).map(function(result) {
    return {
      date: String((result && result.date) || '').trim(),
      leaveTypeDisplay: String((result && result.type) || requestType).trim() || requestType
    };
  }).filter(function(detail) { return !!detail.date; });
  if (deniedDetails.length) {
    queuedSideEffects.push({
      jobType: 'manager_status_email',
      payload: {
        action: 'denied',
        params: {
          ss: workbook,
          source: 'auto',
          actorEmail: actorEmail,
          adjusterName: canonicalName,
          leaveType: leaveType,
          leaveTypeDisplay: requestType,
          dates: deniedDetails.map(function(detail) { return detail.date; }),
          requestDetails: deniedDetails
        }
      },
      options: { clientTxnId: clientTxnId }
    });
  }
  queuedSideEffects.push({
    jobType: 'audit_event',
    payload: {
      event: {
        action: 'adjuster_request_submitted',
        targetAdjuster: canonicalName,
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
      }
    },
    options: { clientTxnId: clientTxnId }
  });
  ptoFastRequestQueueJobs_(workbook, queuedSideEffects);
  if (pathMode === 'degraded_fast') {
    ptoQueueFastRequestIndexRebuild_(workbook, String(pathStatus.reason || 'degraded_adjuster_write').trim() || 'degraded_adjuster_write');
  }

    const dataVersion = ptoFastRequestFinalizeMutation_();
    return {
      blocked: false,
      results: results,
      meta: ptoFastRequestBuildMeta_('adjuster_write', dataVersion, startedAt, pathMode, true)
    };
  });
}

function ptoMaybeFastManagerSubmitRequest_(payload) {
  const startedAt = Date.now();
  const ss = getConfiguredSpreadsheet_();
  if (payload && payload.replaceExisting) return null;
  const pathStatus = ptoFastRequestGetPathStatus_(ss);
  try {
    const pathMode = pathStatus.ok ? 'fast' : 'degraded_fast';
    if (!pathStatus.ok) ptoFastRequestEnsureSupportInfra_(ss);
    return ptoFastManagerSubmitRequestInternal_(ss, payload, startedAt, {
      pathMode: pathMode,
      pathStatus: pathStatus
    });
  } catch (e) {
    if (e && e.ptoFastFallback) {
      ptoFastRequestMarkDirty_(String(e.message || 'fast_manager_fallback'), { ss: ss, queueRebuild: true });
      return null;
    }
    throw e;
  }
}

function ptoFastManagerSubmitRequestInternal_(ss, payload, startedAt, options) {
  return ptoFastRequestRunWithWriteLock_(function() {
    const workbook = ss || getConfiguredSpreadsheet_();
    const opts = (options && typeof options === 'object') ? options : {};
    const pathMode = String(opts.pathMode || 'fast').trim() || 'fast';
    const pathStatus = (opts.pathStatus && typeof opts.pathStatus === 'object') ? opts.pathStatus : { ok: true };
    const actorEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
    const actorName = ptoResolveManagerStatusActorName_(workbook, actorEmail);
    const reqSheet = workbook.getSheetByName('Incoming Requests');
    if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
    const clientTxnId = ptoExtractClientTxnId_(payload, '');
    if (payload && payload.replaceExisting) throw ptoFastRequestMakeFallbackError_('Manager replaceExisting uses legacy path.');

  const adjusterName = String(payload && payload.adjusterName || '').trim();
  const requestDate = String(payload && payload.date || '').trim();
  const type = String(payload && payload.type || '').trim();
  let subtype = String(payload && payload.subtype || '').trim();
  const requestedHalfDay = String(payload && payload.halfDay || '').trim().toUpperCase();
  const rawDates = Array.isArray(payload && payload.dates) ? payload.dates : [];
  const startDateRaw = String(payload && payload.startDate || '').trim();
  const endDateRaw = String(payload && payload.endDate || '').trim();
  if (!adjusterName || !type) throw new Error('Adjuster and time off type are required.');

  const normalizedDates = [];
  const pushDateIso = function(value) {
    const dateObj = managerParseDateInput_(value);
    if (!dateObj) return;
    normalizedDates.push(Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
  };
  if (rawDates.length) rawDates.forEach(pushDateIso);
  else if (startDateRaw) {
    const start = managerParseDateInput_(startDateRaw);
    const end = managerParseDateInput_(endDateRaw || startDateRaw);
    if (!start || !end) throw new Error('Invalid start or end date.');
    const from = new Date(Math.min(start.getTime(), end.getTime()));
    const to = new Date(Math.max(start.getTime(), end.getTime()));
    for (let day = new Date(from); day <= to; day.setDate(day.getDate() + 1)) {
      normalizedDates.push(Utilities.formatDate(day, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
    }
  } else {
    pushDateIso(requestDate);
  }
  const uniqueDates = Array.from(new Set(normalizedDates)).sort();
  if (!uniqueDates.length) throw new Error('Invalid request date.');
  const holidayIsoSet = (typeof managerGetHolidayIsoSet_ === 'function') ? managerGetHolidayIsoSet_(workbook) : new Set();
  const businessDates = uniqueDates.filter(function(iso) {
    return (typeof managerIsBusinessIso_ === 'function')
      ? managerIsBusinessIso_(iso, holidayIsoSet)
      : true;
  });
  if (!businessDates.length) throw new Error('No business days found in the selected date range.');
  const skippedDates = uniqueDates.filter(function(iso) { return businessDates.indexOf(iso) < 0; });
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
  const requestWeight = isHalfDayRequest ? 0.5 : 1;
  const dayPortion = isHalfDayRequest
    ? (inferredHalfSide === 'AM' ? 'Partial Day (AM)' : (inferredHalfSide === 'PM' ? 'Partial Day (PM)' : 'Partial Day'))
    : 'Full Day';
  const requestedDayCount = businessDates.length;
  const requestedUnits = Number(requestedDayCount * requestWeight);
  const requestedHours = Number(requestedUnits * 8);
  const submittedIso = (typeof managerDateToIso_ === 'function') ? managerDateToIso_(submittedAtIso) : String(submittedAtIso || '').slice(0, 10);
  const earliestRequestedIso = String(businessDates[0] || '');
  let noticeDaysToStart = '';
  try {
    const subDate = managerIsoToLocalDate_(submittedIso);
    const reqDate = managerIsoToLocalDate_(earliestRequestedIso);
    if (subDate && reqDate) noticeDaysToStart = String(Math.round((reqDate.getTime() - subDate.getTime()) / 86400000));
  } catch (_) {}

  const rowContext = (pathMode === 'degraded_fast')
    ? ptoFastRequestResolveIncomingRowContext_(workbook, adjusterName, {
        rowInfo: ptoFastRequestLookupRowInfo_(workbook, adjusterName),
        pathStatus: pathStatus
      })
    : null;
  const rowInfo = (rowContext && rowContext.rowInfo)
    ? rowContext.rowInfo
    : ptoFastRequestLookupRowInfo_(workbook, adjusterName);
  if (!rowInfo || !(Number(rowInfo.rowNum || 0) > 0)) {
    throw ptoFastRequestMakeFallbackError_('Manager target row missing from request row index.');
  }
  const canonicalName = String(((rowContext && rowContext.canonicalName) || rowInfo.adjusterName || adjusterName) || '').trim() || adjusterName;
  const conflictEntries = (pathMode === 'degraded_fast')
    ? ptoFastRequestLookupEntriesByAdjusterDatesDirect_(workbook, canonicalName, businessDates, {
        rowInfo: rowInfo,
        pathStatus: pathStatus,
        activeOnly: true
      })
    : ptoFastRequestLookupEntriesByAdjusterDates_(workbook, canonicalName, businessDates, {
        activeOnly: true
      });
  const conflicts = conflictEntries.map(function(entry) {
    const dateIso = String((entry && entry.dateIso) || '').trim();
    return {
      adjuster: canonicalName,
      dateIso: dateIso,
      date: Utilities.formatDate(managerParseDateInput_(dateIso), Session.getScriptTimeZone(), 'M/d/yyyy'),
      type: String((entry && entry.type) || 'PTO').trim() || 'PTO',
      status: String((entry && (entry.rawStatus || entry.statusNorm)) || '').trim(),
      submittedMdy: String((entry && entry.submittedMdy) || '').trim()
    };
  });
  if (conflicts.length) {
    if (pathMode === 'degraded_fast') {
      ptoQueueFastRequestIndexRebuild_(workbook, String(pathStatus.reason || 'degraded_manager_write').trim() || 'degraded_manager_write');
    }
    const response = ptoBuildWriteResponse_({
      ok: false,
      requiresEdit: true,
      message: conflicts.length > 1
        ? 'Existing time off was found on the selected dates. Edit those entries instead of adding duplicates.'
        : 'Existing time off was found on the selected date. Edit that entry instead of adding a duplicate.',
      conflicts: conflicts,
      adjuster: canonicalName,
      type: typeValue,
      requestedDates: businessDates.slice(),
      requestedDateCount: requestedDayCount
    }, { clientTxnId: clientTxnId });
    response.meta = ptoFastRequestBuildMeta_('manager_write', response.newDataVersion, startedAt, pathMode, true);
    return response;
  }

  const requestBaseType = String(type || '').trim();
  const isPtoRequestType = /^pto$/i.test(requestBaseType);
  const forceAutoApproveByType = !isPtoRequestType;
  const approvalCriteria = (typeof ptoGetApprovalCriteria_ === 'function')
    ? (ptoGetApprovalCriteria_(workbook) || {})
    : {};
  const noRequestsAfterIso = String(approvalCriteria.noRequestsAfterIso || '').trim();
  if (noRequestsAfterIso) {
    const blockedAfter = businessDates.filter(function(iso) {
      if (!iso || iso <= noRequestsAfterIso) return false;
      const dateObj = managerParseDateInput_(iso);
      if (!dateObj || isNaN(dateObj)) return false;
      return !(typeof hbIsOpenHolidayBidDate_ === 'function' && hbIsOpenHolidayBidDate_(workbook, dateObj));
    }).map(function(iso) {
      const dateObj = managerParseDateInput_(iso);
      return dateObj ? Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'M/d/yyyy') : String(iso || '');
    });
    if (blockedAfter.length) {
      throw new Error('Requests are not allowed after ' + noRequestsAfterIso + '. Remove: ' + Array.from(new Set(blockedAfter)).join(', '));
    }
  }
  const managerAutoApprovalLimit = Math.max(0, Number(approvalCriteria.autoApprovalDays || 12));
  const occurrenceImpact = (typeof managerEvaluateOccurrenceImpact_ === 'function')
    ? managerEvaluateOccurrenceImpact_(workbook, canonicalName, typeValue, businessDates)
    : { createsOccurrence: false, deltaOccurrences: 0, projectedCount: 0, warning: '', warningThreshold: null };
  const availabilityRulesData = (typeof ptoGetAvailabilityCountingRules_ === 'function')
    ? ptoGetAvailabilityCountingRules_(workbook)
    : { hasRules: false, rules: [], compiled: [] };
  const bucketMap = (typeof getAdjusterBucketMap_ === 'function') ? (getAdjusterBucketMap_(workbook) || {}) : {};
  const adjusterIndex = (typeof wfmBuildAdjusterIndex_ === 'function') ? (wfmBuildAdjusterIndex_(workbook) || {}) : {};
  let adjusterBucket = String(bucketMap[canonicalName] || bucketMap[ptoFastRequestNormalizeAdjusterKey_(canonicalName)] || '').trim();
  let adjusterDepartment = String((((adjusterIndex || {})[ptoFastRequestNormalizeAdjusterKey_(canonicalName)] || {}).department) || '').trim();
  let requestCountsAgainstAvailability = ptoFastRequestCountsAgainstAvailability_(typeValue, adjusterBucket, adjusterDepartment, workbook, availabilityRulesData);
  const requestCountsTowardApprovedPto = ptoFastRequestCountsTowardApprovedPto_(typeValue, {
    bucket: adjusterBucket,
    department: adjusterDepartment
  }, workbook);
  const canApplyCapacity = !!adjusterBucket;
  const adjusterKey = ptoFastRequestNormalizeAdjusterKey_(canonicalName);
  const rowCtx = rowContext || ptoFastRequestReadAppendRowContext_(workbook, rowInfo);
  const rowValues = rowCtx.rowValues || [];
  const preferIndexedDailyRecalc = !ptoFastRequestDirtyReasonTouchesIncoming_(pathStatus.lastDirtyReason);
  const dailyIndex = (pathMode === 'degraded_fast')
    ? ((preferIndexedDailyRecalc
          ? ptoFastRequestComputeDailyRecordsFromEntryIndex_(workbook, adjusterBucket, businessDates, availabilityRulesData)
          : null)
        || ptoFastRequestComputeDailyRecordsDirect_(workbook, adjusterBucket, businessDates, availabilityRulesData))
    : ptoFastRequestReadDailyIndexMap_(workbook);
  const totalsIndex = (function() {
    if (pathMode !== 'degraded_fast') return ptoFastRequestReadTotalsIndexMap_(workbook);
    const totalsOut = Object.create(null);
    const yearKeys = Array.from(new Set((businessDates || []).map(function(iso) {
      return String(iso || '').slice(0, 4);
    }).filter(Boolean)));
    const totalsByYear = ptoFastRequestComputeApprovedTotalsByYearFromEntries_(
      rowCtx.entries || [],
      yearKeys,
      { bucket: adjusterBucket, department: adjusterDepartment },
      workbook,
      null
    );
    yearKeys.forEach(function(yearKey) {
      const rec = totalsByYear[yearKey] || { approvedPtoUnits: 0, approvedAnyUnits: 0 };
      totalsOut[`${adjusterKey}|${yearKey}`] = {
        adjusterKey: adjusterKey,
        year: yearKey,
        approvedPtoUnits: Number(rec.approvedPtoUnits || 0),
        approvedAnyUnits: Number(rec.approvedAnyUnits || 0)
      };
    });
    return totalsOut;
  })();
  const projectedApprovedPtoByYear = Object.create(null);
  const touchedDailyKeys = new Set();
  const touchedTotalKeys = new Set();
  const capacities = (typeof managerGetBucketCapacities_ === 'function') ? managerGetBucketCapacities_(workbook) : null;
  const evalCapacity = function(bucket, iso) {
    const bExact = capacities && capacities[bucket];
    const bNorm = capacities && capacities.__norm && capacities.__norm[ptoFastRequestNormalizeBucketKey_(bucket)];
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
    if (typeof managerParseDateInput_ === 'function' && iso) {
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
  const results = [];
  let approvedDateCount = 0;
  let waitlistedDateCount = 0;
  let pendingDateCount = 0;
  for (let i = 0; i < businessDates.length; i++) {
    const iso = businessDates[i];
    const d = managerParseDateInput_(iso);
    const mdy = Utilities.formatDate(d, Session.getScriptTimeZone(), 'M/d/yyyy');
    let status = 'Approved';
    const yearKey = String(iso || '').slice(0, 4);
    if (!Object.prototype.hasOwnProperty.call(projectedApprovedPtoByYear, yearKey)) {
      projectedApprovedPtoByYear[yearKey] = Number((((totalsIndex || {})[`${adjusterKey}|${yearKey}`] || {}).approvedPtoUnits) || 0);
    }
    const bucketKey = ptoFastRequestNormalizeBucketKey_(adjusterBucket);
    const dailyRecord = ptoFastRequestEnsureDailyRecord_(dailyIndex, bucketKey, iso);
    touchedDailyKeys.add(`${bucketKey}|${iso}`);
    if (!forceAutoApproveByType && requestCountsTowardApprovedPto && yearKey &&
        ptoExceedsAutoApprovalLimit_(projectedApprovedPtoByYear[yearKey], requestWeight, managerAutoApprovalLimit)) {
      status = 'Pending';
      pendingDateCount++;
      if (canApplyCapacity && requestCountsAgainstAvailability) {
        dailyRecord.heldUnits = Number(dailyRecord.heldUnits || 0) + requestWeight;
        if (requestWeight === 0.5) {
          if (inferredHalfSide === 'AM') dailyRecord.halfDayAmUnits = Number(dailyRecord.halfDayAmUnits || 0) + 0.5;
          if (inferredHalfSide === 'PM') dailyRecord.halfDayPmUnits = Number(dailyRecord.halfDayPmUnits || 0) + 0.5;
        }
      }
    }
    if (status === 'Pending') {
      results.push({ date: iso, status: status, type: typeValue, countsAgainstAvailability: !!requestCountsAgainstAvailability });
      continue;
    }
    if (forceAutoApproveByType) {
      status = 'Approved';
      approvedDateCount++;
      if (requestCountsTowardApprovedPto && yearKey) {
        projectedApprovedPtoByYear[yearKey] = ptoProjectedApprovedUnits_(projectedApprovedPtoByYear[yearKey], requestWeight);
      }
      results.push({ date: iso, status: status, type: typeValue, countsAgainstAvailability: !!requestCountsAgainstAvailability });
      const totalRecord = ptoFastRequestEnsureTotalsRecord_(totalsIndex, adjusterKey, yearKey);
      totalRecord.approvedAnyUnits = Number(totalRecord.approvedAnyUnits || 0) + requestWeight;
      if (requestCountsTowardApprovedPto) totalRecord.approvedPtoUnits = Number(totalRecord.approvedPtoUnits || 0) + requestWeight;
      touchedTotalKeys.add(`${adjusterKey}|${yearKey}`);
      continue;
    }
    if (canApplyCapacity && requestCountsAgainstAvailability) {
      const capInfo = evalCapacity(adjusterBucket, iso);
      const capValue = capInfo.kind === 'numeric' ? Number(capInfo.value || 0) : 0;
      const used = Number(dailyRecord.heldUnits || 0);
      const remaining = capValue - used;
      const hasWaitlistAhead = Number(dailyRecord.waitlistMaxRank || 0) > 0;
      if (hasWaitlistAhead) {
        const nextRank = Number(dailyRecord.waitlistMaxRank || 0) + 1;
        dailyRecord.waitlistMaxRank = nextRank;
        status = `Waitlist${nextRank}`;
        waitlistedDateCount++;
      } else if (capInfo.kind === 'numeric' && remaining >= requestWeight) {
        if (requestWeight === 0.5) {
          const onlySide = (typeof adjusterInferAvailableHalfDaySide_ === 'function')
            ? adjusterInferAvailableHalfDaySide_({ AM: dailyRecord.halfDayAmUnits, PM: dailyRecord.halfDayPmUnits })
            : '';
          if (onlySide && inferredHalfSide && inferredHalfSide !== onlySide) {
            throw new Error(`Only ${onlySide} is available for half-day time off on ${mdy}.`);
          }
        }
        status = 'Approved';
        approvedDateCount++;
        if (requestCountsTowardApprovedPto && yearKey) {
          projectedApprovedPtoByYear[yearKey] = ptoProjectedApprovedUnits_(projectedApprovedPtoByYear[yearKey], requestWeight);
        }
        dailyRecord.heldUnits = used + requestWeight;
        if (requestWeight === 0.5) {
          if (inferredHalfSide === 'AM') dailyRecord.halfDayAmUnits = Number(dailyRecord.halfDayAmUnits || 0) + 0.5;
          if (inferredHalfSide === 'PM') dailyRecord.halfDayPmUnits = Number(dailyRecord.halfDayPmUnits || 0) + 0.5;
        }
      } else {
        const nextRank = Number(dailyRecord.waitlistMaxRank || 0) + 1;
        dailyRecord.waitlistMaxRank = nextRank;
        status = `Waitlist${nextRank}`;
        waitlistedDateCount++;
      }
    } else {
      status = 'Approved';
      approvedDateCount++;
      if (requestCountsTowardApprovedPto && yearKey) {
        projectedApprovedPtoByYear[yearKey] = ptoProjectedApprovedUnits_(projectedApprovedPtoByYear[yearKey], requestWeight);
      }
    }
    results.push({ date: iso, status: status, type: typeValue, countsAgainstAvailability: !!requestCountsAgainstAvailability });
    if (status === 'Approved') {
      const totalRecord = ptoFastRequestEnsureTotalsRecord_(totalsIndex, adjusterKey, yearKey);
      totalRecord.approvedAnyUnits = Number(totalRecord.approvedAnyUnits || 0) + requestWeight;
      if (requestCountsTowardApprovedPto) totalRecord.approvedPtoUnits = Number(totalRecord.approvedPtoUnits || 0) + requestWeight;
      touchedTotalKeys.add(`${adjusterKey}|${yearKey}`);
    }
  }

  const newCells = results.map(function(result) {
    const dateObj = managerParseDateInput_(result.date);
    const mdy = dateObj ? Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'M/d/yyyy') : String(result.date || '');
    return `${canonicalName}.${mdy}.${typeValue}.${submittedDateStr}.${String(result.status || '').trim()}`;
  });
  const writeInfo = ptoFastRequestAppendCellsToIncomingRow_(workbook, Number(rowInfo.rowNum), rowValues, newCells, rowInfo);
  const updatedAtIso = ptoFastRequestNowIso_();
  const rowSheet = workbook.getSheetByName(PTO_FAST_REQUEST_ROW_INDEX_SHEET_());
  ptoFastRequestUpsertRows_(rowSheet, [0], [
    ptoFastRequestBuildRowIndexUpsertRow_(rowInfo, canonicalName, writeInfo, updatedAtIso)
  ]);
  const entrySheet = workbook.getSheetByName(PTO_FAST_REQUEST_ENTRY_INDEX_SHEET_());
  ptoFastRequestUpsertRows_(entrySheet, [0], ptoFastRequestBuildEntryIndexRowsFromAppends_(writeInfo.appendedEntries, canonicalName, updatedAtIso));
  const dailySheet = workbook.getSheetByName(PTO_FAST_REQUEST_DAILY_INDEX_SHEET_());
  const dailyRows = Array.from(touchedDailyKeys).map(function(key) {
    const rec = dailyIndex[key] || {};
    return [
      String(rec.bucketKey || ''),
      String(rec.dateIso || ''),
      Number(rec.heldUnits || 0),
      Number(rec.waitlistMaxRank || 0),
      Number(rec.halfDayAmUnits || 0),
      Number(rec.halfDayPmUnits || 0),
      updatedAtIso
    ];
  }).filter(function(row) { return row[0] && row[1]; });
  ptoFastRequestUpsertRows_(dailySheet, [0, 1], dailyRows);
  const totalsSheet = workbook.getSheetByName(PTO_FAST_REQUEST_TOTALS_SHEET_());
  const totalRows = Array.from(touchedTotalKeys).map(function(key) {
    const rec = totalsIndex[key] || {};
    return [
      String(rec.adjusterKey || ''),
      String(rec.year || ''),
      Number(rec.approvedPtoUnits || 0),
      Number(rec.approvedAnyUnits || 0),
      updatedAtIso
    ];
  }).filter(function(row) { return row[0] && row[1]; });
  ptoFastRequestUpsertRows_(totalsSheet, [0, 1], totalRows);

  const approvedEmailDetails = results.filter(function(result) {
    return String((result && result.status) || '').trim() === 'Approved';
  }).map(function(result) {
    return {
      date: String((result && result.date) || '').trim(),
      leaveTypeDisplay: String((result && result.type) || typeValue).trim() || typeValue
    };
  }).filter(function(detail) { return !!detail.date; });
  const waitlistedEmailDetails = results.filter(function(result) {
    return /^Waitlist(?:ed)?/i.test(String((result && result.status) || '').trim());
  }).map(function(result) {
    return {
      date: String((result && result.date) || '').trim(),
      leaveTypeDisplay: String((result && result.type) || typeValue).trim() || typeValue
    };
  }).filter(function(detail) { return !!detail.date; });
  const statusSet = Array.from(new Set(results.map(function(result) { return String((result && result.status) || '').trim(); }).filter(Boolean)));
  const overallStatus = statusSet.length === 1
    ? statusSet[0]
    : ((waitlistedDateCount > 0 || pendingDateCount > 0) ? 'Mixed' : 'Approved');
  const auditAction = (waitlistedDateCount > 0 || pendingDateCount > 0) ? 'manager_request_submitted' : 'manager_auto_approved_request';
  const queuedManagerSideEffects = [];
  if (approvedEmailDetails.length) {
    queuedManagerSideEffects.push({
      jobType: 'manager_status_email',
      payload: {
        action: 'approved',
        params: {
          ss: workbook,
          source: 'manager',
          actorEmail: actorEmail,
          actorName: actorName,
          adjusterName: canonicalName,
          leaveType: typeValue,
          leaveTypeDisplay: typeValue,
          dates: approvedEmailDetails.map(function(detail) { return detail.date; }),
          requestDetails: approvedEmailDetails
        }
      },
      options: { clientTxnId: clientTxnId }
    });
  }
  if (waitlistedEmailDetails.length) {
    queuedManagerSideEffects.push({
      jobType: 'manager_status_email',
      payload: {
        action: 'waitlisted',
        params: {
          ss: workbook,
          source: 'manager',
          actorEmail: actorEmail,
          actorName: actorName,
          adjusterName: canonicalName,
          leaveType: typeValue,
          leaveTypeDisplay: typeValue,
          dates: waitlistedEmailDetails.map(function(detail) { return detail.date; }),
          requestDetails: waitlistedEmailDetails
        }
      },
      options: { clientTxnId: clientTxnId }
    });
  }
  queuedManagerSideEffects.push({
    jobType: 'audit_event',
    payload: {
      event: {
        action: auditAction,
        targetAdjuster: canonicalName,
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
          replacedExistingCount: 0,
          approvedDateCount: approvedDateCount,
          waitlistedDateCount: waitlistedDateCount,
          pendingDateCount: pendingDateCount,
          results: results
        }
      }
    },
    options: { clientTxnId: clientTxnId }
  });
  ptoFastRequestQueueJobs_(workbook, queuedManagerSideEffects);
  if (pathMode === 'degraded_fast') {
    ptoQueueFastRequestIndexRebuild_(workbook, String(pathStatus.reason || 'degraded_manager_write').trim() || 'degraded_manager_write');
  }

    const dataVersion = ptoFastRequestFinalizeMutation_();
    const response = ptoBuildWriteResponse_({
      ok: true,
      status: overallStatus,
      adjuster: canonicalName,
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
      approvedDateCount: approvedDateCount,
      waitlistedDateCount: waitlistedDateCount,
      pendingDateCount: pendingDateCount,
      replacedExistingCount: 0,
      replacedExistingEntries: [],
      skippedDateCount: skippedDates.length,
      requestedDateCount: uniqueDates.length,
      results: results,
      delta: {
        action: overallStatus === 'Approved' ? 'request_approved' : 'request_submitted',
        adjuster: canonicalName,
        dateMdy: reqDateFormatted,
        type: typeValue,
        status: overallStatus
      },
      invalidateKeys: ['incoming_requests', 'manager_data', 'wfm_calendar']
    }, { clientTxnId: clientTxnId });
    response.meta = ptoFastRequestBuildMeta_('manager_write', dataVersion, startedAt, pathMode, true);
    return response;
  });
}

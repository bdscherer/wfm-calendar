/* Remediation.gs - one-off cleanup scripts */

function PTO_REMEDIATION_APPROVED_AFTER_ISO_() { return '2020-01-01'; }
function PTO_REMEDIATION_REQUEST_DATE_FROM_ISO_() { return '2026-06-28'; }
const PTO_INCOMING_WRONG_ROW_REPAIR_TIMEZONE_ = 'America/New_York';

function ptoIncomingWrongRowRepairTriggerHandler_() {
  return 'ptoNightlyIncomingRequestsWrongRowRepair_';
}

function ptoRemediationRequireAdmin_() {
  const email = String((Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '')).toLowerCase().trim();
  if (!email) throw new Error('Unauthorized.');
  const roleInfo = getUserRole(email) || {};
  if (String(roleInfo.role || '').toUpperCase() !== 'ADMIN') {
    throw new Error('Admin access required.');
  }
  return { email: email };
}

function ptoRemediationHeaderIndex_(headers, candidates, fallback) {
  const normalized = (headers || []).map(function(value) {
    return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  });
  const list = Array.isArray(candidates) ? candidates : [];
  for (let i = 0; i < list.length; i++) {
    const token = String(list[i] || '').toLowerCase().replace(/[^a-z0-9]/g, '');
    const idx = normalized.indexOf(token);
    if (idx >= 0) return idx;
  }
  return Number(fallback || 0);
}

function ptoRemediationIsoFromMdy_(value) {
  const raw = String(value || '').trim();
  if (!raw) return '';
  const match = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) return '';
  const dateObj = new Date(Number(match[3]), Number(match[1]) - 1, Number(match[2]));
  if (isNaN(dateObj)) return '';
  return Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function ptoRemediationDisplayDateFromIso_(iso) {
  const match = String(iso || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return String(iso || '').trim();
  return Number(match[2]) + '/' + Number(match[3]) + '/' + match[1];
}

function ptoRemediationNormalizePersonKey_(value) {
  if (typeof normalizePersonKey_ === 'function') return normalizePersonKey_(value);
  return String(value || '').toLowerCase().normalize('NFKC').replace(/[^a-z0-9]+/g, '').trim();
}

function ptoRemediationReadAdjusterContactDirectory_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const out = Object.create(null);
  const managerEmailByName = Object.create(null);

  const managerValues = (typeof ptoGetSheetValuesCached_ === 'function')
    ? ptoGetSheetValuesCached_(workbook, 'Managers')
    : (((workbook.getSheetByName('Managers') || {}).getDataRange || function() { return { getValues: function() { return []; } }; })().getValues());
  if (managerValues && managerValues.length > 1) {
    const headers = (managerValues[0] || []).map(function(value) { return String(value || '').trim(); });
    const iName = ptoRemediationHeaderIndex_(headers, ['Manager Name', 'Manager', 'Name'], 0);
    const iEmail = ptoRemediationHeaderIndex_(headers, ['Email', 'Work Email', 'Manager Email'], -1);
    if (iEmail >= 0) {
      for (let r = 1; r < managerValues.length; r++) {
        const row = managerValues[r] || [];
        const name = String(row[iName] || '').trim();
        if (!name) continue;
        managerEmailByName[String(name).toLowerCase().trim()] = String(row[iEmail] || '').trim();
      }
    }
  }

  const adjusterValues = (typeof ptoGetSheetValuesCached_ === 'function')
    ? ptoGetSheetValuesCached_(workbook, 'Adjusters')
    : (((workbook.getSheetByName('Adjusters') || {}).getDataRange || function() { return { getValues: function() { return []; } }; })().getValues());
  if (!adjusterValues || adjusterValues.length < 2) return out;
  const headers = (adjusterValues[0] || []).map(function(value) { return String(value || '').trim(); });
  const iAdjuster = ptoRemediationHeaderIndex_(headers, ['Adjuster', 'Employee', 'Name'], 0);
  const iManager = ptoRemediationHeaderIndex_(headers, ['Manager'], 1);
  const iEmail = ptoRemediationHeaderIndex_(headers, ['Work Email', 'Email'], 2);
  const iManagerEmail = ptoRemediationHeaderIndex_(headers, ['Manager Email', 'Manager Work Email'], -1);
  for (let r = 1; r < adjusterValues.length; r++) {
    const row = adjusterValues[r] || [];
    const adjusterName = String(row[iAdjuster] || '').trim();
    if (!adjusterName) continue;
    const managerName = String(row[iManager] || '').trim();
    const managerKey = String(managerName || '').toLowerCase().trim();
    out[adjusterName] = {
      adjusterName: adjusterName,
      adjusterEmail: String((iEmail >= 0 ? row[iEmail] : '') || '').trim(),
      managerName: managerName,
      managerEmail: String((iManagerEmail >= 0 ? row[iManagerEmail] : '') || '').trim() || String(managerEmailByName[managerKey] || '').trim()
    };
  }
  return out;
}

function ptoRemediationBuildCleanupEmail_(summary) {
  const info = (summary && typeof summary === 'object') ? summary : {};
  const adjusterName = String(info.adjusterName || 'Adjuster').trim() || 'Adjuster';
  const items = Array.isArray(info.items) ? info.items.slice() : [];
  const detailLines = items
    .sort(function(a, b) { return String(a.requestDateIso || '').localeCompare(String(b.requestDateIso || '')); })
    .map(function(item) {
      const row = item || {};
      const requestDate = ptoRemediationDisplayDateFromIso_(row.requestDateIso || '');
      const leaveType = String(row.type || 'PTO').trim() || 'PTO';
      return '- ' + requestDate + ': ' + leaveType;
    })
    .join('\n');
  const subject = 'Approved PTO Cancelled for Dates in a Calendar Period Not Yet Open';
  const body = [
    adjusterName + ',',
    '',
    'The following previously approved PTO dates have been cancelled:',
    detailLines,
    '',
    'An error in the system allowed time off to be requested for a calendar period that is not open yet.',
    'These dates were cancelled as part of a cleanup to correct that issue.',
    'Please do not resubmit these requests until that calendar period opens, after the upcoming holiday bid.',
    '',
    'If you have questions, please contact your manager or WFM.',
    '',
    'WFM Automated Message'
  ].join('\n');
  return { subject: subject, body: body };
}

function ptoRemediationSendCleanupEmail_(summary) {
  const info = (summary && typeof summary === 'object') ? summary : {};
  const adjusterEmail = String(info.adjusterEmail || '').trim();
  const managerEmail = String(info.managerEmail || '').trim();
  const recipients = [adjusterEmail, managerEmail].filter(Boolean);
  if (!recipients.length) {
    return { ok: false, reason: 'missing_recipients' };
  }
  const to = adjusterEmail || managerEmail;
  const cc = adjusterEmail && managerEmail && adjusterEmail.toLowerCase() !== managerEmail.toLowerCase()
    ? managerEmail
    : '';
  const message = ptoRemediationBuildCleanupEmail_(info);
  try {
    GmailApp.sendEmail(to, message.subject, message.body, {
      name: 'WFM Automated Message',
      cc: cc || undefined
    });
    return { ok: true, to: to, cc: cc, subject: message.subject };
  } catch (e) {
    try {
      MailApp.sendEmail(to, message.subject, message.body, {
        name: 'WFM Automated Message',
        cc: cc || undefined
      });
      return { ok: true, to: to, cc: cc, subject: message.subject, fallback: true };
    } catch (inner) {
      return { ok: false, reason: (inner && inner.message) ? inner.message : String(inner || e) };
    }
  }
}

function ptoCollectNotYetOpenApprovedPtoRemediation_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const workbook = opts.ss || getConfiguredSpreadsheet_();
  const requestDateFromIso = String(opts.requestDateFromIso || PTO_REMEDIATION_REQUEST_DATE_FROM_ISO_()).trim();
  const approvedAfterIso = String(opts.approvedAfterIso || PTO_REMEDIATION_APPROVED_AFTER_ISO_()).trim();
  const reqValues = (typeof ptoGetSheetValuesCached_ === 'function')
    ? ptoGetSheetValuesCached_(workbook, 'Incoming Requests')
    : (((workbook.getSheetByName('Incoming Requests') || {}).getDataRange || function() { return { getValues: function() { return []; } }; })().getValues());
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  const bucketMap = (typeof getAdjusterBucketMap_ === 'function') ? (getAdjusterBucketMap_(workbook) || {}) : {};
  const departmentMap = (typeof getAdjusterDepartmentMap_ === 'function') ? (getAdjusterDepartmentMap_(workbook) || {}) : {};
  const leaveRulesData = (typeof ptoGetAdjusterLeaveRules_ === 'function')
    ? ptoGetAdjusterLeaveRules_(workbook)
    : { hasRules: false, rules: [], compiled: [] };
  const contactsByAdjuster = ptoRemediationReadAdjusterContactDirectory_(workbook);
  const writes = [];
  const summaryByAdjuster = Object.create(null);

  for (let r = 1; r < (reqValues || []).length; r++) {
    const row = reqValues[r] || [];
    const adjusterName = String(row[0] || '').trim();
    if (!adjusterName) continue;
    for (let c = 1; c < row.length; c++) {
      const raw = String(row[c] || '').trim();
      if (!raw || raw.indexOf('.') < 0) continue;
      const entries = (typeof parseIncomingRequestCellDetailed_ === 'function')
        ? parseIncomingRequestCellDetailed_(raw, adjusterName)
        : [];
      if (!entries.length) continue;
      let changed = false;
      entries.forEach(function(entry, idx) {
        const status = String((entry && entry.status) || '').trim().toLowerCase();
        if (status !== 'approved') return;
        const requestDateIso = String((entry && entry.dateIso) || '').trim() || ptoRemediationIsoFromMdy_(entry && entry.dateMdy);
        const submittedIso = ptoRemediationIsoFromMdy_(entry && entry.submittedMdy);
        if (!requestDateIso || requestDateIso < requestDateFromIso) return;
        if (!submittedIso || submittedIso < approvedAfterIso) return;
        const bucket = String(bucketMap[adjusterName] || bucketMap[String(adjusterName).toLowerCase().replace(/[^a-z0-9]+/g, '')] || '').trim();
        const department = String(departmentMap[adjusterName] || departmentMap[String(adjusterName).toLowerCase().replace(/[^a-z0-9]+/g, '')] || '').trim();
        const countsTowardPto = (typeof adjusterCountsTowardApprovedPto_ === 'function')
          ? !!adjusterCountsTowardApprovedPto_(entry.type || 'PTO', {
              bucket: bucket,
              department: department
            }, {}, leaveRulesData, workbook)
          : /^pto$/i.test(String(entry.type || '').trim());
        if (!countsTowardPto) return;
        const summary = summaryByAdjuster[adjusterName] || (summaryByAdjuster[adjusterName] = {
          adjusterName: adjusterName,
          adjusterEmail: String((((contactsByAdjuster || {})[adjusterName] || {}).adjusterEmail) || '').trim(),
          managerName: String((((contactsByAdjuster || {})[adjusterName] || {}).managerName) || '').trim(),
          managerEmail: String((((contactsByAdjuster || {})[adjusterName] || {}).managerEmail) || '').trim(),
          items: []
        });
        summary.items.push({
          rowNum: r + 1,
          colNum: c + 1,
          entryIndex: Number((entry && entry.entryIndex) || idx),
          requestDateIso: requestDateIso,
          requestDateMdy: String((entry && entry.dateMdy) || '').trim() || ptoRemediationDisplayDateFromIso_(requestDateIso),
          submittedMdy: String((entry && entry.submittedMdy) || '').trim(),
          type: String((entry && entry.type) || 'PTO').trim() || 'PTO',
          priorStatus: String((entry && entry.status) || '').trim()
        });
        entry.status = 'Cancelled';
        changed = true;
      });
      if (!changed) continue;
      writes.push({
        row: r + 1,
        col: c + 1,
        value: (typeof formatIncomingRequestCellDetailed_ === 'function')
          ? formatIncomingRequestCellDetailed_(entries, adjusterName)
          : raw
      });
    }
  }

  const summaries = Object.keys(summaryByAdjuster)
    .sort(function(a, b) { return String(a || '').localeCompare(String(b || '')); })
    .map(function(key) { return summaryByAdjuster[key]; });
  return {
    sheet: reqSheet,
    writes: writes,
    summaries: summaries,
    requestDateFromIso: requestDateFromIso,
    approvedAfterIso: approvedAfterIso
  };
}

function previewCancelNotYetOpenApprovedPtoRemediation() {
  ptoRemediationRequireAdmin_();
  const collected = ptoCollectNotYetOpenApprovedPtoRemediation_({});
  return {
    ok: true,
    dryRun: true,
    requestDateFromIso: collected.requestDateFromIso,
    approvedAfterIso: collected.approvedAfterIso,
    adjusterCount: collected.summaries.length,
    cancellationCount: collected.summaries.reduce(function(sum, summary) {
      return sum + ((summary && summary.items && summary.items.length) || 0);
    }, 0),
    adjusters: collected.summaries.map(function(summary) {
      return {
        adjusterName: summary.adjusterName,
        adjusterEmail: summary.adjusterEmail,
        managerName: summary.managerName,
        managerEmail: summary.managerEmail,
        dates: (summary.items || []).map(function(item) { return item.requestDateMdy; })
      };
    })
  };
}

function runCancelNotYetOpenApprovedPtoRemediation() {
  ptoRemediationRequireAdmin_();
  const workbook = getConfiguredSpreadsheet_();
  const collected = ptoCollectNotYetOpenApprovedPtoRemediation_({ ss: workbook });
  const writes = collected.writes || [];
  if (writes.length && collected.sheet) {
    adjusterBatchWriteCells_(workbook, collected.sheet, writes);
  }

  const emailResults = [];
  (collected.summaries || []).forEach(function(summary) {
    emailResults.push(Object.assign({
      adjusterName: String((summary && summary.adjusterName) || '').trim(),
      itemCount: ((summary && summary.items && summary.items.length) || 0)
    }, ptoRemediationSendCleanupEmail_(summary)));
  });

  try {
    if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') {
      ptoInvalidateCachesAndRequestIndexes_('cancelNotYetOpenApprovedPtoRemediation');
    } else if (typeof ptoInvalidateAllCaches_ === 'function') {
      ptoInvalidateAllCaches_();
    }
  } catch (_) {}

  return {
    ok: true,
    dryRun: false,
    requestDateFromIso: collected.requestDateFromIso,
    approvedAfterIso: collected.approvedAfterIso,
    adjusterCount: collected.summaries.length,
    cancellationCount: collected.summaries.reduce(function(sum, summary) {
      return sum + ((summary && summary.items && summary.items.length) || 0);
    }, 0),
    writeCount: writes.length,
    emailResults: emailResults,
    adjusters: collected.summaries.map(function(summary) {
      return {
        adjusterName: summary.adjusterName,
        managerName: summary.managerName,
        dates: (summary.items || []).map(function(item) { return item.requestDateMdy; })
      };
    })
  };
}

function ptoRemediationParseIncomingEntriesForRepair_(rawCell, defaultAdjuster) {
  const raw = String(rawCell || '').trim();
  if (!raw || raw.indexOf('.') < 0) return [];
  if (typeof ptoFastRequestParseEntriesDetailed_ === 'function') {
    return ptoFastRequestParseEntriesDetailed_(raw, defaultAdjuster);
  }
  if (typeof ptoParseIncomingRequestEntries_ === 'function') {
    return ptoParseIncomingRequestEntries_(raw, defaultAdjuster);
  }
  if (typeof wfmParseIncomingRequestCellDetailed_ === 'function') {
    return wfmParseIncomingRequestCellDetailed_(raw, defaultAdjuster);
  }
  if (typeof parseIncomingRequestCellDetailed_ === 'function') {
    return parseIncomingRequestCellDetailed_(raw, defaultAdjuster);
  }
  return [];
}

function ptoRemediationSerializeIncomingEntryForRepair_(entry, canonicalAdjuster) {
  const row = Object.assign({}, (entry && typeof entry === 'object') ? entry : {}, {
    adjuster: String(canonicalAdjuster || ((entry && entry.adjuster) || '')).trim()
  });
  if (typeof ptoFastRequestSerializeEntry_ === 'function') {
    return ptoFastRequestSerializeEntry_(row, row.adjuster);
  }
  const status = String(row.rawStatus || row.status || '').trim();
  const srDirectorName = String(row.srDirectorName || '').trim();
  const srSuffix = (status.toLowerCase() === 'approved' && srDirectorName) ? ('.' + srDirectorName) : '';
  return [
    row.adjuster,
    String(row.dateMdy || '').trim(),
    String(row.type || 'PTO').trim() || 'PTO',
    String(row.submittedMdy || '').trim(),
    status
  ].join('.') + srSuffix;
}

function ptoRemediationBuildIncomingWrongRowRepair_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  const workbook = opts.ss || getConfiguredSpreadsheet_();
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');

  const currentValues = (typeof ptoReadSheetValuesDirect_ === 'function')
    ? ptoReadSheetValuesDirect_(reqSheet)
    : reqSheet.getDataRange().getValues();
  const packedLayout = (typeof ptoFastRequestIncomingLayoutIsPacked_ === 'function')
    ? !!ptoFastRequestIncomingLayoutIsPacked_(workbook)
    : false;
  const existingRows = [];
  const exactRowByName = Object.create(null);
  const rowsByNorm = Object.create(null);

  for (let r = 1; r < currentValues.length; r++) {
    const row = currentValues[r] || [];
    const name = String(row[0] || '').trim();
    if (!name) continue;
    const info = {
      rowNum: r + 1,
      canonicalName: name,
      serializedEntries: [],
      preservedRawCells: [],
      movedOut: 0,
      movedIn: 0
    };
    existingRows.push(info);
    exactRowByName[name] = info;
    const norm = ptoRemediationNormalizePersonKey_(name);
    if (norm) {
      if (!rowsByNorm[norm]) rowsByNorm[norm] = [];
      rowsByNorm[norm].push(info);
    }
  }

  const createdRows = [];
  const ambiguousMoves = [];
  const ensureTargetRow = function(ownerName, sourceInfo) {
    const exactName = String(ownerName || '').trim();
    if (!exactName) return sourceInfo;
    if (exactRowByName[exactName]) return exactRowByName[exactName];
    const norm = ptoRemediationNormalizePersonKey_(exactName);
    const normalizedHits = norm ? (rowsByNorm[norm] || []) : [];
    if (normalizedHits.length === 1) return normalizedHits[0];
    if (normalizedHits.length > 1) {
      ambiguousMoves.push({
        ownerName: exactName,
        sourceAdjuster: String((sourceInfo && sourceInfo.canonicalName) || '').trim()
      });
      return sourceInfo;
    }
    const created = {
      rowNum: 0,
      canonicalName: exactName,
      serializedEntries: [],
      preservedRawCells: [],
      movedOut: 0,
      movedIn: 0,
      created: true
    };
    createdRows.push(created);
    exactRowByName[exactName] = created;
    if (norm) {
      if (!rowsByNorm[norm]) rowsByNorm[norm] = [];
      rowsByNorm[norm].push(created);
    }
    return created;
  };

  const movedEntries = [];
  for (let i = 0; i < existingRows.length; i++) {
    const rowInfo = existingRows[i];
    const row = currentValues[rowInfo.rowNum - 1] || [];
    for (let c = 1; c < row.length; c++) {
      const raw = String(row[c] || '').trim();
      if (!raw) continue;
      const parsed = ptoRemediationParseIncomingEntriesForRepair_(raw, rowInfo.canonicalName);
      if (!parsed.length) {
        rowInfo.preservedRawCells.push(raw);
        continue;
      }
      for (let e = 0; e < parsed.length; e++) {
        const entry = parsed[e] || {};
        const requestedOwner = String(entry.adjuster || rowInfo.canonicalName).trim() || rowInfo.canonicalName;
        const targetRow = ensureTargetRow(requestedOwner, rowInfo);
        const canonicalOwner = String((targetRow && targetRow.canonicalName) || requestedOwner || rowInfo.canonicalName).trim();
        const serialized = ptoRemediationSerializeIncomingEntryForRepair_(entry, canonicalOwner);
        targetRow.serializedEntries.push(serialized);
        if (targetRow !== rowInfo) {
          rowInfo.movedOut++;
          targetRow.movedIn++;
          movedEntries.push({
            fromAdjuster: rowInfo.canonicalName,
            toAdjuster: canonicalOwner,
            requestDate: String(entry.dateMdy || '').trim(),
            type: String(entry.type || 'PTO').trim() || 'PTO',
            status: String(entry.rawStatus || entry.status || '').trim()
          });
        }
      }
    }
  }

  const outputRows = existingRows.concat(createdRows);
  const renderedRows = outputRows.map(function(info) {
    const packedSerialized = (typeof ptoFastRequestPackSerializedEntries_ === 'function')
      ? ptoFastRequestPackSerializedEntries_(info.serializedEntries)
      : info.serializedEntries.slice();
    const dataCells = packedSerialized.concat(info.preservedRawCells);
    return [info.canonicalName].concat(dataCells);
  });
  const maxDataCols = renderedRows.reduce(function(max, row) {
    return Math.max(max, Math.max(0, row.length - 1));
  }, 0);
  const header = ['Adjuster'];
  for (let c = 0; c < maxDataCols; c++) {
    header.push((packedLayout ? 'Segment ' : 'Request ') + (c + 1));
  }
  const repairedValues = [header].concat(renderedRows.map(function(row) {
    const out = row.slice();
    while (out.length < header.length) out.push('');
    return out;
  }));
  const changed = (typeof ptoFastRequestMatrixEquals_ === 'function')
    ? !ptoFastRequestMatrixEquals_(currentValues, repairedValues)
    : JSON.stringify(currentValues) !== JSON.stringify(repairedValues);

  const affectedAdjusters = outputRows
    .filter(function(info) { return Number(info.movedIn || 0) > 0 || Number(info.movedOut || 0) > 0 || !!info.created; })
    .map(function(info) {
      return {
        adjusterName: info.canonicalName,
        movedIn: Number(info.movedIn || 0),
        movedOut: Number(info.movedOut || 0),
        created: !!info.created,
        remainingEntryCount: info.serializedEntries.length
      };
    })
    .sort(function(a, b) { return String(a.adjusterName || '').localeCompare(String(b.adjusterName || '')); });

  return {
    ok: true,
    sheet: reqSheet,
    packedLayout: packedLayout,
    changed: changed,
    currentValues: currentValues,
    repairedValues: repairedValues,
    movedEntryCount: movedEntries.length,
    createdRowCount: createdRows.length,
    ambiguousMoveCount: ambiguousMoves.length,
    ambiguousMoves: ambiguousMoves,
    affectedAdjusters: affectedAdjusters,
    movedEntries: movedEntries
  };
}

function previewRepairIncomingRequestsWrongRows() {
  ptoRemediationRequireAdmin_();
  const repair = ptoRemediationBuildIncomingWrongRowRepair_({});
  return {
    ok: true,
    dryRun: true,
    changed: repair.changed,
    packedLayout: repair.packedLayout,
    movedEntryCount: repair.movedEntryCount,
    createdRowCount: repair.createdRowCount,
    ambiguousMoveCount: repair.ambiguousMoveCount,
    affectedAdjusterCount: repair.affectedAdjusters.length,
    affectedAdjusters: repair.affectedAdjusters,
    movedEntries: repair.movedEntries
  };
}

function ptoRunIncomingRequestsWrongRowRepair_(options) {
  const opts = (options && typeof options === 'object') ? options : {};
  if (!opts.skipAdmin) ptoRemediationRequireAdmin_();
  const workbook = opts.ss || getConfiguredSpreadsheet_();
  const lock = opts.lockAlreadyHeld
    ? null
    : ((typeof ptoGetIncomingRequestWriteLock_ === 'function')
        ? ptoGetIncomingRequestWriteLock_()
        : ((typeof LockService !== 'undefined' && typeof LockService.getScriptLock === 'function')
            ? LockService.getScriptLock()
            : null));
  let lockAcquired = false;
  const initiatedBy = String(opts.initiatedBy || 'manual').trim() || 'manual';
  const ranAtIso = new Date().toISOString();
  try {
    if (!opts.lockAlreadyHeld) {
      if (!lock) throw new Error('Unable to acquire Incoming Requests write lock.');
      if (typeof lock.waitLock === 'function') lock.waitLock(30000);
      lockAcquired = true;
    }

    const repair = ptoRemediationBuildIncomingWrongRowRepair_({ ss: workbook });
    if (!repair.changed) {
      try {
        if (typeof ptoFastRequestWriteStatePatch_ === 'function') {
          ptoFastRequestWriteStatePatch_(workbook, {
            incoming_wrong_row_repair_ran_at_iso: ranAtIso,
            incoming_wrong_row_repair_last_result: 'no_change',
            incoming_wrong_row_repair_last_initiated_by: initiatedBy,
            incoming_wrong_row_repair_last_moved_entry_count: 0,
            incoming_wrong_row_repair_last_created_row_count: 0,
            incoming_wrong_row_repair_last_ambiguous_move_count: Number(repair.ambiguousMoveCount || 0)
          });
        }
      } catch (_) {}
      return {
        ok: true,
        dryRun: false,
        changed: false,
        packedLayout: repair.packedLayout,
        initiatedBy: initiatedBy,
        ranAtIso: ranAtIso,
        movedEntryCount: 0,
        createdRowCount: 0,
        ambiguousMoveCount: repair.ambiguousMoveCount,
        affectedAdjusterCount: repair.affectedAdjusters.length,
        affectedAdjusters: repair.affectedAdjusters
      };
    }

    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
    const backupSheetName = (typeof ptoFastRequestUniqueSheetName_ === 'function')
      ? ptoFastRequestUniqueSheetName_(workbook, 'Incoming Requests Wrong Row Repair ' + stamp)
      : ('Incoming Requests Wrong Row Repair ' + stamp);
    const backupSheet = workbook.insertSheet(backupSheetName);
    const backupValues = repair.currentValues && repair.currentValues.length ? repair.currentValues : [['Adjuster']];
    backupSheet.getRange(1, 1, backupValues.length, Math.max(1, (backupValues[0] || []).length)).setValues(backupValues);

    if (typeof ptoFastRequestReplaceSheetValues_ === 'function') {
      ptoFastRequestReplaceSheetValues_(repair.sheet, repair.repairedValues);
    } else {
      throw new Error('Safe Incoming Requests replacement helper is unavailable. Repair blocked.');
    }

    try {
      if (typeof ptoFastRequestWriteStatePatch_ === 'function') {
        ptoFastRequestWriteStatePatch_(workbook, {
          incoming_wrong_row_repair_backup_sheet: backupSheetName,
          incoming_wrong_row_repair_ran_at_iso: ranAtIso,
          incoming_wrong_row_repair_last_result: 'changed',
          incoming_wrong_row_repair_last_initiated_by: initiatedBy,
          incoming_wrong_row_repair_last_moved_entry_count: Number(repair.movedEntryCount || 0),
          incoming_wrong_row_repair_last_created_row_count: Number(repair.createdRowCount || 0),
          incoming_wrong_row_repair_last_ambiguous_move_count: Number(repair.ambiguousMoveCount || 0)
        });
      }
      if (typeof ptoInvalidateCachesAndRequestIndexes_ === 'function') {
        ptoInvalidateCachesAndRequestIndexes_('repairIncomingRequestsWrongRows');
      } else if (typeof ptoInvalidateAllCaches_ === 'function') {
        ptoInvalidateAllCaches_();
      }
    } catch (_) {}

    return {
      ok: true,
      dryRun: false,
      changed: true,
      packedLayout: repair.packedLayout,
      initiatedBy: initiatedBy,
      ranAtIso: ranAtIso,
      backupSheetName: backupSheetName,
      movedEntryCount: repair.movedEntryCount,
      createdRowCount: repair.createdRowCount,
      ambiguousMoveCount: repair.ambiguousMoveCount,
      affectedAdjusterCount: repair.affectedAdjusters.length,
      affectedAdjusters: repair.affectedAdjusters,
      movedEntries: repair.movedEntries
    };
  } finally {
    if (lockAcquired && lock && typeof lock.releaseLock === 'function') {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function runRepairIncomingRequestsWrongRows() {
  return ptoRunIncomingRequestsWrongRowRepair_({ initiatedBy: 'manual_admin' });
}

function ptoNightlyIncomingRequestsWrongRowRepair_() {
  return ptoRunIncomingRequestsWrongRowRepair_({
    skipAdmin: true,
    initiatedBy: 'nightly_trigger'
  });
}

function clearNightlyIncomingRequestsWrongRowRepairTrigger() {
  ptoRemediationRequireAdmin_();
  const handler = ptoIncomingWrongRowRepairTriggerHandler_();
  const triggers = (typeof ScriptApp !== 'undefined' && typeof ScriptApp.getProjectTriggers === 'function')
    ? (ScriptApp.getProjectTriggers() || [])
    : [];
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    const trigger = triggers[i];
    if (String((trigger && trigger.getHandlerFunction && trigger.getHandlerFunction()) || '').trim() !== handler) continue;
    try {
      ScriptApp.deleteTrigger(trigger);
      removed++;
    } catch (_) {}
  }
  return {
    ok: true,
    handler: handler,
    removed: removed,
    clearedAtIso: new Date().toISOString()
  };
}

function setupNightlyIncomingRequestsWrongRowRepairTrigger() {
  ptoRemediationRequireAdmin_();
  const handler = ptoIncomingWrongRowRepairTriggerHandler_();
  const cleared = clearNightlyIncomingRequestsWrongRowRepairTrigger();
  if (typeof ScriptApp === 'undefined' || typeof ScriptApp.newTrigger !== 'function') {
    return {
      ok: false,
      handler: handler,
      removed: Number(cleared.removed || 0),
      created: false,
      timezone: PTO_INCOMING_WRONG_ROW_REPAIR_TIMEZONE_,
      schedule: 'Daily at 12:00 AM ET'
    };
  }
  const trigger = ScriptApp.newTrigger(handler)
    .timeBased()
    .everyDays(1)
    .atHour(0)
    .nearMinute(0)
    .inTimezone(PTO_INCOMING_WRONG_ROW_REPAIR_TIMEZONE_)
    .create();
  return {
    ok: true,
    handler: handler,
    removed: Number(cleared.removed || 0),
    created: true,
    timezone: PTO_INCOMING_WRONG_ROW_REPAIR_TIMEZONE_,
    schedule: 'Daily at 12:00 AM ET',
    createdAtIso: new Date().toISOString(),
    triggerId: (trigger && typeof trigger.getUniqueId === 'function') ? String(trigger.getUniqueId() || '') : ''
  };
}

/* REQUESTS.GS - Utilities for Incoming Requests sheet */

/**
 * Ensures every non-empty Incoming Requests cell (columns B onward) starts with:
 *   <Column A Name>.
 *
 * Example:
 *   1/2/2026.PTO.1/1/2020.Approved
 * becomes:
 *   Jasmine Coppock.1/2/2026.PTO.1/1/2020.Approved
 */
function prependRequesterNameToIncomingRequests() {
  ptoRequireRole_(['ADMIN']);
  const ss = getConfiguredSpreadsheet_();
  const sheet = ss.getSheetByName('Incoming Requests');
  if (!sheet) throw new Error('Incoming Requests sheet not found.');

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 2) {
    return { updatedCells: 0, rowsScanned: Math.max(0, lastRow - 1) };
  }

  const names = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const range = sheet.getRange(2, 2, lastRow - 1, lastCol - 1);
  const values = range.getValues();

  let updated = 0;

  for (let r = 0; r < values.length; r++) {
    const requester = String(names[r][0] || '').trim();
    if (!requester) continue;

    for (let c = 0; c < values[r].length; c++) {
      const raw = values[r][c];
      if (raw == null || raw === '') continue;

      const current = String(raw).trim();
      const nextValue = rewriteIncomingRequestCellRequester_(current, requester);
      if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
        ptoAssertIncomingCellMatchesAdjuster_(nextValue, requester);
      }

      if (current !== nextValue) {
        values[r][c] = nextValue;
        updated++;
      }
    }
  }

  if (updated > 0) {
    range.setValues(values);
  }

  return { updatedCells: updated, rowsScanned: values.length };
}

/**
 * Scans Incoming Requests and logs rows where column A does not match the
 * first dot-delimited token found in columns B onward.
 *
 * Writes results to a sheet named "Mismatch" with:
 *   Column A: Incoming Requests cell reference
 *   Column B: Column A value from Incoming Requests
 *   Column C: Date found
 *
 * If no mismatches are found, appends:
 *   Column A: No mismatches
 *   Column B: Date found
 *
 * Blank A values and blank request cells are ignored.
 */
function logIncomingRequestMismatches() {
  const ss = getConfiguredSpreadsheet_();
  const sourceSheet = ss.getSheetByName('Incoming Requests');
  if (!sourceSheet) throw new Error('Incoming Requests sheet not found.');

  const lastRow = sourceSheet.getLastRow();
  const lastCol = sourceSheet.getLastColumn();
  const mismatchSheet = ptoEnsureMismatchSheet_(ss);
  const today = new Date();
  const findings = [];

  if (lastRow < 2 || lastCol < 2) {
    return { mismatchesLogged: 0, cellsScanned: 0 };
  }

  const values = sourceSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  for (let r = 0; r < values.length; r++) {
    const expectedName = String(values[r][0] || '').trim();
    if (!expectedName) continue;

    for (let c = 1; c < values[r].length; c++) {
      const rawCell = values[r][c];
      if (rawCell == null || rawCell === '') continue;

      const firstPart = ptoIncomingRequestFirstPart_(rawCell);
      if (!firstPart) continue;
      if (firstPart === expectedName) continue;

      findings.push([
        sourceSheet.getRange(r + 2, c + 1).getA1Notation(),
        expectedName,
        today
      ]);
    }
  }

  if (findings.length) {
    mismatchSheet.getRange(
      mismatchSheet.getLastRow() + 1,
      1,
      findings.length,
      findings[0].length
    ).setValues(findings);
  } else {
    mismatchSheet.getRange(mismatchSheet.getLastRow() + 1, 1, 1, 2).setValues([
      ['No mismatches', today]
    ]);
  }

  mismatchSheet.getRange('B:B').setNumberFormat('M/d/yyyy');
  mismatchSheet.getRange('C:C').setNumberFormat('M/d/yyyy');

  return {
    mismatchesLogged: findings.length,
    cellsScanned: values.length * Math.max(0, lastCol - 1)
  };
}

function ptoEnsureMismatchSheet_(ss) {
  let sheet = ss.getSheetByName('Mismatch');
  if (!sheet) {
    sheet = ss.insertSheet('Mismatch');
  }
  if (sheet.getLastRow() < 1) {
    sheet.getRange(1, 1, 1, 3).setValues([['Cell', 'Column A Entry', 'Date Found']]);
  }
  return sheet;
}

function ptoIncomingRequestFirstPart_(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  const firstChunk = text.split('|')[0].trim();
  if (!firstChunk) return '';
  return firstChunk.split('.')[0].trim();
}

function rewriteIncomingRequestCellRequester_(value, requester) {
  const name = String(requester || '').trim();
  const parts = String(value || '')
    .split('|')
    .map(function(part) { return String(part || '').trim(); })
    .filter(Boolean);
  const chunks = parts.length ? parts : [String(value || '').trim()];
  return chunks.map(function(chunk) {
    const withoutAnyRequesterPrefix = stripLeadingRequesterPrefix_(chunk);
    return withoutAnyRequesterPrefix ? `${name}.${withoutAnyRequesterPrefix}` : '';
  }).filter(Boolean).join(' | ');
}

function stripLeadingRequesterPrefix_(value) {
  // Remove any leading requester prefix only when the next token is a request date.
  return String(value || '').replace(/^.*?\.(?=\d{1,2}\/\d{1,2}\/\d{4}\.)/, '');
}

function ptoNotifyNormalizeHeader_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function ptoNotifyNormalizePersonKey_(value) {
  if (typeof normalizePersonKey_ === 'function') return normalizePersonKey_(value);
  return String(value || '').toLowerCase().normalize('NFKC').replace(/[^a-z0-9]+/g, '').trim();
}

function hbReadSheetValues_(ss, sheetName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  if (typeof ptoGetSheetValuesCached_ === 'function') {
    return ptoGetSheetValuesCached_(workbook, sheetName);
  }
  const sh = workbook.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getDataRange().getValues();
}

function hbReadIncomingRequestsValues_(ss) {
  return hbReadSheetValues_(ss, 'Incoming Requests');
}

function getHolidayBidDateSet_(ss) {
  const out = new Set();
  try {
    const workbook = ss || getConfiguredSpreadsheet_();
    const periods = hbGetPeriods_(workbook);
    periods.forEach(p => {
      for (let d = new Date(p.start); d <= p.end; d.setDate(d.getDate() + 1)) {
        out.add(d.toDateString());
      }
    });
  } catch (e) {
    // best effort
  }
  return out;
}

function getHolidayBidDateStrings_(ss) {
  return Array.from(getHolidayBidDateSet_(ss)).sort((a, b) => new Date(a) - new Date(b));
}

function getHolidayBidOpenDateStrings_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const periods = hbGetPeriods_(workbook);
  const out = [];
  periods.forEach(p => {
    if (!(p.open && !p.complete)) return;
    for (let d = new Date(p.start); d <= p.end; d.setDate(d.getDate() + 1)) {
      out.push(new Date(d).toDateString());
    }
  });
  return Array.from(new Set(out)).sort((a, b) => new Date(a) - new Date(b));
}

function isHolidayBidDate_(ss, dateLike) {
  const d = new Date(dateLike);
  if (isNaN(d)) return false;
  d.setHours(0, 0, 0, 0);
  return getHolidayBidDateSet_(ss).has(d.toDateString());
}

function hbToBool_(value) {
  if (value === true) return true;
  const s = String(value == null ? '' : value).trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === 'y' || s === '1';
}

function hbNormalizeHeader_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function hbFindCol_(headers, candidates, fallback) {
  const norm = (headers || []).map(hbNormalizeHeader_);
  for (let i = 0; i < candidates.length; i++) {
    const token = hbNormalizeHeader_(candidates[i]);
    const idx = norm.indexOf(token);
    if (idx >= 0) return idx;
  }
  return typeof fallback === 'number' ? fallback : -1;
}

function hbFormatIso_(dateObj) {
  const d = new Date(dateObj);
  if (isNaN(d)) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function hbGetPeriods_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const out = [];
  const values = hbReadSheetValues_(workbook, 'Holiday Bid Dates');
  if (!values || !values.length) return out;
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const iStart = hbFindCol_(headers, ['StartDate', 'Start Date'], 0);
  const iEnd = hbFindCol_(headers, ['EndDate', 'End Date'], 1);
  const iOpen = hbFindCol_(headers, ['Open'], 2);
  const iComplete = hbFindCol_(headers, ['Complete'], 3);
  const iApproved = hbFindCol_(headers, ['Approved'], 4);

  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const start = new Date(row[iStart]);
    if (isNaN(start)) continue;
    const endRaw = row[iEnd];
    const end = (!endRaw || isNaN(new Date(endRaw))) ? new Date(start) : new Date(endRaw);
    const from = new Date(Math.min(start.getTime(), end.getTime()));
    const to = new Date(Math.max(start.getTime(), end.getTime()));
    from.setHours(0, 0, 0, 0);
    to.setHours(0, 0, 0, 0);
    out.push({
      row: r + 1,
      start: new Date(from),
      end: new Date(to),
      startText: Utilities.formatDate(from, Session.getScriptTimeZone(), 'M/d/yyyy'),
      endText: Utilities.formatDate(to, Session.getScriptTimeZone(), 'M/d/yyyy'),
      open: hbToBool_(row[iOpen]),
      complete: hbToBool_(row[iComplete]),
      approved: hbToBool_(row[iApproved]),
      _cols: { start: iStart + 1, end: iEnd + 1, open: iOpen + 1, complete: iComplete + 1, approved: iApproved + 1 }
    });
  }
  out.sort((a, b) => a.start - b.start);
  return out;
}

function hbGetPeriodForDate_(ss, dateLike) {
  const d = new Date(dateLike);
  if (isNaN(d)) return null;
  d.setHours(0, 0, 0, 0);
  const periods = hbGetPeriods_(ss);
  for (let i = 0; i < periods.length; i++) {
    const p = periods[i];
    if (d >= p.start && d <= p.end) return p;
  }
  return null;
}

function hbCanAdjusterRequestDate_(ss, dateLike) {
  const p = hbGetPeriodForDate_(ss, dateLike);
  if (!p) return true;
  if (p.approved) return true;
  return !!(p.open && !p.complete);
}

function hbIsOpenHolidayBidDate_(ss, dateLike) {
  const p = hbGetPeriodForDate_(ss, dateLike);
  return !!(p && p.open && !p.complete);
}

function hbBuildDateStateSets_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const periods = hbGetPeriods_(workbook);
  const open = new Set();
  const approved = new Set();
  const completePending = new Set();
  const notYetOpen = new Set();
  const blocked = new Set();

  periods.forEach(function(p) {
    if (!p) return;
    const isApproved = !!p.approved;
    const isOpen = !!p.open && !p.complete;
    const isCompletePending = !!p.complete && !isApproved;
    const isNotYetOpen = !p.open && !p.complete && !isApproved;
    for (let d = new Date(p.start); d <= p.end; d.setDate(d.getDate() + 1)) {
      const dayStr = new Date(d).toDateString();
      if (isOpen) open.add(dayStr);
      if (isApproved) approved.add(dayStr);
      if (isCompletePending) {
        completePending.add(dayStr);
        blocked.add(dayStr);
      }
      if (isNotYetOpen) {
        notYetOpen.add(dayStr);
        blocked.add(dayStr);
      }
    }
  });

  const clearResolved = function(dayStr) {
    completePending.delete(dayStr);
    notYetOpen.delete(dayStr);
    blocked.delete(dayStr);
  };
  open.forEach(clearResolved);
  approved.forEach(clearResolved);

  return {
    open: Array.from(open),
    approved: Array.from(approved),
    completePending: Array.from(completePending),
    notYetOpen: Array.from(notYetOpen),
    blocked: Array.from(blocked)
  };
}

function hbGetAdjusterMeta_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const out = {};
  const mgrValues = hbReadSheetValues_(workbook, 'Managers');
  const adjValues = hbReadSheetValues_(workbook, 'Adjusters');
  if (!adjValues || adjValues.length < 2) return out;
  const normName = v => String(v || '').trim().toLowerCase();

  const mgrMap = {};
  if (mgrValues && mgrValues.length > 1) {
    const mgrHeaders = (mgrValues[0] || []).map(h => String(h || '').trim());
    const iMgrName = hbFindCol_(mgrHeaders, ['Manager Name', 'Manager', 'Name'], 0);
    const iMgrDept = hbFindCol_(mgrHeaders, ['Department', 'Dept'], 2);
    const iMgrBucket = hbFindCol_(mgrHeaders, ['Bucket', 'Team'], 3);
    mgrValues.slice(1).forEach(row => {
      const name = String(row[iMgrName] || '').trim();
      if (!name) return;
      mgrMap[normName(name)] = {
        department: String(row[iMgrDept] || '').trim(),
        bucket: String(row[iMgrBucket] || '').trim()
      };
    });
  }

  const values = adjValues;
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const iAdj = hbFindCol_(headers, ['Adjuster', 'Employee', 'Name'], 0);
  const iMgr = hbFindCol_(headers, ['Manager'], 1);
  const iDept = hbFindCol_(headers, ['Department', 'Dept'], -1);
  const iBucket = hbFindCol_(headers, ['Bucket', 'Team', 'Bucket/Team'], -1);
  const iBucketOverride = hbFindCol_(headers, ['Bucket Override', 'BucketOverride'], -1);
  const iStart = hbFindCol_(headers, ['Start Date', 'StartDate', 'Hire Date', 'HireDate'], -1);
  values.slice(1).forEach(row => {
    const adjuster = String(row[iAdj] || '').trim();
    if (!adjuster) return;
    const manager = String(row[iMgr] || '').trim();
    const metaMgr = mgrMap[normName(manager)] || {};
    const dept = iDept >= 0 ? String(row[iDept] || '').trim() : String(metaMgr.department || '').trim();
    const directBucket = String((iBucketOverride >= 0 ? row[iBucketOverride] : '') || String((iBucket >= 0 ? row[iBucket] : '') || '')).trim();
    const bucket = String(directBucket || metaMgr.bucket || '').trim();
    const start = iStart >= 0 ? new Date(row[iStart]) : null;
    const tenureDays = (start && !isNaN(start))
      ? Math.max(0, Math.floor((new Date().setHours(0, 0, 0, 0) - new Date(start).setHours(0, 0, 0, 0)) / 86400000))
      : 0;
    out[adjuster] = { manager: manager, department: dept, bucket: bucket, tenureDays: tenureDays };
  });
  return out;
}

function hbParseIncomingCellDetailed_(rawCell, defaultAdjuster) {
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

function hbPreferenceRank_(typeText) {
  const s = String(typeText || '');
  let m = s.match(/\b(?:preference|pref)\s*#?\s*(\d+)\b/i);
  if (!m) m = s.match(/\bP(?:ref(?:erence)?)?\s*(\d+)\b/i);
  const n = m ? Number(m[1]) : NaN;
  return Number.isFinite(n) && n > 0 ? n : 999;
}

function hbWeekToken_(typeText) {
  const s = String(typeText || '');
  let m = s.match(/\bweek\s*#?\s*([a-z0-9\-]+)/i);
  if (!m) m = s.match(/\bwk\s*#?\s*([a-z0-9\-]+)/i);
  if (!m) return '';
  return String(m[1] || '').trim();
}

function hbNormalizeWeekLabelInput_(value) {
  const raw = String(value || '').trim();
  if (!raw) return '';
  const withoutWeek = raw.replace(/^week\s*/i, '').trim();
  return withoutWeek ? ('Week ' + withoutWeek) : '';
}

function hbExtractPreferenceFromType_(typeText) {
  const rank = hbPreferenceRank_(typeText);
  return Number.isFinite(rank) && rank < 999 ? rank : NaN;
}

function hbBuildHolidayBidType_(preference, weekLabel) {
  const pref = Number(preference || 0);
  if (!Number.isFinite(pref) || pref <= 0) throw new Error('Holiday Bid preference is required.');
  const normalizedWeekLabel = hbNormalizeWeekLabelInput_(weekLabel);
  return normalizedWeekLabel
    ? `Holiday Bid - ${normalizedWeekLabel} Pref ${pref}`
    : `Holiday Bid - Pref ${pref}`;
}

function hbRewriteHolidayBidTypeWeekLabel_(typeText, weekLabel) {
  const type = String(typeText || '').trim();
  if (!/^holiday bid\b/i.test(type)) return type;
  const pref = hbExtractPreferenceFromType_(type);
  if (!Number.isFinite(pref) || pref <= 0) return type;
  return hbBuildHolidayBidType_(pref, weekLabel);
}

function hbWeekLabel_(typeText, dateObj) {
  const token = hbWeekToken_(typeText);
  if (token) return 'Week ' + token;
  const d = new Date(dateObj);
  if (isNaN(d)) return '';
  const start = new Date(d);
  start.setDate(d.getDate() - d.getDay());
  const end = new Date(start);
  end.setDate(start.getDate() + 6);
  return `Week ${Utilities.formatDate(start, Session.getScriptTimeZone(), 'M/d')} - ${Utilities.formatDate(end, Session.getScriptTimeZone(), 'M/d')}`;
}

function hbWeekKey_(typeText, dateIso) {
  const token = hbWeekToken_(typeText);
  if (token) return 'WEEK:' + token.toLowerCase();
  return 'DATE:' + String(dateIso || '');
}

function hbLoadCapacityRules_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const values = hbReadSheetValues_(workbook, 'Bucket Capacity');
  const alt = (!values || values.length < 2) ? hbReadSheetValues_(workbook, 'BucketCapacity') : values;
  if (!alt || alt.length < 2) return [];
  return alt.slice(1).map(r => (r || []).slice(0, 5)).filter(r => String(r[0] || '').trim() !== '');
}

function hbGetCapForDate_(bucket, dateObj, rules, rulesByBucket) {
  const b = String(bucket || '').trim();
  if (!b) return 0;
  const byBucket = (rulesByBucket && rulesByBucket[b]) || null;
  const arr = byBucket || (rules || []).filter(r => String(r[0] || '').trim() === b);
  let val = 0;
  const def = arr.find(r => String(r[2] || '') === '' && String(r[4] || '') === '');
  if (def) val = Number(def[1] || 0) || 0;
  const days = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
  const dayName = days[new Date(dateObj).getDay()];
  const weekdayRule = arr.find(r => String(r[4] || '').trim() === dayName);
  if (weekdayRule) val = Number(weekdayRule[3] || 0) || 0;
  const dStr = new Date(dateObj).toDateString();
  const dateRule = arr.find(r => (r[2] instanceof Date) && r[2].toDateString() === dStr);
  if (dateRule) val = Number(dateRule[3] || 0) || 0;
  return Math.max(0, Number(val || 0));
}

function hbBuildHeldCounts_(ss, metaMap, reqValues) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const out = Object.create(null);
  let values = Array.isArray(reqValues) ? reqValues : null;
  if (!values) {
    const reqSheet = workbook.getSheetByName('Incoming Requests');
    if (!reqSheet || reqSheet.getLastRow() < 1) return out;
    values = hbReadIncomingRequestsValues_(workbook);
  }
  if (!values || !values.length) return out;
  const normalizedMeta = Object.create(null);
  Object.keys(metaMap || {}).forEach(name => {
    normalizedMeta[hbNormalizePersonName_(name)] = metaMap[name];
  });
  for (let r = 0; r < values.length; r++) {
    const adjuster = String(values[r][0] || '').trim();
    if (!adjuster) continue;
    const meta = ((metaMap || {})[adjuster]) || normalizedMeta[hbNormalizePersonName_(adjuster)] || {};
    const bucket = String(meta.bucket || '').trim();
    if (!bucket) continue;
    for (let c = 1; c < values[r].length; c++) {
      const entries = hbParseIncomingCellDetailed_(values[r][c], adjuster);
      entries.forEach(e => {
        const st = String(e.status || '').trim().toLowerCase();
        if (st !== 'approved' && st !== 'pending') return;
        const d = new Date(e.dateMdy);
        if (isNaN(d)) return;
        const iso = hbFormatIso_(d);
        const k = `${bucket}|${iso}`;
        out[k] = Number(out[k] || 0) + 1;
      });
    }
  }
  return out;
}

function hbApplyRanking_(ss, records, metaMap, options) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const opts = options || {};
  const recs = Array.isArray(records) ? records.slice() : [];
  if (!recs.length) return recs;
  const rules = hbLoadCapacityRules_(workbook);
  const rulesByBucket = Object.create(null);
  (rules || []).forEach(r => {
    const bucket = String((r && r[0]) || '').trim();
    if (!bucket) return;
    if (!rulesByBucket[bucket]) rulesByBucket[bucket] = [];
    rulesByBucket[bucket].push(r);
  });
  const held = hbBuildHeldCounts_(workbook, metaMap || {}, opts.reqValues);
  const avail = Object.create(null);

  const needed = new Set();
  recs.forEach(r => needed.add(`${String(r.bucket || '')}|${String(r.dateIso || '')}`));
  needed.forEach(key => {
    const parts = key.split('|');
    const bucket = parts[0];
    const iso = parts[1];
    const cap = hbGetCapForDate_(bucket, new Date(iso), rules, rulesByBucket);
    const used = Number(held[key] || 0);
    avail[key] = Math.max(0, cap - used);
  });

  const groupMap = Object.create(null);
  recs.forEach((r, i) => {
    const key = `${r.adjuster}|${r.bucket}|${r.weekKey}|${r.preference}`;
    if (!groupMap[key]) groupMap[key] = {
      key: key,
      adjuster: r.adjuster,
      bucket: r.bucket,
      weekKey: r.weekKey,
      weekLabel: r.weekLabel,
      preference: Number(r.preference || 999),
      tenureDays: Number(r.tenureDays || 0),
      indices: [],
      submittedTs: Number(new Date(r.submitted || 0).getTime() || 0),
      hasHeld: false
    };
    groupMap[key].indices.push(i);
    groupMap[key].submittedTs = Math.min(groupMap[key].submittedTs || Number.MAX_SAFE_INTEGER, Number(new Date(r.submitted || 0).getTime() || 0));
    const st = String(r.status || '').trim().toLowerCase();
    if (st === 'approved' || st === 'pending') groupMap[key].hasHeld = true;
  });

  const groups = Object.values(groupMap);
  const prefSet = Array.from(new Set(groups.map(g => g.preference))).sort((a, b) => a - b);
  let seq = 0;
  const decisionByGroup = Object.create(null);

  groups.forEach(g => {
    if (!g.hasHeld) return;
    const hasApproved = g.indices.some(i => String(recs[i].status || '').trim().toLowerCase() === 'approved');
    decisionByGroup[g.key] = {
      selected: true,
      sequence: ++seq,
      recommendation: hasApproved ? 'Already Approved' : 'Already Pending'
    };
  });

  prefSet.forEach(pref => {
    const bucket = groups
      .filter(g => Number(g.preference) === Number(pref) && !g.hasHeld)
      .sort((a, b) => {
        if (Number(b.tenureDays) !== Number(a.tenureDays)) return Number(b.tenureDays) - Number(a.tenureDays);
        if (Number(a.submittedTs) !== Number(b.submittedTs)) return Number(a.submittedTs) - Number(b.submittedTs);
        return String(a.adjuster || '').localeCompare(String(b.adjuster || ''));
      });
    bucket.forEach(g => {
      const keys = Array.from(new Set(g.indices.map(i => `${String(recs[i].bucket || '')}|${String(recs[i].dateIso || '')}`)));
      const canFit = keys.every(k => Number(avail[k] || 0) > 0);
      if (canFit) {
        keys.forEach(k => { avail[k] = Math.max(0, Number(avail[k] || 0) - 1); });
        decisionByGroup[g.key] = { selected: true, sequence: ++seq, recommendation: 'Recommend Approve' };
      } else {
        decisionByGroup[g.key] = { selected: false, sequence: 999999, recommendation: 'No Capacity' };
      }
    });
  });

  recs.forEach(r => {
    const key = `${r.adjuster}|${r.bucket}|${r.weekKey}|${r.preference}`;
    const rec = decisionByGroup[key] || { selected: false, sequence: 999999, recommendation: '' };
    r.recommendation = rec.recommendation || '';
    r.allocationOrder = Number(rec.sequence || 999999);
  });

  recs.sort((a, b) => {
    if (Number(a.allocationOrder) !== Number(b.allocationOrder)) return Number(a.allocationOrder) - Number(b.allocationOrder);
    if (Number(b.tenureDays) !== Number(a.tenureDays)) return Number(b.tenureDays) - Number(a.tenureDays);
    if (Number(a.preference) !== Number(b.preference)) return Number(a.preference) - Number(b.preference);
    if (a.weekLabel !== b.weekLabel) return String(a.weekLabel || '').localeCompare(String(b.weekLabel || ''));
    if (a.dateIso !== b.dateIso) return String(a.dateIso || '').localeCompare(String(b.dateIso || ''));
    return String(a.adjuster || '').localeCompare(String(b.adjuster || ''));
  });

  return recs;
}

function hbNormalizePersonName_(value) {
  return String(value || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function hbCollectRequestsForPeriodRaw_(workbook, period, metaMap, reqValues) {
  let values = Array.isArray(reqValues) ? reqValues : null;
  if (!values) {
    const reqSheet = workbook.getSheetByName('Incoming Requests');
    if (!reqSheet || reqSheet.getLastRow() < 1) return [];
    values = hbReadIncomingRequestsValues_(workbook);
  }
  if (!values || !values.length) return [];
  const normalizedMeta = Object.create(null);
  Object.keys(metaMap || {}).forEach(name => {
    normalizedMeta[hbNormalizePersonName_(name)] = metaMap[name];
  });
  const out = [];
  for (let r = 0; r < values.length; r++) {
    const adjuster = String(values[r][0] || '').trim();
    if (!adjuster) continue;
    const meta = metaMap[adjuster] || normalizedMeta[hbNormalizePersonName_(adjuster)] || { manager: '', department: '', bucket: '', tenureDays: 0 };
    for (let c = 1; c < values[r].length; c++) {
      const raw = String(values[r][c] || '').trim();
      if (!raw.includes('.')) continue;
      const entries = hbParseIncomingCellDetailed_(raw, adjuster);
      if (!entries.length) continue;
      entries.forEach(entry => {
        const d = new Date(entry.dateMdy);
        if (isNaN(d)) return;
        d.setHours(0, 0, 0, 0);
        if (d < period.start || d > period.end) return;
        if (String(entry.status || '').trim().toLowerCase() === 'cancelled') return;
        const pref = hbPreferenceRank_(entry.type);
        const weekLabel = hbWeekLabel_(entry.type, d);
        const weekKey = hbWeekKey_(entry.type, hbFormatIso_(d));
        out.push({
          periodRow: period.row,
          row: r + 1,
          col: c + 1,
          entryIndex: entry.entryIndex,
          adjuster: adjuster,
          manager: meta.manager || '',
          department: meta.department || '',
          bucket: meta.bucket || '',
          tenureDays: Number(meta.tenureDays || 0),
          preference: pref,
          weekKey: weekKey,
          weekLabel: weekLabel,
          type: entry.type,
          status: entry.status,
          submitted: entry.submittedMdy,
          date: new Date(d).toDateString(),
          dateIso: hbFormatIso_(d)
        });
      });
    }
  }
  return out;
}

function hbGetRequestsForPeriod_(ss, periodRow, opts) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const options = opts || {};
  const periods = Array.isArray(options.periods) ? options.periods : hbGetPeriods_(workbook);
  const period = (options.period && Number(options.period.row) === Number(periodRow))
    ? options.period
    : (periods.find(p => Number(p.row) === Number(periodRow)) || null);
  if (!period) return options.returnMeta ? { rows: [], beforeScopeCount: 0, afterScopeCount: 0, periodRow: Number(periodRow || 0) } : [];

  const reqValues = Array.isArray(options.reqValues) ? options.reqValues : hbReadIncomingRequestsValues_(workbook);
  const metaMap = (options.metaMap && typeof options.metaMap === 'object') ? options.metaMap : hbGetAdjusterMeta_(workbook);
  const raw = hbCollectRequestsForPeriodRaw_(workbook, period, metaMap, reqValues);
  const beforeScopeCount = raw.length;

  const scopedAdjusters = new Set(
    (Array.isArray(options.adjusterNames) ? options.adjusterNames : [])
      .map(hbNormalizePersonName_)
      .filter(Boolean)
  );
  const scopedDepartments = new Set(
    (Array.isArray(options.departments) ? options.departments : [])
      .map(v => String(v || '').trim().toLowerCase())
      .filter(Boolean)
  );
  const singleDepartment = String(options.department || '').trim().toLowerCase();
  if (singleDepartment) scopedDepartments.add(singleDepartment);

  let filtered = raw;
  const hasScope = scopedAdjusters.size > 0 || scopedDepartments.size > 0;
  let matchedByAdjusterCount = 0;
  let matchedByDepartmentCount = 0;
  if (hasScope) {
    filtered = raw.filter(r => {
      const adjusterKey = hbNormalizePersonName_(r.adjuster);
      const deptKey = String(r.department || '').trim().toLowerCase();
      const byAdjuster = scopedAdjusters.size > 0 && scopedAdjusters.has(adjusterKey);
      const byDept = scopedDepartments.size > 0 && !!deptKey && scopedDepartments.has(deptKey);
      if (byAdjuster) matchedByAdjusterCount++;
      if (byDept) matchedByDepartmentCount++;
      return byAdjuster || byDept;
    });
  }

  const afterScopeCount = filtered.length;
  const rows = hbApplyRanking_(workbook, filtered, metaMap, { reqValues: reqValues });
  if (options.returnMeta) {
    return {
      rows: rows,
      beforeScopeCount: beforeScopeCount,
      afterScopeCount: afterScopeCount,
      periodRow: period.row,
      scopeStats: {
        hasScope: hasScope,
        matchedByAdjusterCount: matchedByAdjusterCount,
        matchedByDepartmentCount: matchedByDepartmentCount
      }
    };
  }
  return rows;
}

function hbBuildAdminScopeForManager_(ss, managerName, managerDepartment) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const managerKey = hbNormalizePersonName_(managerName);
  const departmentKey = String(managerDepartment || '').trim().toLowerCase();
  const scopeAdjusters = new Set();
  const scopeDepartments = new Set();
  const scopeManagers = new Set();
  if (managerName) scopeManagers.add(String(managerName).trim());
  if (managerDepartment) scopeDepartments.add(String(managerDepartment).trim());

  try {
    const metaMap = hbGetAdjusterMeta_(workbook);
    Object.keys(metaMap || {}).forEach(adjuster => {
      const meta = metaMap[adjuster] || {};
      const rowMgr = String(meta.manager || '').trim();
      const rowDept = String(meta.department || '').trim();
      const rowMgrKey = hbNormalizePersonName_(rowMgr);
      const rowDeptKey = rowDept.toLowerCase();
      const byTeam = !!managerKey && !!rowMgrKey && rowMgrKey === managerKey;
      const byDepartment = !!departmentKey && !!rowDeptKey && rowDeptKey === departmentKey;
      if (!byTeam && !byDepartment) return;
      scopeAdjusters.add(String(adjuster || '').trim());
      if (rowDept) scopeDepartments.add(rowDept);
      if (rowMgr) scopeManagers.add(rowMgr);
    });
  } catch (_) {}

  return {
    adjusterNames: Array.from(scopeAdjusters).sort((a, b) => a.localeCompare(b)),
    departments: Array.from(scopeDepartments).sort((a, b) => a.localeCompare(b)),
    managers: Array.from(scopeManagers).sort((a, b) => a.localeCompare(b)),
    scopedAdjusterCount: scopeAdjusters.size
  };
}

function hbGetAdminDepartmentsForManager_(ss, managerName, managerDepartment) {
  return hbBuildAdminScopeForManager_(ss, managerName, managerDepartment).departments;
}

function hbSetPeriodState_(ss, periodRow, patch) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sh = workbook.getSheetByName('Holiday Bid Dates');
  if (!sh) throw new Error('Holiday Bid Dates sheet not found.');
  const periods = hbGetPeriods_(workbook);
  const period = periods.find(p => Number(p.row) === Number(periodRow));
  if (!period) throw new Error('Holiday Bid period row not found.');
  const updates = patch || {};
  const beforeState = { open: !!period.open, complete: !!period.complete, approved: !!period.approved };
  if (Object.prototype.hasOwnProperty.call(updates, 'open')) sh.getRange(period.row, period._cols.open).setValue(!!updates.open);
  if (Object.prototype.hasOwnProperty.call(updates, 'complete')) sh.getRange(period.row, period._cols.complete).setValue(!!updates.complete);
  if (Object.prototype.hasOwnProperty.call(updates, 'approved')) sh.getRange(period.row, period._cols.approved).setValue(!!updates.approved);
  ptoWriteAuditEvent_({
    action: 'holiday_bid_period_state_changed',
    targetDate: period.startText + ' - ' + period.endText,
    fromStatus: JSON.stringify(beforeState),
    toStatus: JSON.stringify({
      open: Object.prototype.hasOwnProperty.call(updates, 'open') ? !!updates.open : !!period.open,
      complete: Object.prototype.hasOwnProperty.call(updates, 'complete') ? !!updates.complete : !!period.complete,
      approved: Object.prototype.hasOwnProperty.call(updates, 'approved') ? !!updates.approved : !!period.approved
    }),
    source: 'requests.hbSetPeriodState_',
    context: { periodRow: period.row, patch: updates }
  });
  if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  else if (typeof wfmInvalidateDataCaches_ === 'function') wfmInvalidateDataCaches_();
  return {
    ok: true,
    invalidateKeys: ['holiday_bid', 'incoming_requests', 'wfm_calendar']
  };
}

function hbCreatePeriod_(ss, startDate, endDate) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const sh = workbook.getSheetByName('Holiday Bid Dates');
  if (!sh) throw new Error('Holiday Bid Dates sheet not found.');
  const start = new Date(startDate);
  const end = new Date(endDate || startDate);
  if (isNaN(start) || isNaN(end)) throw new Error('Invalid start/end date.');
  sh.appendRow([start, end, false, false, false]);
  ptoWriteAuditEvent_({
    action: 'holiday_bid_period_created',
    targetDate: Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyy-MM-dd') + ' - ' + Utilities.formatDate(end, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    fromStatus: '',
    toStatus: 'created',
    source: 'requests.hbCreatePeriod_',
    context: { startDate: String(startDate || ''), endDate: String(endDate || startDate || '') }
  });
  if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  else if (typeof wfmInvalidateDataCaches_ === 'function') wfmInvalidateDataCaches_();
  return {
    ok: true,
    invalidateKeys: ['holiday_bid', 'incoming_requests', 'wfm_calendar']
  };
}

function hbSetRequestDecision_(ss, payload) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const reqSheet = workbook.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const actorEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const actorName = ptoResolveManagerStatusActorName_(workbook, actorEmail);
  const row = Number(payload && payload.row);
  const col = Number(payload && payload.col);
  const entryIndex = Number(payload && payload.entryIndex);
  const decision = String(payload && payload.decision || '').trim();
  if (!row || !col || isNaN(entryIndex) || !decision) throw new Error('Missing request decision payload.');

  const adjuster = String(reqSheet.getRange(row, 1).getValue() || '').trim();
  const raw = String(reqSheet.getRange(row, col).getValue() || '');
  if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
    ptoAssertIncomingRowMatchesAdjuster_(reqSheet, row, adjuster);
  }
  const entries = hbParseIncomingCellDetailed_(raw, adjuster);
  if (!entries.length || !entries[entryIndex]) throw new Error('Request entry not found.');
  const target = entries[entryIndex];

  let nextStatus = decision;
  if (/^waitlist$/i.test(decision)) {
    const metaMap = hbGetAdjusterMeta_(workbook);
    const bucket = String((metaMap[adjuster] && metaMap[adjuster].bucket) || '').trim();
    const targetDate = new Date(target.dateMdy).toDateString();
    let maxRank = 0;
    const all = hbReadIncomingRequestsValues_(workbook);
    for (let r = 0; r < all.length; r++) {
      const adj = String(all[r][0] || '').trim();
      if (!adj) continue;
      const b = String((metaMap[adj] && metaMap[adj].bucket) || '').trim();
      if (b !== bucket) continue;
      for (let c = 1; c < all[r].length; c++) {
        hbParseIncomingCellDetailed_(all[r][c], adj).forEach(e => {
          if (new Date(e.dateMdy).toDateString() !== targetDate) return;
          const m = String(e.status || '').trim().match(/^Waitlist(\d+)$/i);
          if (m) maxRank = Math.max(maxRank, Number(m[1] || 0));
        });
      }
    }
    nextStatus = 'Waitlist' + String(maxRank + 1);
  } else if (/^approve$/i.test(decision)) {
    nextStatus = 'Approved';
  } else if (/^deny$/i.test(decision)) {
    nextStatus = 'Denied';
  } else if (/^pending$/i.test(decision)) {
    nextStatus = 'Pending';
  }
  const fromStatus = String(target.status || '').trim();
  target.status = nextStatus;
  const rebuilt = entries.map(e => `${adjuster}.${e.dateMdy}.${e.type}.${e.submittedMdy}.${e.status}`).join(' | ');
  if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
    ptoAssertIncomingCellMatchesAdjuster_(rebuilt, adjuster, hbParseIncomingCellDetailed_);
  }
  reqSheet.getRange(row, col).setValue(rebuilt);
  ptoWriteAuditEvent_({
    action: 'holiday_bid_request_decision',
    targetAdjuster: adjuster,
    targetDate: String(target.dateMdy || ''),
    requestType: String(target.type || ''),
    fromStatus: fromStatus,
    toStatus: nextStatus,
    source: 'requests.hbSetRequestDecision_',
    context: {
      row: row,
      col: col,
      entryIndex: entryIndex,
      decision: decision
    }
  });
  if (nextStatus === 'Approved') {
    const leaveType = String(target.type || 'PTO').split(' - ')[0].trim() || 'PTO';
    const emailRes = ptoSendApprovalManagerEmail_({
      ss: workbook,
      source: 'holidaybid',
      actorEmail: actorEmail,
      actorName: actorName,
      adjusterName: adjuster,
      leaveType: leaveType,
      leaveTypeDisplay: String(target.type || leaveType),
      dates: [target.dateMdy],
      requestDetails: [{
        date: target.dateMdy,
        leaveTypeDisplay: String(target.type || leaveType)
      }]
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[hbSetRequestDecision_] Holiday bid approval email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
  }
  if (nextStatus === 'Denied') {
    const leaveType = String(target.type || 'PTO').split(' - ')[0].trim() || 'PTO';
    const emailRes = ptoSendDeniedManagerEmail_({
      ss: workbook,
      source: 'holidaybid',
      actorEmail: actorEmail,
      actorName: actorName,
      adjusterName: adjuster,
      leaveType: leaveType,
      leaveTypeDisplay: String(target.type || leaveType),
      dates: [target.dateMdy],
      requestDetails: [{
        date: target.dateMdy,
        leaveTypeDisplay: String(target.type || leaveType)
      }]
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[hbSetRequestDecision_] Holiday bid denial email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
  }
  if (/^Waitlist(?:ed)?\d*$/i.test(String(nextStatus || ''))) {
    const leaveType = String(target.type || 'PTO').split(' - ')[0].trim() || 'PTO';
    const emailRes = ptoSendWaitlistedManagerEmail_({
      ss: workbook,
      source: 'holidaybid',
      actorEmail: actorEmail,
      actorName: actorName,
      adjusterName: adjuster,
      leaveType: leaveType,
      leaveTypeDisplay: String(target.type || leaveType),
      dates: [target.dateMdy],
      requestDetails: [{
        date: target.dateMdy,
        leaveTypeDisplay: String(target.type || leaveType)
      }]
    });
    if (!emailRes || !emailRes.ok) {
      Logger.log('[hbSetRequestDecision_] Holiday bid waitlist email failed: ' + (emailRes && emailRes.message ? emailRes.message : 'unknown'));
    }
  }
  if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
  else if (typeof wfmInvalidateDataCaches_ === 'function') wfmInvalidateDataCaches_();
  return {
    ok: true,
    status: nextStatus,
    invalidateKeys: ['holiday_bid', 'incoming_requests', 'wfm_calendar', 'pending_approvals']
  };
}

function hbGetCurrentManagerRecord_(ss, email) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const mgrSheet = workbook.getSheetByName('Managers');
  if (!mgrSheet || mgrSheet.getLastRow() < 2) return null;
  const values = hbReadSheetValues_(workbook, 'Managers');
  const headers = (values[0] || []).map(h => String(h || '').trim());
  const iName = hbFindCol_(headers, ['Manager Name', 'Manager', 'Name'], 0);
  const iEmail = hbFindCol_(headers, ['Email', 'Work Email'], 4);
  const iDept = hbFindCol_(headers, ['Department', 'Dept'], 2);
  const iAdmin = hbFindCol_(headers, ['Holiday Bid Admin', 'HolidayBidAdmin'], -1);
  const cleanEmail = String(email || '').toLowerCase().trim();
  const selectedManagerContext = (typeof adminGetManagerContext_ === 'function')
    ? String(adminGetManagerContext_() || '').trim().toLowerCase()
    : '';
  for (let r = 1; r < values.length; r++) {
    const row = values[r] || [];
    const rowEmail = String(row[iEmail] || '').toLowerCase().trim();
    const rowName = String(row[iName] || '').trim();
    const emailMatch = rowEmail === cleanEmail;
    const proxyMatch = !!selectedManagerContext && rowName.toLowerCase() === selectedManagerContext;
    if (!emailMatch && !proxyMatch) continue;
    return {
      name: rowName,
      department: String(row[iDept] || '').trim(),
      holidayBidAdmin: iAdmin >= 0 ? hbToBool_(row[iAdmin]) : false
    };
  }
  return null;
}

function managerGetHolidayBidAdminData() {
  const ss = getConfiguredSpreadsheet_();
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  const selectedManagerContext = (typeof adminGetManagerContext_ === 'function')
    ? String(adminGetManagerContext_() || '').trim().toLowerCase()
    : '';
  const cacheKey = (typeof ptoBuildVersionedCacheKey_ === 'function')
    ? ptoBuildVersionedCacheKey_('manager_holiday_bid_admin:' + email + ':' + (selectedManagerContext || '__none'))
    : '';
  if (cacheKey) {
    try {
      const hit = CacheService.getScriptCache().get(cacheKey);
      if (hit) {
        const parsed = JSON.parse(hit);
        if (parsed && typeof parsed === 'object') return parsed;
      }
    } catch (_) {}
  }
  const roleResult = getUserRole(email);
  const role = roleResult.role;
  const hasManagerMembership = (typeof ptoHasRoleMembership_ === 'function') ? ptoHasRoleMembership_(roleResult, 'MANAGER') : role === 'MANAGER';
  const isElevatedScope = role === 'WFM' || (role === 'ADMIN' && !hasManagerMembership);
  if (role !== 'MANAGER' && role !== 'WFM' && role !== 'ADMIN') throw new Error('Unauthorized.');
  const mgr = hbGetCurrentManagerRecord_(ss, email) || { name: '', department: '', holidayBidAdmin: false };
  if (!isElevatedScope && !mgr.holidayBidAdmin) throw new Error('Holiday Bid Admin access required.');
  const periods = hbGetPeriods_(ss);
  const reqValues = hbReadIncomingRequestsValues_(ss);
  const metaMap = hbGetAdjusterMeta_(ss);
  const scope = isElevatedScope
    ? { adjusterNames: [], departments: [], managers: [], scopedAdjusterCount: 0 }
    : hbBuildAdminScopeForManager_(ss, mgr.name, mgr.department);
  let totalRequestsBeforeScope = 0;
  let totalRequestsAfterScope = 0;
  const requestsByPeriod = periods.map(p => {
    const block = hbGetRequestsForPeriod_(ss, p.row, isElevatedScope
      ? { returnMeta: true, period: p, periods: periods, reqValues: reqValues, metaMap: metaMap }
      : {
          adjusterNames: scope.adjusterNames,
          departments: scope.departments,
          returnMeta: true,
          period: p,
          periods: periods,
          reqValues: reqValues,
          metaMap: metaMap
        });
    totalRequestsBeforeScope += Number(block.beforeScopeCount || 0);
    totalRequestsAfterScope += Number(block.afterScopeCount || 0);
    return {
      period: p,
      periodRow: p.row,
      beforeScopeCount: Number(block.beforeScopeCount || 0),
      afterScopeCount: Number(block.afterScopeCount || 0),
      requests: block.rows || []
    };
  });
  const payload = {
    manager: mgr,
    isWfm: isElevatedScope,
    scopedDepartments: scope.departments,
    scopedManagers: scope.managers,
    diagnostics: {
      scopedDepartments: scope.departments,
      scopedManagers: scope.managers,
      scopedAdjusterCount: Number(scope.scopedAdjusterCount || 0),
      totalRequestsBeforeScope: totalRequestsBeforeScope,
      totalRequestsAfterScope: totalRequestsAfterScope
    },
    periods: periods,
    requestsByPeriod: requestsByPeriod
  };
  if (cacheKey) {
    try { CacheService.getScriptCache().put(cacheKey, JSON.stringify(payload), 75); } catch (_) {}
  }
  return payload;
}

function managerHolidayBidSetDecision(payload) {
  const ss = getConfiguredSpreadsheet_();
  const email = Session.getActiveUser().getEmail();
  const roleResult = getUserRole(email);
  const role = roleResult.role;
  const hasManagerMembership = (typeof ptoHasRoleMembership_ === 'function') ? ptoHasRoleMembership_(roleResult, 'MANAGER') : role === 'MANAGER';
  const isElevatedScope = role === 'WFM' || (role === 'ADMIN' && !hasManagerMembership);
  if (role !== 'MANAGER' && role !== 'WFM' && role !== 'ADMIN') throw new Error('Unauthorized.');
  const mgr = hbGetCurrentManagerRecord_(ss, email) || { department: '', holidayBidAdmin: false };
  if (!isElevatedScope && !mgr.holidayBidAdmin) throw new Error('Holiday Bid Admin access required.');

  const req = Object.assign({}, payload || {});
  if (!isElevatedScope) {
    const scope = hbBuildAdminScopeForManager_(ss, mgr.name, mgr.department);
    const periodReqs = hbGetRequestsForPeriod_(ss, req.periodRow, { adjusterNames: scope.adjusterNames, departments: scope.departments });
    const allowed = periodReqs.some(r => Number(r.row) === Number(req.row) && Number(r.col) === Number(req.col) && Number(r.entryIndex) === Number(req.entryIndex));
    if (!allowed) throw new Error('Request is outside your department scope.');
  }
  return hbSetRequestDecision_(ss, req);
}

function managerHolidayBidSetDecisionBatch(payload) {
  const ss = getConfiguredSpreadsheet_();
  const email = Session.getActiveUser().getEmail();
  const roleResult = getUserRole(email);
  const role = roleResult.role;
  const hasManagerMembership = (typeof ptoHasRoleMembership_ === 'function') ? ptoHasRoleMembership_(roleResult, 'MANAGER') : role === 'MANAGER';
  const isElevatedScope = role === 'WFM' || (role === 'ADMIN' && !hasManagerMembership);
  if (role !== 'MANAGER' && role !== 'WFM' && role !== 'ADMIN') throw new Error('Unauthorized.');
  const mgr = hbGetCurrentManagerRecord_(ss, email) || { name: '', department: '', holidayBidAdmin: false };
  if (!isElevatedScope && !mgr.holidayBidAdmin) throw new Error('Holiday Bid Admin access required.');

  const decision = String((payload && payload.decision) || '').trim();
  if (!decision) throw new Error('Decision is required.');
  const records = Array.isArray(payload && payload.records) ? payload.records : [];
  if (!records.length) throw new Error('No records provided.');

  const lock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
    ? ptoGetIncomingRequestWriteLock_()
    : LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const byPeriodAllowed = Object.create(null);
    if (!isElevatedScope) {
      const scope = hbBuildAdminScopeForManager_(ss, mgr.name, mgr.department);
      const periods = hbGetPeriods_(ss);
      const reqValues = hbReadIncomingRequestsValues_(ss);
      const metaMap = hbGetAdjusterMeta_(ss);
      const periodSet = Array.from(new Set(records.map(r => Number((r && r.periodRow) || 0)).filter(n => n > 0)));
      periodSet.forEach(periodRow => {
        const rows = hbGetRequestsForPeriod_(ss, periodRow, {
          adjusterNames: scope.adjusterNames,
          departments: scope.departments,
          periods: periods,
          reqValues: reqValues,
          metaMap: metaMap
        }) || [];
        byPeriodAllowed[String(periodRow)] = new Set(rows.map(r => `${Number(r.row)}:${Number(r.col)}:${Number(r.entryIndex)}`));
      });
    }

    let updated = 0;
    records.forEach(rawRec => {
      const rec = Object.assign({}, rawRec || {});
      rec.decision = decision;
      rec.periodRow = Number(rec.periodRow || 0);
      rec.row = Number(rec.row || 0);
      rec.col = Number(rec.col || 0);
      rec.entryIndex = Number(rec.entryIndex || 0);
      if (!rec.periodRow || !rec.row || !rec.col || !Number.isFinite(rec.entryIndex)) return;
      if (!isElevatedScope) {
        const allowSet = byPeriodAllowed[String(rec.periodRow)] || new Set();
        const key = `${rec.row}:${rec.col}:${rec.entryIndex}`;
        if (!allowSet.has(key)) throw new Error('One or more requests are outside your department scope.');
      }
      hbSetRequestDecision_(ss, rec);
      updated++;
    });
    return { ok: true, updated: updated, total: records.length };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function managerGetHolidayBidAdminDebug(periodRow) {
  const ss = getConfiguredSpreadsheet_();
  const email = Session.getActiveUser().getEmail();
  const roleResult = getUserRole(email);
  const role = roleResult.role;
  const hasManagerMembership = (typeof ptoHasRoleMembership_ === 'function') ? ptoHasRoleMembership_(roleResult, 'MANAGER') : role === 'MANAGER';
  const isElevatedScope = role === 'WFM' || (role === 'ADMIN' && !hasManagerMembership);
  if (role !== 'MANAGER' && role !== 'WFM' && role !== 'ADMIN') throw new Error('Unauthorized.');
  const mgr = hbGetCurrentManagerRecord_(ss, email) || { name: '', department: '', holidayBidAdmin: false };
  if (!isElevatedScope && !mgr.holidayBidAdmin) throw new Error('Holiday Bid Admin access required.');

  const pRow = Number(periodRow || 0);
  if (!pRow) throw new Error('Period row is required.');
  const period = hbGetPeriods_(ss).find(p => Number(p.row) === pRow);
  if (!period) throw new Error('Holiday Bid period not found.');

  const scope = isElevatedScope
    ? { adjusterNames: [], departments: [], managers: [], scopedAdjusterCount: 0 }
    : hbBuildAdminScopeForManager_(ss, mgr.name, mgr.department);

  const block = hbGetRequestsForPeriod_(ss, pRow, isElevatedScope
    ? { returnMeta: true }
    : { adjusterNames: scope.adjusterNames, departments: scope.departments, returnMeta: true });
  const rows = block.rows || [];
  return {
    periodRow: pRow,
    period: {
      startText: period.startText,
      endText: period.endText,
      open: period.open,
      complete: period.complete,
      approved: period.approved
    },
    scope: {
      scopedDepartments: scope.departments,
      scopedManagers: scope.managers,
      scopedAdjusterCount: Number(scope.scopedAdjusterCount || 0)
    },
    counts: {
      beforeScope: Number(block.beforeScopeCount || 0),
      afterScope: Number(block.afterScopeCount || 0),
      matchedByAdjuster: Number((block.scopeStats && block.scopeStats.matchedByAdjusterCount) || 0),
      matchedByDepartment: Number((block.scopeStats && block.scopeStats.matchedByDepartmentCount) || 0),
      returnedRows: rows.length
    },
    sample: rows.slice(0, 25).map(r => ({
      adjuster: r.adjuster,
      department: r.department,
      manager: r.manager,
      date: r.date,
      status: r.status,
      type: r.type,
      preference: r.preference
    }))
  };
}

function wfmGetHolidayBidBoardData() {
  const ss = getConfiguredSpreadsheet_();
  const role = getUserRole(Session.getActiveUser().getEmail()).role;
  if (role !== 'WFM' && role !== 'ADMIN') throw new Error('WFM access required.');
  const periods = hbGetPeriods_(ss);
  const reqValues = hbReadIncomingRequestsValues_(ss);
  const metaMap = hbGetAdjusterMeta_(ss);
  return {
    periods: periods.map(p => ({
      row: p.row,
      startText: p.startText,
      endText: p.endText,
      open: p.open,
      complete: p.complete,
      approved: p.approved
    })),
    requestsByPeriod: periods.map(p => ({
      periodRow: p.row,
      requests: hbGetRequestsForPeriod_(ss, p.row, { period: p, periods: periods, reqValues: reqValues, metaMap: metaMap })
    }))
  };
}

function wfmHolidayBidCreatePeriod(startDate, endDate, options) {
  const ss = getConfiguredSpreadsheet_();
  const role = getUserRole(Session.getActiveUser().getEmail()).role;
  if (role !== 'WFM' && role !== 'ADMIN') throw new Error('WFM access required.');
  const out = hbCreatePeriod_(ss, startDate, endDate);
  return ptoBuildWriteResponse_(out, { startDate: startDate, endDate: endDate, options: options || {} });
}

function wfmHolidayBidSetPeriodState(periodRow, patch, options) {
  const ss = getConfiguredSpreadsheet_();
  const role = getUserRole(Session.getActiveUser().getEmail()).role;
  if (role !== 'WFM' && role !== 'ADMIN') throw new Error('WFM access required.');
  const out = hbSetPeriodState_(ss, periodRow, patch || {});
  return ptoBuildWriteResponse_(out, { periodRow: periodRow, patch: patch || {}, options: options || {} });
}

function wfmHolidayBidSetDecision(payload) {
  const ss = getConfiguredSpreadsheet_();
  const role = getUserRole(Session.getActiveUser().getEmail()).role;
  if (role !== 'WFM' && role !== 'ADMIN') throw new Error('WFM access required.');
  const out = hbSetRequestDecision_(ss, payload || {});
  return ptoBuildWriteResponse_(out, payload || {});
}

function wfmHolidayBidSetDecisionBatch(payload) {
  const ss = getConfiguredSpreadsheet_();
  const role = getUserRole(Session.getActiveUser().getEmail()).role;
  if (role !== 'WFM' && role !== 'ADMIN') throw new Error('WFM access required.');
  const decision = String((payload && payload.decision) || '').trim();
  if (!decision) throw new Error('Decision is required.');
  const records = Array.isArray(payload && payload.records) ? payload.records : [];
  if (!records.length) throw new Error('No records provided.');
  const lock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
    ? ptoGetIncomingRequestWriteLock_()
    : LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    let updated = 0;
    records.forEach(rawRec => {
      const rec = Object.assign({}, rawRec || {});
      rec.decision = decision;
      rec.row = Number(rec.row || 0);
      rec.col = Number(rec.col || 0);
      rec.entryIndex = Number(rec.entryIndex || 0);
      if (!rec.row || !rec.col || !Number.isFinite(rec.entryIndex)) return;
      hbSetRequestDecision_(ss, rec);
      updated++;
    });
    return ptoBuildWriteResponse_({
      ok: true,
      updated: updated,
      total: records.length,
      invalidateKeys: ['holiday_bid', 'incoming_requests', 'wfm_calendar', 'pending_approvals']
    }, payload || {});
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function wfmHolidayBidSetWeekLabelBatch(payload) {
  const ss = getConfiguredSpreadsheet_();
  const role = getUserRole(Session.getActiveUser().getEmail()).role;
  if (role !== 'WFM' && role !== 'ADMIN') throw new Error('WFM access required.');
  const weekLabel = String((payload && payload.weekLabel) || '').trim();
  const records = Array.isArray(payload && payload.records) ? payload.records : [];
  if (!records.length) throw new Error('No records provided.');

  const reqSheet = ss.getSheetByName('Incoming Requests');
  if (!reqSheet) throw new Error('Incoming Requests sheet not found.');
  const lock = (typeof ptoGetIncomingRequestWriteLock_ === 'function')
    ? ptoGetIncomingRequestWriteLock_()
    : LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    let updated = 0;
    const groupedByCell = Object.create(null);
    records.forEach(rawRec => {
      const rec = Object.assign({}, rawRec || {});
      const row = Number(rec.row || 0);
      const col = Number(rec.col || 0);
      const entryIndex = Number(rec.entryIndex || 0);
      if (!(row > 0) || !(col > 0) || !Number.isFinite(entryIndex)) return;
      const key = `${row}:${col}`;
      if (!groupedByCell[key]) groupedByCell[key] = [];
      groupedByCell[key].push(entryIndex);
    });

    Object.keys(groupedByCell).forEach(key => {
      const parts = key.split(':');
      const row = Number(parts[0] || 0);
      const col = Number(parts[1] || 0);
      if (!(row > 0) || !(col > 0)) return;
      const adjuster = String(reqSheet.getRange(row, 1).getValue() || '').trim();
      const raw = String(reqSheet.getRange(row, col).getValue() || '');
      if (typeof ptoAssertIncomingRowMatchesAdjuster_ === 'function') {
        ptoAssertIncomingRowMatchesAdjuster_(reqSheet, row, adjuster);
      }
      const entries = hbParseIncomingCellDetailed_(raw, adjuster);
      if (!entries.length) return;
      const targetIndexes = new Set((groupedByCell[key] || []).map(n => Number(n)));
      let changed = false;
      entries.forEach((entry, idx) => {
        if (!targetIndexes.has(idx)) return;
        const nextType = hbRewriteHolidayBidTypeWeekLabel_(entry.type, weekLabel);
        if (nextType !== String(entry.type || '')) {
          entry.type = nextType;
          changed = true;
          updated++;
        }
      });
      if (!changed) return;
      const rebuilt = entries.map(e => `${adjuster}.${e.dateMdy}.${e.type}.${e.submittedMdy}.${e.status}`).join(' | ');
      if (typeof ptoAssertIncomingCellMatchesAdjuster_ === 'function') {
        ptoAssertIncomingCellMatchesAdjuster_(rebuilt, adjuster, hbParseIncomingCellDetailed_);
      }
      reqSheet.getRange(row, col).setValue(rebuilt);
    });

    if (typeof ptoInvalidateAllCaches_ === 'function') ptoInvalidateAllCaches_();
    else if (typeof wfmInvalidateDataCaches_ === 'function') wfmInvalidateDataCaches_();
    return {
      ok: true,
      updated: updated,
      invalidateKeys: ['holiday_bid', 'incoming_requests', 'wfm_calendar', 'pending_approvals']
    };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function ptoNotifyFindHeaderIndex_(headers, candidates, fallbackIndex) {
  const normalized = (headers || []).map(ptoNotifyNormalizeHeader_);
  for (let i = 0; i < candidates.length; i++) {
    const token = ptoNotifyNormalizeHeader_(candidates[i]);
    const idx = normalized.indexOf(token);
    if (idx >= 0) return idx;
  }
  return typeof fallbackIndex === 'number' ? fallbackIndex : 0;
}

function ptoNotifyAsMdy_(value) {
  if (value instanceof Date && !isNaN(value)) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'M/d/yyyy');
  }
  const s = String(value || '').trim();
  if (!s) return '';
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return Number(m[2]) + '/' + Number(m[3]) + '/' + Number(m[1]);
  const d = new Date(s);
  if (!isNaN(d)) return Utilities.formatDate(d, Session.getScriptTimeZone(), 'M/d/yyyy');
  return s;
}

function ptoNotifyBuildRequestDetails_(params) {
  const fallbackType = String((params && (params.leaveTypeDisplay || params.leaveType)) || 'PTO').trim() || 'PTO';
  const rawDates = Array.isArray(params && params.dates) ? params.dates : [];
  const rawDetails = Array.isArray(params && params.requestDetails) ? params.requestDetails : [];
  const seen = Object.create(null);
  const out = [];

  const pushDetail = function(dateValue, typeValue) {
    const dateText = ptoNotifyAsMdy_(dateValue);
    const leaveTypeDisplay = String(typeValue || fallbackType).trim() || fallbackType;
    if (!dateText || !leaveTypeDisplay) return;
    const key = String(dateText + '|' + leaveTypeDisplay).toLowerCase();
    if (seen[key]) return;
    seen[key] = true;
    out.push({
      dateText: dateText,
      leaveTypeDisplay: leaveTypeDisplay
    });
  };

  rawDetails.forEach(function(detail) {
    const item = (detail && typeof detail === 'object') ? detail : {};
    pushDetail(
      item.dateText || item.date || item.dateIso || item.dateISO || item.dateMdy,
      item.leaveTypeDisplay || item.type || item.leaveType
    );
  });

  if (!out.length) {
    rawDates.forEach(function(dateValue) {
      pushDetail(dateValue, fallbackType);
    });
  }

  out.sort(function(a, b) {
    const aTs = new Date(String(a.dateText || '')).getTime();
    const bTs = new Date(String(b.dateText || '')).getTime();
    if (!isNaN(aTs) && !isNaN(bTs) && aTs !== bTs) return aTs - bTs;
    if (!isNaN(aTs) && isNaN(bTs)) return -1;
    if (isNaN(aTs) && !isNaN(bTs)) return 1;
    return String(a.dateText || '').localeCompare(String(b.dateText || ''))
      || String(a.leaveTypeDisplay || '').localeCompare(String(b.leaveTypeDisplay || ''));
  });

  return out;
}

function ptoNotifySummarizeTypes_(details) {
  const seen = Object.create(null);
  const types = [];
  (Array.isArray(details) ? details : []).forEach(function(detail) {
    const clean = String((detail && detail.leaveTypeDisplay) || '').trim();
    const key = clean.toLowerCase();
    if (!clean || seen[key]) return;
    seen[key] = true;
    types.push(clean);
  });
  return {
    types: types,
    hasSingleType: types.length === 1,
    subjectType: types.length === 1 ? types[0] : 'multiple request types'
  };
}

function ptoNotifyGetManagerInfoForAdjuster_(ss, adjusterName) {
  const workbook = ss || getConfiguredSpreadsheet_();
  const cleanAdjuster = String(adjusterName || '').trim();
  const cleanAdjusterKey = cleanAdjuster.toLowerCase();
  const cleanAdjusterNorm = ptoNotifyNormalizePersonKey_(cleanAdjuster);
  if (!cleanAdjuster) return { managerName: '', managerEmail: '' };

  const memo = (typeof ptoExecMemo_ === 'function') ? ptoExecMemo_() : null;
  if (memo) {
    if (!memo.notifyManagerLookupByAdjuster) memo.notifyManagerLookupByAdjuster = Object.create(null);
    if (!memo.notifyAdjusterManagerDirectory) memo.notifyAdjusterManagerDirectory = null;
    if (!memo.notifyManagerEmailByName) memo.notifyManagerEmailByName = null;
    if (Object.prototype.hasOwnProperty.call(memo.notifyManagerLookupByAdjuster, cleanAdjusterKey)) {
      return memo.notifyManagerLookupByAdjuster[cleanAdjusterKey];
    }
  }

  let managerName = '';
  let managerEmail = '';

  let adjusterDirectory = memo ? memo.notifyAdjusterManagerDirectory : null;
  if (!adjusterDirectory || !adjusterDirectory.exact || !adjusterDirectory.normalized) {
    adjusterDirectory = {
      exact: Object.create(null),
      normalized: Object.create(null)
    };
    const adjusterSheet = workbook.getSheetByName('Adjusters');
    if (adjusterSheet && adjusterSheet.getLastRow() > 1) {
      const values = (typeof ptoGetSheetValuesCached_ === 'function')
        ? ptoGetSheetValuesCached_(workbook, 'Adjusters')
        : adjusterSheet.getDataRange().getValues();
      const headers = (values[0] || []).map(h => String(h || '').trim());
      const iAdjuster = ptoNotifyFindHeaderIndex_(headers, ['Adjuster', 'Employee', 'Name'], 0);
      const iManager = ptoNotifyFindHeaderIndex_(headers, ['Manager'], 1);
      const iManagerEmail = ptoNotifyFindHeaderIndex_(headers, ['Manager Email', 'Manager Work Email'], -1);

      for (let r = 1; r < values.length; r++) {
        const row = values[r] || [];
        const adjusterLabel = String(row[iAdjuster] || '').trim();
        const adjKey = adjusterLabel.toLowerCase();
        const adjNorm = ptoNotifyNormalizePersonKey_(adjusterLabel);
        if (!adjKey && !adjNorm) continue;
        const info = {
          managerName: String(row[iManager] || '').trim(),
          managerEmail: iManagerEmail >= 0 ? String(row[iManagerEmail] || '').trim() : ''
        };
        if (adjKey && !Object.prototype.hasOwnProperty.call(adjusterDirectory.exact, adjKey)) {
          adjusterDirectory.exact[adjKey] = info;
        }
        if (adjNorm && !Object.prototype.hasOwnProperty.call(adjusterDirectory.normalized, adjNorm)) {
          adjusterDirectory.normalized[adjNorm] = info;
        }
      }
    }
    if (memo) memo.notifyAdjusterManagerDirectory = adjusterDirectory;
  }

  const matchedAdjusterInfo = adjusterDirectory
    ? (
        (cleanAdjusterKey && Object.prototype.hasOwnProperty.call(adjusterDirectory.exact, cleanAdjusterKey) && adjusterDirectory.exact[cleanAdjusterKey])
        || (cleanAdjusterNorm && Object.prototype.hasOwnProperty.call(adjusterDirectory.normalized, cleanAdjusterNorm) && adjusterDirectory.normalized[cleanAdjusterNorm])
      )
    : null;
  if (matchedAdjusterInfo) {
    const info = matchedAdjusterInfo || {};
    managerName = String(info.managerName || '').trim();
    managerEmail = String(info.managerEmail || '').trim();
  }

  if (!managerEmail && managerName) {
    const managerKey = String(managerName || '').trim().toLowerCase();
    const managerNorm = ptoNotifyNormalizePersonKey_(managerName);
    let managerEmailByName = memo ? memo.notifyManagerEmailByName : null;
    if (!managerEmailByName || !managerEmailByName.exact || !managerEmailByName.normalized) {
      managerEmailByName = {
        exact: Object.create(null),
        normalized: Object.create(null)
      };
      const managerSheet = workbook.getSheetByName('Managers');
      if (managerSheet && managerSheet.getLastRow() > 1) {
        const values = (typeof ptoGetSheetValuesCached_ === 'function')
          ? ptoGetSheetValuesCached_(workbook, 'Managers')
          : managerSheet.getDataRange().getValues();
        const headers = (values[0] || []).map(h => String(h || '').trim());
        const iName = ptoNotifyFindHeaderIndex_(headers, ['Manager Name', 'Manager', 'Name'], 0);
        const iEmail = ptoNotifyFindHeaderIndex_(headers, ['Email', 'Work Email', 'Manager Email'], -1);
        if (iEmail >= 0) {
          for (let r = 1; r < values.length; r++) {
            const row = values[r] || [];
            const managerLabel = String(row[iName] || '').trim();
            const key = managerLabel.toLowerCase();
            const norm = ptoNotifyNormalizePersonKey_(managerLabel);
            const email = String(row[iEmail] || '').trim();
            if (key && !Object.prototype.hasOwnProperty.call(managerEmailByName.exact, key)) {
              managerEmailByName.exact[key] = email;
            }
            if (norm && !Object.prototype.hasOwnProperty.call(managerEmailByName.normalized, norm)) {
              managerEmailByName.normalized[norm] = email;
            }
          }
        }
      }
      if (memo) memo.notifyManagerEmailByName = managerEmailByName;
    }
    if (managerEmailByName) {
      const exactEmail = managerKey && Object.prototype.hasOwnProperty.call(managerEmailByName.exact, managerKey)
        ? managerEmailByName.exact[managerKey]
        : '';
      const normalizedEmail = managerNorm && Object.prototype.hasOwnProperty.call(managerEmailByName.normalized, managerNorm)
        ? managerEmailByName.normalized[managerNorm]
        : '';
      managerEmail = String(exactEmail || normalizedEmail || '').trim();
    }
  }

  const result = { managerName: managerName, managerEmail: managerEmail };
  if (memo) {
    if (cleanAdjusterKey) memo.notifyManagerLookupByAdjuster[cleanAdjusterKey] = result;
    if (cleanAdjusterNorm) memo.notifyManagerLookupByAdjuster[cleanAdjusterNorm] = result;
  }
  return result;
}

function ptoSendApprovalManagerEmail_(params) {
  const next = Object.assign({}, params || {}, { action: 'approved' });
  return ptoSendManagerStatusEmail_(next);
}

function ptoSendDeniedManagerEmail_(params) {
  const next = Object.assign({}, params || {}, { action: 'denied' });
  return ptoSendManagerStatusEmail_(next);
}

function ptoSendCancelledManagerEmail_(params) {
  const next = Object.assign({}, params || {}, { action: 'cancelled' });
  return ptoSendManagerStatusEmail_(next);
}

function ptoSendWaitlistedManagerEmail_(params) {
  const next = Object.assign({}, params || {}, { action: 'waitlisted' });
  return ptoSendManagerStatusEmail_(next);
}

function ptoQueueManagerStatusEmailRetry_(params, errorMessage) {
  const original = (params && typeof params === 'object') ? params : {};
  const action = String(original.action || 'approved').trim().toLowerCase();
  const ss = original && original.ss ? original.ss : getConfiguredSpreadsheet_();
  const nextParams = Object.assign({}, original);
  delete nextParams.ss;
  delete nextParams.__queueDispatch;
  const fallbackActorEmail = String(nextParams.actorEmail || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (fallbackActorEmail && !nextParams.actorEmail) nextParams.actorEmail = fallbackActorEmail;
  if (!nextParams.actorName && fallbackActorEmail) {
    nextParams.actorName = ptoResolveManagerStatusActorName_(ss, fallbackActorEmail);
  }
  try {
    if (typeof ptoFastRequestEnsureSupportInfra_ === 'function') ptoFastRequestEnsureSupportInfra_(ss);
    else if (typeof ptoFastRequestEnsureTriggers_ === 'function') ptoFastRequestEnsureTriggers_(ss);
  } catch (_) {}
  if (typeof ptoFastRequestQueueJob_ !== 'function') {
    return { ok: false, message: String(errorMessage || 'Queue retry support is unavailable.') };
  }
  try {
    const queueRes = ptoFastRequestQueueJob_(ss, 'manager_status_email', {
      action: action,
      deferOnly: true,
      params: nextParams
    }, {
      clientTxnId: ptoExtractClientTxnId_(nextParams, '')
    });
    if (!queueRes || queueRes.ok === false) {
      return { ok: false, message: String((queueRes && queueRes.message) || errorMessage || 'Unable to queue email retry.') };
    }
    return {
      ok: true,
      deferred: true,
      queued: true,
      jobId: String(queueRes.jobId || '')
    };
  } catch (e) {
    return { ok: false, message: (e && e.message) ? e.message : String(e || errorMessage || 'Unable to queue email retry.') };
  }
}

function ptoResolveManagerStatusActorName_(ss, actorEmail) {
  const email = String(actorEmail || '').trim().toLowerCase();
  if (!email) return '';
  const memo = ptoExecMemo_();
  if (!memo.notifyActorNameByEmail) memo.notifyActorNameByEmail = {};
  if (Object.prototype.hasOwnProperty.call(memo.notifyActorNameByEmail, email)) {
    return String(memo.notifyActorNameByEmail[email] || '').trim();
  }

  const workbook = ss || getConfiguredSpreadsheet_();
  const sources = [
    {
      sheetNames: ['Adjusters'],
      nameHeaders: ['Adjuster', 'Employee', 'Name'],
      emailHeaders: ['Work Email', 'Email'],
      fallbackNameCol: 0,
      fallbackEmailCol: 2
    },
    {
      sheetNames: ['Managers'],
      nameHeaders: ['Manager Name', 'Manager', 'Name', 'Employee'],
      emailHeaders: ['Email', 'Work Email'],
      fallbackNameCol: 0,
      fallbackEmailCol: 4
    },
    {
      sheetNames: ['WFM', 'Workforce Management', 'Workforce'],
      nameHeaders: ['Name', 'Employee', 'WFM'],
      emailHeaders: ['Email', 'Work Email'],
      fallbackNameCol: 0,
      fallbackEmailCol: 1
    },
    {
      sheetNames: ['HR', 'Human Resources'],
      nameHeaders: ['Name', 'Employee'],
      emailHeaders: ['Email', 'Work Email'],
      fallbackNameCol: 0,
      fallbackEmailCol: 1
    },
    {
      sheetNames: ['Admin', 'Admins'],
      nameHeaders: ['Name', 'Admin'],
      emailHeaders: ['Email', 'Work Email'],
      fallbackNameCol: 0,
      fallbackEmailCol: 1
    }
  ];

  let resolved = '';
  for (let i = 0; i < sources.length && !resolved; i++) {
    const source = sources[i];
    let sheet = null;
    if (typeof getFirstExistingSheet_ === 'function') {
      try {
        sheet = getFirstExistingSheet_(workbook, source.sheetNames);
      } catch (_) {
        sheet = null;
      }
    }
    if (!sheet) {
      for (let s = 0; s < source.sheetNames.length; s++) {
        const candidate = workbook.getSheetByName(source.sheetNames[s]);
        if (candidate) {
          sheet = candidate;
          break;
        }
      }
    }
    if (!sheet) continue;

    const values = (typeof ptoGetSheetValuesCached_ === 'function')
      ? ptoGetSheetValuesCached_(workbook, sheet.getName())
      : sheet.getDataRange().getValues();
    if (!values || values.length < 2) continue;
    const headers = (values[0] || []).map(function(header) { return String(header || '').trim(); });
    const iName = ptoNotifyFindHeaderIndex_(headers, source.nameHeaders, source.fallbackNameCol);
    const iEmail = ptoNotifyFindHeaderIndex_(headers, source.emailHeaders, source.fallbackEmailCol);
    if (iName < 0 || iEmail < 0) continue;

    for (let r = 1; r < values.length; r++) {
      const row = values[r] || [];
      const rowEmail = String(row[iEmail] || '').trim().toLowerCase();
      if (!rowEmail || rowEmail !== email) continue;
      resolved = String(row[iName] || '').trim();
      if (resolved) break;
    }
  }

  memo.notifyActorNameByEmail[email] = resolved;
  return resolved;
}

function ptoResolveManagerStatusSender_(params) {
  const rawParams = (params && typeof params === 'object') ? params : {};
  const ss = rawParams && rawParams.ss ? rawParams.ss : getConfiguredSpreadsheet_();
  const actorEmail = String(rawParams.actorEmail || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const actorName = String(rawParams.actorName || ptoResolveManagerStatusActorName_(ss, actorEmail) || '').trim();
  const senderName = actorName || actorEmail || 'WFM Automated Message';
  const options = { name: senderName };
  if (actorEmail) options.replyTo = actorEmail;
  if (actorEmail && typeof GmailApp !== 'undefined' && GmailApp && typeof GmailApp.getAliases === 'function') {
    try {
      const aliases = GmailApp.getAliases() || [];
      for (let i = 0; i < aliases.length; i++) {
        const alias = String(aliases[i] || '').trim();
        if (alias && alias.toLowerCase() === actorEmail) {
          options.from = alias;
          break;
        }
      }
    } catch (_) {}
  }
  const mailOptions = Object.assign({}, options);
  if (Object.prototype.hasOwnProperty.call(mailOptions, 'from')) delete mailOptions.from;
  return {
    actorEmail: actorEmail,
    actorName: senderName,
    gmailOptions: options,
    mailOptions: mailOptions
  };
}

function ptoSendManagerStatusEmail_(params) {
  const ss = params && params.ss ? params.ss : getConfiguredSpreadsheet_();
  const adjusterName = String(params && params.adjusterName || '').trim();
  const action = String(params && params.action || 'approved').trim().toLowerCase();
  const source = String(params && params.source || '').trim().toLowerCase();
  const requestDetails = ptoNotifyBuildRequestDetails_(params);
  if (!adjusterName || !requestDetails.length) return { ok: false, message: 'Missing adjuster or request details.' };

  const mgr = ptoNotifyGetManagerInfoForAdjuster_(ss, adjusterName);
  const managerName = mgr.managerName || 'Manager';
  const managerEmail = String(mgr.managerEmail || '').trim();
  if (!managerEmail) {
    return { ok: false, message: 'Manager email not found for ' + adjusterName };
  }

  const typeSummary = ptoNotifySummarizeTypes_(requestDetails);
  const detailLines = requestDetails.map(function(detail) {
    return '- ' + detail.dateText + ': ' + detail.leaveTypeDisplay;
  }).join('\n');
  const sender = ptoResolveManagerStatusSender_(Object.assign({}, params || {}, { ss: ss }));

  let subject = '';
  let introLine = '';
  if (action === 'denied') {
    subject = typeSummary.hasSingleType
      ? `${adjusterName} ${typeSummary.subjectType} was denied`
      : `${adjusterName} requests were denied`;
    introLine = `${adjusterName} had the following time-off request${requestDetails.length === 1 ? '' : 's'} denied:`;
  } else if (action === 'cancelled') {
    subject = typeSummary.hasSingleType
      ? `${adjusterName} ${typeSummary.subjectType} was cancelled`
      : `${adjusterName} requests were cancelled`;
    introLine = `${adjusterName} had the following time-off request${requestDetails.length === 1 ? '' : 's'} cancelled:`;
  } else if (action === 'waitlisted') {
    subject = typeSummary.hasSingleType
      ? `${adjusterName} ${typeSummary.subjectType} was waitlisted`
      : `${adjusterName} requests were waitlisted`;
    introLine = `${adjusterName} had the following time-off request${requestDetails.length === 1 ? '' : 's'} waitlisted:`;
  } else {
    if (source === 'auto') {
      subject = typeSummary.hasSingleType
        ? `${adjusterName} was auto-approved for ${typeSummary.subjectType}`
        : `${adjusterName} requests were auto-approved`;
      introLine = `${adjusterName} had the following time-off request${requestDetails.length === 1 ? '' : 's'} auto-approved:`;
    } else if (source === 'manager') {
      subject = typeSummary.hasSingleType
        ? `${adjusterName} was approved by manager for ${typeSummary.subjectType}`
        : `${adjusterName} requests were approved by manager`;
      introLine = `${adjusterName} had the following time-off request${requestDetails.length === 1 ? '' : 's'} approved by manager:`;
    } else if (source === 'holidaybid') {
      subject = typeSummary.hasSingleType
        ? `${adjusterName} was approved for ${typeSummary.subjectType}`
        : `${adjusterName} holiday bid requests were approved`;
      introLine = `${adjusterName} had the following holiday bid request${requestDetails.length === 1 ? '' : 's'} approved:`;
    } else {
      subject = typeSummary.hasSingleType
        ? `${adjusterName} was approved by WFM for ${typeSummary.subjectType}`
        : `${adjusterName} requests were approved by WFM`;
      introLine = `${adjusterName} had the following time-off request${requestDetails.length === 1 ? '' : 's'} approved by WFM:`;
    }
  }

  const body = [
    managerName + ',',
    '',
    introLine,
    detailLines,
    action === 'approved' ? '' : null,
    action === 'approved' ? 'Please direct them to add to Rippling.' : null,
    '',
    'Best,',
    sender.actorName || 'WFM Automated Message'
  ].filter(function(line) { return line != null; }).join('\n');

  try {
    GmailApp.sendEmail(managerEmail, subject, body, sender.gmailOptions);
    return { ok: true, to: managerEmail, subject: subject };
  } catch (e) {
    try {
      MailApp.sendEmail(managerEmail, subject, body, sender.mailOptions);
      return { ok: true, to: managerEmail, subject: subject, fallback: true };
    } catch (inner) {
      const message = (inner && inner.message) ? inner.message : String(inner || e);
      if (params && params.__queueDispatch) {
        return { ok: false, message: message };
      }
      const retryRes = ptoQueueManagerStatusEmailRetry_(Object.assign({}, params || {}, {
        ss: ss,
        action: action
      }), message);
      if (retryRes && retryRes.ok) {
        return {
          ok: true,
          to: managerEmail,
          subject: subject,
          deferred: true,
          queued: true,
          jobId: String(retryRes.jobId || '')
        };
      }
      return { ok: false, message: String((retryRes && retryRes.message) || message) };
    }
  }
}

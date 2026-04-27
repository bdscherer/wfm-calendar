function ptoAuditLogSheetName_() {
  return 'Audit Log';
}

function hrPerfNow_() {
  return (typeof ptoPerfNow_ === 'function') ? ptoPerfNow_() : Date.now();
}

function hrPerfLog_(label, meta) {
  if (typeof ptoLogPerf_ === 'function') ptoLogPerf_(label, meta);
}

function ptoAuditHeaders_() {
  return [
    'event_id',
    'occurred_at_iso',
    'actor_email',
    'actor_role',
    'action',
    'target_adjuster',
    'target_date',
    'request_type',
    'from_status',
    'to_status',
    'reason',
    'sr_director',
    'source',
    'context_json'
  ];
}

function ptoAuditOutputHeaders_() {
  return [
    'event_id',
    'occurred_at_iso',
    'determined_by',
    'determined_by_role',
    'action_label',
    'target_adjuster',
    'target_date',
    'request_type',
    'from_status',
    'to_status',
    'reason',
    'sr_director',
    'source',
    'request_category',
    'requested_dates',
    'requested_day_count',
    'requested_units',
    'requested_hours',
    'day_portion',
    'submitted_at_iso',
    'notice_days_to_start',
    'policy_basis',
    'context_json'
  ];
}

function ptoAuditCsvSafeValue_(value) {
  const raw = String(value == null ? '' : value);
  // Guard against formula execution when CSV is opened in spreadsheet apps.
  if (/^[\t\r\n ]*[=+\-@]/.test(raw)) return "'" + raw;
  return raw;
}

function ptoAuditHeaderMap_(headers) {
  const out = Object.create(null);
  (headers || []).forEach((h, idx) => {
    out[String(h || '').trim().toLowerCase()] = idx;
  });
  return out;
}

function ptoAuditParseContext_(contextJson) {
  const raw = String(contextJson || '').trim();
  if (!raw) return {};
  try {
    const parsed = JSON.parse(raw);
    return (parsed && typeof parsed === 'object') ? parsed : {};
  } catch (e) {
    return {};
  }
}

function ptoAuditToIsoDate_(value) {
  if (value instanceof Date && !isNaN(value)) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const text = String(value || '').trim();
  if (!text) return '';
  let m = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) {
    const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return isNaN(d) ? '' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  m = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    const d = new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2]));
    return isNaN(d) ? '' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const parsed = new Date(text);
  if (isNaN(parsed)) return '';
  return Utilities.formatDate(parsed, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function ptoAuditToIsoMoment_(value) {
  if (value instanceof Date && !isNaN(value)) return value.toISOString();
  const text = String(value || '').trim();
  if (!text) return '';
  const parsed = new Date(text);
  if (isNaN(parsed)) return '';
  if (text.indexOf('T') < 0 && !/[+-]\d{2}:?\d{2}$/.test(text) && text.indexOf('Z') < 0) return '';
  return parsed.toISOString();
}

function ptoAuditPickSubmittedAtIso_(rowObj, contextObj) {
  const ctx = contextObj || {};
  const candidates = [
    ctx.submittedAtIso,
    ctx.submitted_at_iso,
    ctx.submittedAt,
    ctx.submittedMdy,
    (ctx.payload && ctx.payload.submittedAtIso),
    (ctx.payload && ctx.payload.submittedMdy)
  ];
  for (let i = 0; i < candidates.length; i++) {
    const momentIso = ptoAuditToIsoMoment_(candidates[i]);
    if (momentIso) return momentIso;
    const iso = ptoAuditToIsoDate_(candidates[i]);
    if (iso) return iso;
  }
  const action = String((rowObj && rowObj.action) || '').trim().toLowerCase();
  if (action.indexOf('request') >= 0 || action.indexOf('submit') >= 0) {
    return ptoAuditToIsoDate_(rowObj && rowObj.occurred_at_iso);
  }
  return '';
}

function ptoAuditExtractRequestedDates_(rowObj, contextObj) {
  const ctx = contextObj || {};
  let rawDates = [];
  if (Array.isArray(ctx.requestedDates)) rawDates = rawDates.concat(ctx.requestedDates);
  if (Array.isArray(ctx.dates)) rawDates = rawDates.concat(ctx.dates);
  if (ctx.payload && Array.isArray(ctx.payload.dates)) rawDates = rawDates.concat(ctx.payload.dates);
  if (!rawDates.length && ctx.payload && ctx.payload.startDate) {
    const startIso = ptoAuditToIsoDate_(ctx.payload.startDate);
    const endIso = ptoAuditToIsoDate_(ctx.payload.endDate || ctx.payload.startDate);
    const s = startIso ? new Date(startIso + 'T00:00:00') : null;
    const e = endIso ? new Date(endIso + 'T00:00:00') : null;
    if (s && e && !isNaN(s) && !isNaN(e)) {
      const from = new Date(Math.min(s.getTime(), e.getTime()));
      const to = new Date(Math.max(s.getTime(), e.getTime()));
      for (let d = new Date(from); d <= to; d.setDate(d.getDate() + 1)) {
        rawDates.push(Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
      }
    }
  }
  if (!rawDates.length && rowObj && rowObj.target_date) rawDates.push(rowObj.target_date);
  const out = [];
  const seen = new Set();
  rawDates.forEach(function(v) {
    const iso = ptoAuditToIsoDate_(v);
    if (!iso || seen.has(iso)) return;
    seen.add(iso);
    out.push(iso);
  });
  out.sort();
  return out;
}

function ptoAuditRequestCategory_(requestType) {
  const text = String(requestType || '').trim().toLowerCase();
  if (!text) return '';
  if (text.indexOf('unpaid') >= 0) return 'Unpaid Time';
  if (text.indexOf('sick') >= 0 || text.indexOf('call off') >= 0 || text.indexOf('calloff') >= 0) return 'Sick Time';
  if (text.indexOf('leave') >= 0 || text.indexOf('fmla') >= 0 || text.indexOf('ada') >= 0 || text.indexOf('loa') >= 0 || text.indexOf('protected') >= 0) return 'Leave';
  if (text.indexOf('pto') >= 0 || text.indexOf('vacation') >= 0 || text.indexOf('holiday bid') >= 0 || text.indexOf('wed') >= 0) return 'PTO';
  return 'Other';
}

function ptoAuditHumanizeText_(value) {
  const raw = String(value || '').trim();
  if (!raw) return '';
  return raw
    .replace(/[_]+/g, ' ')
    .replace(/\s+/g, ' ')
    .split(' ')
    .map(function(part) {
      const upper = String(part || '').toUpperCase();
      if (upper === 'HR' || upper === 'WFM' || upper === 'PTO') return upper;
      return upper ? upper.charAt(0) + upper.slice(1).toLowerCase() : '';
    })
    .join(' ');
}

function ptoAuditNormalizeStatus_(value) {
  const text = String(value || '').trim().toLowerCase();
  if (!text) return '';
  if (text === 'approved') return 'approved';
  if (text === 'denied') return 'denied';
  if (text === 'pending') return 'pending';
  if (text === 'mixed') return 'mixed';
  if (text === 'cancelled' || text === 'canceled') return 'cancelled';
  if (text.indexOf('waitlist') >= 0) return 'waitlisted';
  return text;
}

function ptoAuditIsAutoApproval_(rowObj, contextObj) {
  const base = rowObj || {};
  const ctx = contextObj || {};
  const action = String(base.action || '').trim().toLowerCase();
  const status = ptoAuditNormalizeStatus_(base.to_status);
  if (action.indexOf('auto_approved') >= 0) return true;
  if (action === 'adjuster_request_submitted' && status === 'approved') return true;
  if (ctx.autoApproved === true || ctx.isAutoApproved === true) return true;
  return false;
}

function ptoAuditRoleLabel_(roleValue, isAutoApproval) {
  if (isAutoApproval) return 'System';
  const role = String(roleValue || '').trim().toUpperCase();
  if (!role) return '';
  if (role === 'HR' || role === 'WFM') return role;
  return ptoAuditHumanizeText_(role);
}

function ptoAuditDeterminedBy_(rowObj, contextObj) {
  const base = rowObj || {};
  if (ptoAuditIsAutoApproval_(base, contextObj)) return 'Auto approval';
  const actorEmail = String(base.actor_email || '').trim();
  if (actorEmail) return actorEmail;
  const source = String(base.source || '').trim().toLowerCase();
  return source === 'system' ? 'System' : '';
}

function ptoAuditActionLabel_(rowObj) {
  const base = rowObj || {};
  const action = String(base.action || '').trim().toLowerCase();
  const status = ptoAuditNormalizeStatus_(base.to_status);
  if (status === 'cancelled' || action.indexOf('cancel') >= 0) return 'Time cancelled';
  if (status === 'denied' || action.indexOf('deny') >= 0) return 'Time denied';
  if (status === 'approved' && (action.indexOf('request') >= 0 || action.indexOf('decision') >= 0 || action.indexOf('approve') >= 0)) {
    return 'Time approved';
  }
  if (status === 'waitlisted') return 'Time waitlisted';
  if (action.indexOf('submit') >= 0 || action.indexOf('request_submitted') >= 0 || status === 'pending') return 'Time submitted';
  return ptoAuditHumanizeText_(action);
}

function ptoAuditDayPortion_(requestType, contextObj) {
  const ctx = contextObj || {};
  const direct = String(ctx.dayPortion || ctx.day_portion || '').trim();
  if (direct) return direct;
  const text = String(requestType || '').trim().toLowerCase();
  if (text.indexOf('half') >= 0 || text.indexOf('partial') >= 0 || text.indexOf('0.5') >= 0) {
    if (/\bam\b|\bmorning\b/.test(text)) return 'Partial Day (AM)';
    if (/\bpm\b|\bafternoon\b/.test(text)) return 'Partial Day (PM)';
    return 'Partial Day';
  }
  return text ? 'Full Day' : '';
}

function ptoAuditPolicyBasis_(rowObj, contextObj) {
  const toStatus = String((rowObj && rowObj.to_status) || '').trim().toLowerCase();
  if (toStatus !== 'denied') return '';
  const ctx = contextObj || {};
  const explicit = String(ctx.policyBasis || ctx.policy_basis || '').trim();
  if (explicit) return explicit;
  const reason = String((rowObj && rowObj.reason) || '').trim();
  const low = reason.toLowerCase();
  if (!low) return 'Not specified';
  if (low.indexOf('staff') >= 0 || low.indexOf('capacity') >= 0 || low.indexOf('coverage') >= 0) return 'Staffing / Coverage';
  if (low.indexOf('notice') >= 0 || low.indexOf('lead') >= 0 || low.indexOf('minimum') >= 0) return 'Notice Window';
  if (low.indexOf('final written') >= 0) return 'Final Written';
  return reason;
}

function ptoAuditNoticeDays_(submittedIso, requestedDates) {
  const sub = ptoAuditToIsoDate_(submittedIso);
  const dates = Array.isArray(requestedDates) ? requestedDates : [];
  if (!sub || !dates.length) return '';
  const start = String(dates[0] || '');
  if (!start) return '';
  const subDate = new Date(sub + 'T00:00:00');
  const reqDate = new Date(start + 'T00:00:00');
  if (isNaN(subDate) || isNaN(reqDate)) return '';
  const delta = Math.round((reqDate.getTime() - subDate.getTime()) / 86400000);
  return String(delta);
}

function ptoAuditEnrichRow_(rowObj) {
  const base = rowObj || {};
  const ctx = ptoAuditParseContext_(base.context_json);
  const requestType = String(base.request_type || (ctx.payload && ctx.payload.type) || '').trim();
  const requestedDates = ptoAuditExtractRequestedDates_(base, ctx);
  const dayPortion = ptoAuditDayPortion_(requestType, ctx);
  const perDayUnits = String(dayPortion || '').toLowerCase().indexOf('partial') >= 0 ? 0.5 : 1;
  const requestedDayCount = Number((ctx.requestedDayCount != null ? ctx.requestedDayCount : requestedDates.length) || 0);
  const requestedUnitsRaw = (ctx.requestedUnits != null) ? Number(ctx.requestedUnits) : (requestedDayCount * perDayUnits);
  const requestedUnits = Number.isFinite(requestedUnitsRaw) ? requestedUnitsRaw : 0;
  const submittedAtIso = ptoAuditPickSubmittedAtIso_(base, ctx);
  const noticeDays = ptoAuditNoticeDays_(submittedAtIso, requestedDates);
  const isAutoApproval = ptoAuditIsAutoApproval_(base, ctx);
  return {
    determined_by: ptoAuditDeterminedBy_(base, ctx),
    determined_by_role: ptoAuditRoleLabel_(base.actor_role, isAutoApproval),
    action_label: ptoAuditActionLabel_(base, ctx),
    request_category: ptoAuditRequestCategory_(requestType),
    requested_dates: requestedDates.join(' | '),
    requested_day_count: String(requestedDayCount || 0),
    requested_units: String(requestedUnits || 0),
    requested_hours: String(Number(requestedUnits * 8) || 0),
    day_portion: dayPortion,
    submitted_at_iso: submittedAtIso,
    notice_days_to_start: noticeDays,
    policy_basis: ptoAuditPolicyBasis_(base, ctx)
  };
}

function ptoEnsureAuditLogSheet_(ss) {
  const workbook = ss || getConfiguredSpreadsheet_();
  let sh = workbook.getSheetByName(ptoAuditLogSheetName_());
  if (!sh) {
    sh = workbook.insertSheet(ptoAuditLogSheetName_());
  }
  const headers = ptoAuditHeaders_();
  const width = headers.length;
  const existing = sh.getLastRow() >= 1
    ? sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), width)).getValues()[0]
    : [];
  const headerMismatch = headers.some((h, i) => String(existing[i] || '').trim() !== h);
  if (sh.getLastRow() < 1 || headerMismatch) {
    sh.getRange(1, 1, 1, width).setValues([headers]);
  }
  return sh;
}

function ptoWriteAuditEvent_(event) {
  try {
    const ss = getConfiguredSpreadsheet_();
    const sh = ptoEnsureAuditLogSheet_(ss);
    const actorEmail = String((event && event.actorEmail) || Session.getActiveUser().getEmail() || '').toLowerCase().trim();
    const actorRole = String((event && event.actorRole) || ((getUserRole(actorEmail) || {}).role || '')).toUpperCase().trim();
    const occurredAtIso = String((event && event.occurredAtIso) || new Date().toISOString()).trim();
    const row = [
      String((event && event.eventId) || Utilities.getUuid()),
      occurredAtIso,
      actorEmail,
      actorRole,
      String((event && event.action) || '').trim(),
      String((event && event.targetAdjuster) || '').trim(),
      String((event && event.targetDate) || '').trim(),
      String((event && event.requestType) || '').trim(),
      String((event && event.fromStatus) || '').trim(),
      String((event && event.toStatus) || '').trim(),
      String((event && event.reason) || '').trim(),
      String((event && event.srDirector) || '').trim(),
      String((event && event.source) || '').trim(),
      JSON.stringify((event && event.context) || {})
    ];
    sh.appendRow(row);
  } catch (e) {
    Logger.log('[ptoWriteAuditEvent_] ' + (e && e.message ? e.message : e));
  }
}

function ptoAuditRowObj_(row, h) {
  const base = {
    event_id: String(row[h.event_id] || ''),
    occurred_at_iso: String(row[h.occurred_at_iso] || ''),
    actor_email: String(row[h.actor_email] || ''),
    actor_role: String(row[h.actor_role] || ''),
    action: String(row[h.action] || ''),
    target_adjuster: String(row[h.target_adjuster] || ''),
    target_date: String(row[h.target_date] || ''),
    request_type: String(row[h.request_type] || ''),
    from_status: String(row[h.from_status] || ''),
    to_status: String(row[h.to_status] || ''),
    reason: String(row[h.reason] || ''),
    sr_director: String(row[h.sr_director] || ''),
    source: String(row[h.source] || ''),
    context_json: String(row[h.context_json] || '')
  };
  return Object.assign(base, ptoAuditEnrichRow_(base));
}

function ptoBuildAuditFilter_(filters) {
  const f = filters || {};
  return {
    startDate: String(f.startDate || '').trim(),
    endDate: String(f.endDate || '').trim(),
    determinedBy: String(f.determinedBy || f.actor || '').toLowerCase().trim(),
    adjuster: String(f.adjuster || '').toLowerCase().trim(),
    action: String(f.action || '').toLowerCase().trim(),
    toStatus: String(f.toStatus || '').toLowerCase().trim(),
    source: String(f.source || '').toLowerCase().trim(),
    requestCategory: String(f.requestCategory || '').toLowerCase().trim(),
    policyBasis: String(f.policyBasis || '').toLowerCase().trim()
  };
}

function ptoAuditMatchesFilter_(rowObj, filter) {
  const f = filter || {};
  const at = String(rowObj.occurred_at_iso || '');
  if (f.startDate && at.slice(0, 10) < f.startDate) return false;
  if (f.endDate && at.slice(0, 10) > f.endDate) return false;
  if (f.determinedBy && String(rowObj.determined_by || rowObj.actor_email || '').toLowerCase().indexOf(f.determinedBy) < 0) return false;
  if (f.adjuster && String(rowObj.target_adjuster || '').toLowerCase().indexOf(f.adjuster) < 0) return false;
  if (f.action && String(rowObj.action_label || rowObj.action || '').toLowerCase() !== f.action) return false;
  if (f.toStatus && String(rowObj.to_status || '').toLowerCase() !== f.toStatus) return false;
  if (f.source && String(rowObj.source || '').toLowerCase() !== f.source) return false;
  if (f.requestCategory && String(rowObj.request_category || '').toLowerCase().indexOf(f.requestCategory) < 0) return false;
  if (f.policyBasis && String(rowObj.policy_basis || '').toLowerCase().indexOf(f.policyBasis) < 0) return false;
  return true;
}

function hrGetAuditData(filters) {
  const t0 = hrPerfNow_();
  ptoRequireRole_(['ADMIN', 'HR']);
  const f = filters || {};
  const pageSize = Math.max(1, Math.min(500, Number(f.pageSize || 100)));
  const ss = getConfiguredSpreadsheet_();
  const sh = ss.getSheetByName(ptoAuditLogSheetName_());
  if (!sh || sh.getLastRow() < 2) {
    return { ok: true, totalApprox: 0, nextCursor: '', pageSize: pageSize, rows: [] };
  }
  const lastRow = sh.getLastRow();
  const width = Math.max(sh.getLastColumn(), ptoAuditHeaders_().length);
  const rawHeaders = sh.getRange(1, 1, 1, width).getValues()[0].map(v => String(v || '').trim().toLowerCase());
  const h = ptoAuditHeaderMap_(rawHeaders);
  const filter = ptoBuildAuditFilter_(f);
  let cursor = Number(f.cursor || lastRow);
  if (!Number.isFinite(cursor) || cursor > lastRow) cursor = lastRow;
  if (cursor < 2) {
    return { ok: true, totalApprox: 0, nextCursor: '', pageSize: pageSize, rows: [] };
  }

  const rows = [];
  let scanned = 0;
  const chunkSize = 500;
  let nextCursor = '';
  while (cursor >= 2 && rows.length < pageSize) {
    const start = Math.max(2, cursor - chunkSize + 1);
    const count = cursor - start + 1;
    const block = sh.getRange(start, 1, count, width).getValues();
    scanned += block.length;
    for (let i = block.length - 1; i >= 0; i--) {
      const rowNum = start + i;
      const rowObj = ptoAuditRowObj_(block[i], h);
      if (!ptoAuditMatchesFilter_(rowObj, filter)) continue;
      rows.push(rowObj);
      if (rows.length >= pageSize) {
        nextCursor = rowNum > 2 ? String(rowNum - 1) : '';
        break;
      }
    }
    cursor = start - 1;
  }
  if (!nextCursor && cursor >= 2 && rows.length > 0) {
    nextCursor = String(cursor);
  }
  hrPerfLog_('hr.hrGetAuditData', {
    returned: rows.length,
    scanned: scanned,
    nextCursor: nextCursor,
    tookMs: hrPerfNow_() - t0
  });
  return {
    ok: true,
    totalApprox: Number(sh.getLastRow() - 1),
    nextCursor: nextCursor,
    pageSize: pageSize,
    rows: rows
  };
}

function hrExportAuditCsv(filters) {
  const t0 = hrPerfNow_();
  ptoRequireRole_(['ADMIN', 'HR']);
  const ss = getConfiguredSpreadsheet_();
  const sh = ss.getSheetByName(ptoAuditLogSheetName_());
  if (!sh || sh.getLastRow() < 2) {
    return {
      ok: true,
      fileName: 'hr-audit-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') + '.csv',
      csv: ptoAuditOutputHeaders_().join(','),
      rowCount: 0
    };
  }
  const width = Math.max(sh.getLastColumn(), ptoAuditHeaders_().length);
  const sheetHeaders = sh.getRange(1, 1, 1, width).getValues()[0].map(v => String(v || '').trim().toLowerCase());
  const h = ptoAuditHeaderMap_(sheetHeaders);
  const filter = ptoBuildAuditFilter_(filters || {});
  const headers = ptoAuditOutputHeaders_();
  const lines = [headers.join(',')];
  const chunkSize = 1000;
  let rowCount = 0;
  for (let start = 2; start <= sh.getLastRow(); start += chunkSize) {
    const count = Math.min(chunkSize, sh.getLastRow() - start + 1);
    const block = sh.getRange(start, 1, count, width).getValues();
    for (let i = 0; i < block.length; i++) {
      const rowObj = ptoAuditRowObj_(block[i], h);
      if (!ptoAuditMatchesFilter_(rowObj, filter)) continue;
      const vals = headers.map(k => {
        const raw = ptoAuditCsvSafeValue_(rowObj[k]);
        if (/[",\n]/.test(raw)) return '"' + raw.replace(/"/g, '""') + '"';
        return raw;
      });
      lines.push(vals.join(','));
      rowCount++;
    }
  }
  hrPerfLog_('hr.hrExportAuditCsv', { rowCount: rowCount, tookMs: hrPerfNow_() - t0 });
  return {
    ok: true,
    fileName: 'hr-audit-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') + '.csv',
    csv: lines.join('\n'),
    rowCount: rowCount
  };
}

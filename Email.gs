/* Email.gs - Weekly Gmail-driven org chart sync */

const ORG_REPORT_SUBJECT = 'Scheduled Report - Claims Org Chart';
const ORG_REPORT_TIMEZONE = 'America/New_York';
const ORG_REPORT_ATTACHMENT_NAME = 'Claims Org Chart.csv';
const ORG_REPORT_LOOKBACK_DAYS = 6;
const ORG_REPORT_THREAD_SCAN_LIMIT = 50;

function orgRequireAdmin_() {
  const activeEmail = String((Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '')).toLowerCase().trim();
  if (!activeEmail) throw new Error('Unauthorized.');
  const role = String((getUserRole(activeEmail).role || '')).toUpperCase();
  if (role !== 'ADMIN') throw new Error('Admin access required.');
  return { email: activeEmail, role: role };
}

function orgNorm_(value) {
  return String(value || '')
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[–—−]/g, '-')
    .replace(/\s+/g, ' ')
    .trim();
}

function orgSubjectMatches_(subject) {
  const s = orgNorm_(subject);
  const target = orgNorm_(ORG_REPORT_SUBJECT);
  if (!s || !target) return false;
  return s.indexOf(target) >= 0;
}

function orgAttachmentInfo_(att) {
  const name = String((att && att.getName && att.getName()) || '').trim();
  const nameNorm = orgNorm_(name);
  const type = String((att && att.getContentType && att.getContentType()) || '').toLowerCase().trim();
  const expectedNameNorm = orgNorm_(ORG_REPORT_ATTACHMENT_NAME);
  const isExactExpectedName = !!nameNorm && nameNorm === expectedNameNorm;
  const isCsvByName = /\.csv$/i.test(name);
  const isCsvByType = type.indexOf('text/csv') >= 0 || type.indexOf('application/csv') >= 0 || type.indexOf('application/vnd.ms-excel') >= 0;
  const isCsv = isCsvByName || isCsvByType;
  const score = (isExactExpectedName ? 1000 : 0) + (isCsv ? 100 : 0) + (isCsvByName ? 25 : 0);
  return {
    name: name,
    type: type,
    isExactExpectedName: isExactExpectedName,
    isCsv: isCsv,
    score: score
  };
}

function orgReadBlobAsCsvText_(blob) {
  const b = blob;
  if (!b) return '';
  try {
    if (typeof managerDecodeCsvBytesBestEffort_ === 'function' && typeof b.getBytes === 'function') {
      const decoded = managerDecodeCsvBytesBestEffort_(b.getBytes());
      if (decoded) return decoded;
    }
  } catch (_) {}
  let text = '';
  try { text = String(b.getDataAsString('UTF-8') || ''); } catch (_) {}
  if (!text.trim()) {
    try { text = String(b.getDataAsString() || ''); } catch (_) {}
  }
  return text;
}

function orgDayKey_(dateLike) {
  const date = dateLike instanceof Date ? dateLike : new Date(dateLike || '');
  if (!(date instanceof Date) || isNaN(date.getTime())) return '';
  return Utilities.formatDate(date, ORG_REPORT_TIMEZONE, 'yyyy-MM-dd');
}

function orgIsBetterReportCandidate_(candidate, selected) {
  if (!candidate) return false;
  if (!selected) return true;

  const candidateIsToday = !!candidate.isReferenceDay;
  const selectedIsToday = !!selected.isReferenceDay;
  if (candidateIsToday !== selectedIsToday) return candidateIsToday;

  const candidateTs = Number(candidate.messageTimestamp || 0);
  const selectedTs = Number(selected.messageTimestamp || 0);
  if (candidateTs !== selectedTs) return candidateTs > selectedTs;

  const candidateExact = !!candidate.isExactExpectedName;
  const selectedExact = !!selected.isExactExpectedName;
  if (candidateExact !== selectedExact) return candidateExact;

  const candidateScore = Number(candidate.score || 0);
  const selectedScore = Number(selected.score || 0);
  if (candidateScore !== selectedScore) return candidateScore > selectedScore;

  return false;
}

function orgSelectBestReportAttachment_(candidateMessages, referenceDate) {
  const messages = Array.isArray(candidateMessages) ? candidateMessages : [];
  const referenceDayKey = orgDayKey_(referenceDate || new Date());
  let selected = null;
  let totalAttachmentsScanned = 0;

  for (let i = 0; i < messages.length; i++) {
    const msg = messages[i];
    const msgDate = (msg && typeof msg.getDate === 'function') ? msg.getDate() : null;
    const msgTs = (msgDate instanceof Date && !isNaN(msgDate.getTime())) ? msgDate.getTime() : 0;
    const msgDayKey = orgDayKey_(msgDate);
    const isReferenceDay = !!(referenceDayKey && msgDayKey && msgDayKey === referenceDayKey);
    const atts = (msg && typeof msg.getAttachments === 'function')
      ? (msg.getAttachments({ includeInlineImages: false, includeAttachments: true }) || [])
      : [];
    totalAttachmentsScanned += atts.length;

    for (let a = 0; a < atts.length; a++) {
      const att = atts[a];
      const info = orgAttachmentInfo_(att);
      if (!info.isCsv) continue;
      const candidate = {
        msg: msg,
        blob: att,
        score: Number(info.score || 0),
        isExactExpectedName: !!info.isExactExpectedName,
        isReferenceDay: isReferenceDay,
        messageTimestamp: msgTs,
        messageDayKey: msgDayKey,
        info: info
      };
      if (orgIsBetterReportCandidate_(candidate, selected)) selected = candidate;
    }
  }

  return {
    selected: selected,
    totalAttachmentsScanned: totalAttachmentsScanned,
    referenceDayKey: referenceDayKey
  };
}

/**
 * Main sync job.
 * - Looks up latest email with subject "Scheduled Report - Claims Org Chart"
 * - Finds the newest CSV attachment
 * - Reuses existing uploadOrgChartCsv(csvText) importer
 */
function syncOrgChartFromScheduledReport() {
  orgRequireAdmin_();
  const query = `subject:"${ORG_REPORT_SUBJECT}" has:attachment newer_than:${Number(ORG_REPORT_LOOKBACK_DAYS || 30)}d`;
  const threads = GmailApp.search(query, 0, Number(ORG_REPORT_THREAD_SCAN_LIMIT || 20));
  if (!threads || threads.length === 0) {
    throw new Error('No matching scheduled org chart emails found.');
  }

  const candidateMessages = [];
  for (let t = 0; t < threads.length; t++) {
    const msgs = threads[t].getMessages();
    for (let m = 0; m < msgs.length; m++) {
      const msg = msgs[m];
      if (!orgSubjectMatches_(msg.getSubject())) continue;
      candidateMessages.push(msg);
    }
  }

  if (candidateMessages.length === 0) {
    throw new Error(`Found threads but no messages matching subject "${ORG_REPORT_SUBJECT}".`);
  }

  const selection = orgSelectBestReportAttachment_(candidateMessages, new Date());
  const selected = selection.selected;
  const totalAttachmentsScanned = Number(selection.totalAttachmentsScanned || 0);

  if (!selected || !selected.msg || !selected.blob) {
    throw new Error(`No CSV attachment found on recent scheduled report emails (messages=${candidateMessages.length}, attachmentsScanned=${totalAttachmentsScanned}).`);
  }

  const selectedMessage = selected.msg;
  const selectedCsvBlob = selected.blob;
  const csvText = orgReadBlobAsCsvText_(selectedCsvBlob);
  if (!csvText || !String(csvText).trim()) {
    throw new Error(`CSV attachment was empty: ${String(selectedCsvBlob.getName() || 'unknown file')}`);
  }

  let result;
  try {
    result = uploadOrgChartCsv(csvText);
  } catch (e) {
    const msg = e && e.message ? e.message : String(e);
    throw new Error(`Org chart CSV import failed for "${String(selectedCsvBlob.getName() || '')}" from "${String(selectedMessage.getSubject() || '')}": ${msg}`);
  }

  return {
    ok: true,
    query: query,
    subject: selectedMessage.getSubject(),
    receivedAt: Utilities.formatDate(selectedMessage.getDate(), ORG_REPORT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss z'),
    receivedDay: selected.messageDayKey || '',
    fileName: selectedCsvBlob.getName(),
    attachmentContentType: selected.info && selected.info.type ? selected.info.type : '',
    exactFileNameMatch: !!(selected.info && selected.info.isExactExpectedName),
    preferredSameDay: !!selected.isReferenceDay,
    importResult: result
  };
}

/**
 * Diagnostic helper for manual runs.
 * Returns the most recent candidate messages and CSV attachment scoring details.
 */
function previewOrgChartSyncCandidates() {
  orgRequireAdmin_();
  const query = `subject:"${ORG_REPORT_SUBJECT}" has:attachment newer_than:${Number(ORG_REPORT_LOOKBACK_DAYS || 30)}d`;
  const threads = GmailApp.search(query, 0, Number(ORG_REPORT_THREAD_SCAN_LIMIT || 20));
  const candidateMessages = [];
  const candidates = [];
  for (let t = 0; t < (threads || []).length; t++) {
    const msgs = threads[t].getMessages();
    for (let m = 0; m < msgs.length; m++) {
      const msg = msgs[m];
      if (!orgSubjectMatches_(msg.getSubject())) continue;
      candidateMessages.push(msg);
      const messageDayKey = orgDayKey_(msg.getDate());
      const row = {
        subject: String(msg.getSubject() || ''),
        receivedAt: Utilities.formatDate(msg.getDate(), ORG_REPORT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss z'),
        receivedDay: messageDayKey,
        isReferenceDay: messageDayKey === orgDayKey_(new Date()),
        attachments: []
      };
      const atts = msg.getAttachments({ includeInlineImages: false, includeAttachments: true }) || [];
      for (let a = 0; a < atts.length; a++) {
        const info = orgAttachmentInfo_(atts[a]);
        row.attachments.push({
          name: info.name,
          type: info.type,
          isCsv: info.isCsv,
          isExactExpectedName: info.isExactExpectedName,
          score: info.score
        });
      }
      candidates.push(row);
    }
  }
  const selection = orgSelectBestReportAttachment_(candidateMessages, new Date());
  const selectedMessageTs = selection && selection.selected && selection.selected.messageTimestamp
    ? Number(selection.selected.messageTimestamp)
    : 0;
  const selectedBlobName = selection && selection.selected && selection.selected.blob && selection.selected.blob.getName
    ? String(selection.selected.blob.getName() || '')
    : '';
  candidates.sort(function(a, b) {
    if (!!a.isReferenceDay !== !!b.isReferenceDay) return a.isReferenceDay ? -1 : 1;
    return String(b.receivedAt || '').localeCompare(String(a.receivedAt || ''));
  });
  for (let i = 0; i < candidates.length; i++) {
    const row = candidates[i];
    row.selected = !!(
      row.attachments.some(function(att) { return String(att.name || '') === selectedBlobName; }) &&
      String(row.receivedAt || '') === Utilities.formatDate(new Date(selectedMessageTs || 0), ORG_REPORT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss z')
    );
  }
  return {
    ok: true,
    query: query,
    subjectTarget: ORG_REPORT_SUBJECT,
    attachmentTarget: ORG_REPORT_ATTACHMENT_NAME,
    referenceDay: selection && selection.referenceDayKey ? selection.referenceDayKey : orgDayKey_(new Date()),
    messages: candidates.slice(0, 20)
  };
}

/**
 * Installs (or resets) a weekly Monday 5:30 AM America/New_York trigger.
 */
function setupWeeklyOrgChartEmailSyncTrigger() {
  orgRequireAdmin_();
  const existing = ScriptApp.getProjectTriggers();
  for (let i = 0; i < existing.length; i++) {
    const tr = existing[i];
    if (tr.getHandlerFunction() === 'syncOrgChartFromScheduledReport') {
      ScriptApp.deleteTrigger(tr);
    }
  }

  ScriptApp.newTrigger('syncOrgChartFromScheduledReport')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(5)
    .nearMinute(30)
    .inTimezone(ORG_REPORT_TIMEZONE)
    .create();

  return { ok: true, timezone: ORG_REPORT_TIMEZONE, schedule: 'Monday 5:30 AM ET' };
}

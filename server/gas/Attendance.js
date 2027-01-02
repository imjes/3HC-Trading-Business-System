/*** ============ ATTENDANCE (DEDUPED & CONSISTENT HOURS) ============ ***/

function attTz_() {
  return (typeof TZ !== 'undefined' && TZ) ? TZ : Session.getScriptTimeZone();
}
function attSs_() {
  return (typeof ss_ === 'function') ? ss_() : SpreadsheetApp.getActiveSpreadsheet();
}
function attNewId_() {
  return (typeof newId_ === 'function') ? newId_() : Utilities.getUuid();
}
function attGuard_(f) {
  if (typeof guard_ === 'function') { try { guard_(f); } catch (e) { throw e; } }
}
function attAudit_(sheet, action, id, meta) {
  if (typeof audit_ === 'function') { try { audit_(sheet, action, id, meta); } catch (e) {} }
}
function attReadAll_(sheetName) {
  if (typeof readAll_ === 'function') return readAll_(sheetName);
  const sh = attSs_().getSheetByName(sheetName);
  if (!sh) return [];
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  const headers = vals[0].map(String);
  return vals.slice(1).filter(r => r[0] !== '').map(r => {
    const o = {};
    headers.forEach((h, i) => { o[h] = r[i]; });
    return o;
  });
}
function attAppend_(sheetName, rec) {
  if (typeof appendRow_ === 'function') return appendRow_(sheetName, rec);
  const sh = attSs_().getSheetByName(sheetName);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const row = headers.map(h => (rec[h] !== undefined && rec[h] !== null) ? rec[h] : '');
  sh.appendRow(row);
  return rec;
}
function attDeleteById_(sheetName, id) {
  if (typeof deleteRowById_ === 'function') return deleteRowById_(sheetName, id);
  const sh = attSs_().getSheetByName(sheetName);
  const vals = sh.getDataRange().getValues();
  const idCol = vals[0].map(String).indexOf('ID');
  if (idCol === -1) return false;
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][idCol]) === String(id)) {
      sh.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function att_list() {
  attGuard_('attendance');
  const sh = attSs_().getSheetByName('Attendance');
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  const v = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const h = v[0].map(String);
  const idx = name => h.indexOf(name);

  const rows = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    rows.push({
      ID:         r[idx('ID')],
      EmpID:      r[idx('EmpID')],
      Date:       normalizeDateStr_(r[idx('Date')]),
      TimeIn1:    normalizeTimeStr_(r[idx('TimeIn1')]),
      TimeOut1:   normalizeTimeStr_(r[idx('TimeOut1')]),
      TimeIn2:    normalizeTimeStr_(r[idx('TimeIn2')]),
      TimeOut2:   normalizeTimeStr_(r[idx('TimeOut2')]),
      TimeIn3:    normalizeTimeStr_(r[idx('TimeIn3')]),
      TimeOut3:   normalizeTimeStr_(r[idx('TimeOut3')]),
      Hours1:     cellToHours_(r[idx('Hours1')]),
      Hours2:     cellToHours_(r[idx('Hours2')]),
      Hours3:     cellToHours_(r[idx('Hours3')]),
      TotalHours: cellToHours_(r[idx('TotalHours')]),
      Status:     r[idx('Status')] || 'Present',
      Notes:      r[idx('Notes')] || ''
    });
  }
  return (typeof filterByOwnership_ === 'function') ? filterByOwnership_(rows, 'EmpID') : rows;
}

function att_getMyList() {
  const c = getContext_();
  if (!c.empId) return [];
  const rows = attReadAll_('Attendance').filter(r => String(r.EmpID) === String(c.empId));
  return rows.sort((a, b) => String(b.Date).localeCompare(String(a.Date))).map(r => ({
    ID: r.ID, EmpID: r.EmpID,
    Date: normalizeDateStr_(r.Date),
    TimeIn1: normalizeTimeStr_(r.TimeIn1), TimeOut1: normalizeTimeStr_(r.TimeOut1),
    TimeIn2: normalizeTimeStr_(r.TimeIn2), TimeOut2: normalizeTimeStr_(r.TimeOut2),
    TimeIn3: normalizeTimeStr_(r.TimeIn3), TimeOut3: normalizeTimeStr_(r.TimeOut3),
    Hours1: cellToHours_(r.Hours1), Hours2: cellToHours_(r.Hours2),
    Hours3: cellToHours_(r.Hours3), TotalHours: cellToHours_(r.TotalHours)
  }));
}

/*** ============ ANALYTICS ENGINE ============ ***/
function att_getAnalytics(fromStr, toStr) {
  attGuard_('attendance');
  const tz = attTz_();

  const emps = attReadAll_('Employees').filter(e => String(e.Status || '').toLowerCase() !== 'inactive');
  const att = attReadAll_('Attendance');
  const suspensions = attReadAll_('SuspensionLog');
  const analytics = [];

  const dFrom = new Date(fromStr + 'T00:00:00');
  const dTo   = new Date(toStr   + 'T23:59:59');

  for (let d = new Date(dFrom); d <= dTo; d.setDate(d.getDate() + 1)) {
    const dateStr = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    const dayName = Utilities.formatDate(d, tz, 'EEE');

    emps.forEach(e => {
      const isSuspended = suspensions.some(s => {
        const sStart = normalizeDateStr_(s.StartDate);
        const sEnd = normalizeDateStr_(s.EndDate);
        return String(s.EmpID) === String(e.ID) && dateStr >= sStart && dateStr <= sEnd;
      });

      if (isSuspended) {
        analytics.push({ Date: dateStr, EmpID: e.ID, Name: e.Name, Status: 'Suspended', Hours: 0, TimeIn: '' });
        return;
      }

      const isScheduled = String(e[dayName]).toLowerCase() === 'true';
      const attRecord = att.find(a => String(a.EmpID) === String(e.ID) && String(a.Date).slice(0, 10) === dateStr);

      let hours = 0, sessions = 0, tIn1 = '', tIn2 = '';
      if (attRecord) {
        let dayMinutes = 0;
        let hasPair = false;
        [1, 2, 3].forEach(s => {
          const mins = minutesBetween_(attRecord['TimeIn' + s], attRecord['TimeOut' + s]);
          if (mins !== null) { hasPair = true; dayMinutes += mins; }
        });
        if (hasPair && dayMinutes > 0) {
          hours = Math.round((dayMinutes / 60) * 100) / 100;
        } else {
          const hSum = (Number(cellToHours_(attRecord.Hours1)) || 0) + (Number(cellToHours_(attRecord.Hours2)) || 0) + (Number(cellToHours_(attRecord.Hours3)) || 0);
          hours = hSum > 0 ? Math.round(hSum * 100) / 100 : (Number(cellToHours_(attRecord.TotalHours)) || 0);
        }
        if (attRecord.TimeIn1) { sessions++; tIn1 = normalizeTimeStr_(attRecord.TimeIn1); }
        if (attRecord.TimeIn2) { sessions++; tIn2 = normalizeTimeStr_(attRecord.TimeIn2); }
        if (attRecord.TimeIn3) sessions++;
      }

      if (attRecord && (attRecord.Status === 'Holiday' || attRecord.Status === 'Leave')) {
        analytics.push({ Date: dateStr, EmpID: e.ID, Name: e.Name, Status: attRecord.Status, Hours: hours, TimeIn: '' });
        return;
      }

      let finalStatus = 'Rest Day';
      let displayTime = '';

      if (isScheduled) {
        if (sessions === 0 && hours === 0) {
          finalStatus = 'Absent';
        } else {
          let isLate = false;
          if (tIn1 && tIn1 > '08:35') { isLate = true; displayTime = tIn1; }
          if (tIn2 && tIn2 > '13:05') { isLate = true; if (!displayTime) displayTime = tIn2; }
          const isHalfDay = (sessions === 1 && hours < 4);
          if (isLate && isHalfDay) finalStatus = 'Half Day (Late)';
          else if (isLate)         finalStatus = 'Late';
          else if (isHalfDay)      finalStatus = 'Half Day';
          else                     finalStatus = 'Present';
        }
      }

      analytics.push({ Date: dateStr, EmpID: e.ID, Name: e.Name, Status: finalStatus, Hours: hours, TimeIn: displayTime });
    });
  }
  return analytics;
}

/*** ============ DEDUPE HELPERS ============ ***/
/**
 * Finds all row indices (1-based) in Attendance matching EmpID + Date.
 */
function attFindRowsForEmpDate_(sh, v, h, empId, dateStr) {
  const empCol = h.indexOf('EmpID');
  const dateCol = h.indexOf('Date');
  const matches = [];
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][empCol]).trim() === String(empId).trim() &&
        normalizeDateStr_(v[i][dateCol]) === dateStr) {
      matches.push(i + 1);
    }
  }
  return matches;
}

/**
 * Deletes duplicate rows for the same EmpID + Date, keeping keepRowIndex (1-based).
 * Deletes from bottom to top so indices stay valid.
 */
function attCleanDuplicates_(sh, rowIndices, keepRowIndex) {
  const toDelete = rowIndices.filter(r => r !== keepRowIndex).sort((a, b) => b - a);
  toDelete.forEach(r => sh.deleteRow(r));
}

/*** ============ PUNCHING LOGIC ============ ***/
function att_getOrCreateToday_(empId) {
  return att_getOrCreateForDate_(empId, Utilities.formatDate(new Date(), attTz_(), 'yyyy-MM-dd'));
}

function att_getOrCreateForDate_(empId, dateStr) {
  const sh = attSs_().getSheetByName('Attendance');
  const v = sh.getDataRange().getValues();
  const h = v[0].map(String);
  const matches = attFindRowsForEmpDate_(sh, v, h, empId, dateStr);

  if (matches.length > 0) {
    // Keep first row, delete extras if any
    if (matches.length > 1) attCleanDuplicates_(sh, matches, matches[0]);
    return { rowIndex: matches[0], isNew: false };
  }

  attAppend_('Attendance', {
    ID: attNewId_(), EmpID: empId, Date: dateStr,
    TimeIn1: '', TimeOut1: '', Hours1: '',
    TimeIn2: '', TimeOut2: '', Hours2: '',
    TimeIn3: '', TimeOut3: '', Hours3: '',
    TotalHours: '', Status: 'Present', Notes: ''
  });

  const newV = sh.getDataRange().getValues();
  const newH = newV[0].map(String);
  const newMatches = attFindRowsForEmpDate_(sh, newV, newH, empId, dateStr);
  if (newMatches.length > 0) return { rowIndex: newMatches[0], isNew: true };
  throw new Error('Could not create attendance row for ' + empId + ' on ' + dateStr);
}

function saveBase64ToDrive_(base64Data, filename) {
  try {
    const split = base64Data.split(',');
    const contentType = split[0].match(/:(.*?);/)[1];
    const b64Data = split[1];
    const blob = Utilities.newBlob(Utilities.base64Decode(b64Data), contentType, filename);

    const folderIter = DriveApp.getFoldersByName('EMS-Selfies');
    const folder = folderIter.hasNext() ? folderIter.next() : DriveApp.createFolder('EMS-Selfies');
    const file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    return file.getUrl();
  } catch (e) {
    console.error('Drive upload failed: ' + e.message);
    return 'Upload failed';
  }
}

function att_punch(empId, type, selfieBase64) {
  attGuard_('attendance');
  if (!selfieBase64) throw new Error('Live selfie is required.');

  const props = PropertiesService.getUserProperties();
  const lastKey = 'lastPunch_' + empId;
  const last = Number(props.getProperty(lastKey) || 0);
  if (Date.now() - last < 30000) throw new Error('Please wait 30 seconds between punches.');

  const tz = attTz_();
  const sh = attSs_().getSheetByName('Attendance');
  const { rowIndex } = att_getOrCreateToday_(empId);
  const v = sh.getDataRange().getValues();
  const h = v[0].map(String);
  const row = v[rowIndex - 1];

  const now = new Date();
  const timeStr = Utilities.formatDate(now, tz, 'HH:mm');

  let openSlot = 0;
  for (let s = 1; s <= 3; s++) {
    const inCol  = h.indexOf('TimeIn' + s);
    const outCol = h.indexOf('TimeOut' + s);
    if (row[inCol] && !row[outCol]) { openSlot = s; break; }
  }

  let slot = 0;
  if (type === 'in') {
    if (openSlot > 0) throw new Error('You must Time Out of Session ' + openSlot + ' first.');
    for (let s = 1; s <= 3; s++) {
      if (!row[h.indexOf('TimeIn' + s)]) { slot = s; break; }
    }
    if (!slot) throw new Error('Maximum 3 sessions per day.');
  } else if (type === 'out') {
    if (!openSlot) throw new Error('No open session to time out from.');
    slot = openSlot;
  }

  let hoursDecimal = null;
  if (type === 'out') {
    const timeInClean = normalizeTimeStr_(row[h.indexOf('TimeIn' + slot)]);
    hoursDecimal = hoursBetween_(timeInClean, timeStr);
  }

  const filename = `Selfie_${empId}_${Utilities.formatDate(now, tz, 'yyyyMMdd_HHmmss')}.jpg`;
  const driveUrl = saveBase64ToDrive_(selfieBase64, filename);

  const imgCol = h.indexOf('Selfie' + (type === 'in' ? 'In' : 'Out') + slot);
  if (imgCol !== -1) sh.getRange(rowIndex, imgCol + 1).setValue(driveUrl);

  const timeCol = h.indexOf((type === 'in' ? 'TimeIn' : 'TimeOut') + slot);
  const timeCell = sh.getRange(rowIndex, timeCol + 1);
  timeCell.setNumberFormat('@STRING@');
  timeCell.setValue(timeStr);

  if (type === 'out' && hoursDecimal !== null && hoursDecimal > 0) {
    const hourCell = sh.getRange(rowIndex, h.indexOf('Hours' + slot) + 1);
    hourCell.setNumberFormat('0.00');
    hourCell.setValue(hoursDecimal);
  }

  const updated = sh.getRange(rowIndex, 1, 1, h.length).getValues()[0];
  let totalMinutes = 0;
  let hasPair = false;
  [1, 2, 3].forEach(s => {
    const mins = minutesBetween_(updated[h.indexOf('TimeIn' + s)], updated[h.indexOf('TimeOut' + s)]);
    if (mins !== null) { hasPair = true; totalMinutes += mins; }
  });
  let totalHours = hasPair && totalMinutes > 0 ? Math.round((totalMinutes / 60) * 100) / 100 : 0;
  if (totalHours === 0) {
    ['Hours1','Hours2','Hours3'].forEach(name => {
      const n = Number(updated[h.indexOf(name)]);
      if (isFinite(n) && n > 0) totalHours += n;
    });
    totalHours = Math.round(totalHours * 100) / 100;
  }

  const totalCell = sh.getRange(rowIndex, h.indexOf('TotalHours') + 1);
  totalCell.setNumberFormat('0.00');
  totalCell.setValue(totalHours > 0 ? totalHours : '');

  props.setProperty(lastKey, String(Date.now()));
  attAudit_('Attendance', type === 'in' ? 'timeIn' + slot : 'timeOut' + slot,
    updated[h.indexOf('ID')], { empId, time: timeStr, hours: hoursDecimal });

  return { ok: true, slot, time: timeStr, hours: hoursDecimal, totalHours };
}

function att_timeIn(empId, selfieBase64)  { return att_punch(empId, 'in',  selfieBase64); }
function att_timeOut(empId, selfieBase64) { return att_punch(empId, 'out', selfieBase64); }

function att_punchOffline_(empId, mode, timeStr, dateStr, selfieBase64, uuid) {
  const sh = attSs_().getSheetByName('Attendance');
  const { rowIndex } = att_getOrCreateForDate_(empId, dateStr);
  const v = sh.getDataRange().getValues();
  const h = v[0].map(String);
  const row = v[rowIndex - 1];

  let openSlot = 0;
  for (let s = 1; s <= 3; s++) {
    const inCol  = h.indexOf('TimeIn' + s);
    const outCol = h.indexOf('TimeOut' + s);
    if (row[inCol] && !row[outCol]) { openSlot = s; break; }
  }

  let slot = 0;
  if (mode === 'in') {
    if (openSlot > 0) throw new Error('Session ' + openSlot + ' is still open');
    for (let s = 1; s <= 3; s++) {
      if (!row[h.indexOf('TimeIn' + s)]) { slot = s; break; }
    }
    if (!slot) throw new Error('Max 3 sessions reached');
  } else if (mode === 'out') {
    if (!openSlot) throw new Error('No open session to time out from');
    slot = openSlot;
  }

  let hoursDecimal = null;
  if (mode === 'out') {
    const timeInClean = normalizeTimeStr_(row[h.indexOf('TimeIn' + slot)]);
    hoursDecimal = hoursBetween_(timeInClean, timeStr);
  }

  const filename = `Selfie_${empId}_${dateStr.replace(/-/g,'')}_${timeStr.replace(':','')}_${uuid.slice(0,6)}.jpg`;
  const driveUrl = saveBase64ToDrive_(selfieBase64, filename);

  const imgCol = h.indexOf('Selfie' + (mode === 'in' ? 'In' : 'Out') + slot);
  if (imgCol !== -1) sh.getRange(rowIndex, imgCol + 1).setValue(driveUrl);

  const timeCol = h.indexOf((mode === 'in' ? 'TimeIn' : 'TimeOut') + slot);
  const timeCell = sh.getRange(rowIndex, timeCol + 1);
  timeCell.setNumberFormat('@STRING@');
  timeCell.setValue(timeStr);

  if (mode === 'out' && hoursDecimal !== null && hoursDecimal > 0) {
    const hourCell = sh.getRange(rowIndex, h.indexOf('Hours' + slot) + 1);
    hourCell.setNumberFormat('0.00');
    hourCell.setValue(hoursDecimal);
  }

  const updated = sh.getRange(rowIndex, 1, 1, h.length).getValues()[0];
  let totalMinutes = 0;
  let hasPair = false;
  [1, 2, 3].forEach(s => {
    const mins = minutesBetween_(updated[h.indexOf('TimeIn' + s)], updated[h.indexOf('TimeOut' + s)]);
    if (mins !== null) { hasPair = true; totalMinutes += mins; }
  });
  let totalHours = hasPair && totalMinutes > 0 ? Math.round((totalMinutes / 60) * 100) / 100 : 0;
  if (totalHours === 0) {
    ['Hours1','Hours2','Hours3'].forEach(name => {
      const n = Number(updated[h.indexOf(name)]);
      if (isFinite(n) && n > 0) totalHours += n;
    });
    totalHours = Math.round(totalHours * 100) / 100;
  }

  const totalCell = sh.getRange(rowIndex, h.indexOf('TotalHours') + 1);
  totalCell.setNumberFormat('0.00');
  totalCell.setValue(totalHours > 0 ? totalHours : '');

  return { ok: true };
}

function normalizeDateStr_(val) {
  if (!val) return '';
  const tz = attTz_();
  if (val instanceof Date) return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const d = new Date(s);
  if (!isNaN(d.getTime())) return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  return s;
}

function normalizeTimeStr_(val) {
  if (!val) return '';
  const tz = attTz_();
  if (val instanceof Date) return Utilities.formatDate(val, tz, 'HH:mm');
  const s = String(val);
  const m = s.match(/(\d{1,2}):(\d{2})/);
  if (m) return String(m[1]).padStart(2,'0') + ':' + m[2];
  return s;
}

function minutesBetween_(timeIn, timeOut) {
  if (!timeIn || !timeOut) return null;
  const sIn  = normalizeTimeStr_(timeIn);
  const sOut = normalizeTimeStr_(timeOut);
  const mIn  = String(sIn).match(/(\d{1,2}):(\d{2})/);
  const mOut = String(sOut).match(/(\d{1,2}):(\d{2})/);
  if (!mIn || !mOut) return null;
  const inH = Number(mIn[1]), inM = Number(mIn[2]);
  const outH = Number(mOut[1]), outM = Number(mOut[2]);
  if (inH < 0 || inH > 23 || inM < 0 || inM > 59 || outH < 0 || outH > 23 || outM < 0 || outM > 59) return null;
  let diff = (outH * 60 + outM) - (inH * 60 + inM);
  if (diff < 0) diff += 1440;
  return diff > 0 ? diff : 0;
}

function hoursBetween_(timeIn, timeOut) {
  const mins = minutesBetween_(timeIn, timeOut);
  if (mins === null) return null;
  return Math.round((mins / 60) * 100) / 100;
}

function cellToHours_(val) {
  if (val === '' || val === null || val === undefined) return '';
  if (val instanceof Date) {
    const timeStr = Utilities.formatDate(val, attTz_(), 'HH:mm');
    const [h, m] = timeStr.split(':').map(Number);
    return Number((h + m / 60).toFixed(4));
  }
  const n = Number(val);
  if (!isFinite(n) || n <= 0) return '';
  // Stored cells are decimal hours (e.g. 0.50 = 30 min), never spreadsheet day fractions
  return Number(n.toFixed(4));
}

function att_myStatus() {
  const c = getContext_();
  if (!c.empId) return { open: false, sessions: [], openSlot: null };

  const sh = attSs_().getSheetByName('Attendance');
  const v = sh.getDataRange().getValues();
  const h = v[0].map(String);
  const empCol  = h.indexOf('EmpID');
  const dateCol = h.indexOf('Date');
  const today = Utilities.formatDate(new Date(), attTz_(), 'yyyy-MM-dd');

  const sessions = [];
  let openSlot = null;

  for (let i = v.length - 1; i >= 1; i--) {
    if (String(v[i][empCol]) === String(c.empId) && normalizeDateStr_(v[i][dateCol]) === today) {
      for (let s = 1; s <= 3; s++) {
        const inTime  = normalizeTimeStr_(v[i][h.indexOf('TimeIn' + s)]);
        const outTime = normalizeTimeStr_(v[i][h.indexOf('TimeOut' + s)]);
        if (inTime || outTime) {
          const hoursVal = cellToHours_(v[i][h.indexOf('Hours' + s)]);
          sessions.push({
            slot: s, timeIn: inTime, timeOut: outTime,
            hours: hoursVal === '' ? '' : Number(hoursVal).toFixed(2)
          });
          if (inTime && !outTime) openSlot = s;
        }
      }
      return { open: openSlot !== null, sessions, openSlot };
    }
  }
  return { open: false, sessions: [], openSlot: null };
}

function att_adminSave(payload) {
  const c = getContext_();
  if (c.role !== 'admin') throw new Error('Only admin can edit attendance manually');

  const { ID, EmpID, Date: dateStr, TimeIn1, TimeOut1, TimeIn2, TimeOut2, TimeIn3, TimeOut3, Status, Notes } = payload;
  if (!EmpID) throw new Error('Employee required');
  if (!dateStr) throw new Error('Date required');

  const sh = attSs_().getSheetByName('Attendance');
  const v = sh.getDataRange().getValues();
  const h = v[0].map(String);

  const cleanTime = t => {
    if (!t) return '';
    const s = String(t).trim();
    const m = s.match(/^(\d{1,2}):(\d{2})/);
    if (!m) return '';
    return String(m[1]).padStart(2,'0') + ':' + m[2];
  };

  const t1i = cleanTime(TimeIn1), t1o = cleanTime(TimeOut1);
  const t2i = cleanTime(TimeIn2), t2o = cleanTime(TimeOut2);
  const t3i = cleanTime(TimeIn3), t3o = cleanTime(TimeOut3);

  const m1 = minutesBetween_(t1i, t1o);
  const m2 = minutesBetween_(t2i, t2o);
  const m3 = minutesBetween_(t3i, t3o);
  const h1 = m1 === null ? null : Math.round((m1 / 60) * 100) / 100;
  const h2 = m2 === null ? null : Math.round((m2 / 60) * 100) / 100;
  const h3 = m3 === null ? null : Math.round((m3 / 60) * 100) / 100;
  const total = Math.round((((m1 || 0) + (m2 || 0) + (m3 || 0)) / 60) * 100) / 100;

  let rowIndex = -1;
  if (ID) {
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][h.indexOf('ID')]) === String(ID)) { rowIndex = i + 1; break; }
    }
  }
  if (rowIndex === -1) {
    const matches = attFindRowsForEmpDate_(sh, v, h, EmpID, dateStr);
    if (matches.length > 0) {
      rowIndex = matches[0];
      if (matches.length > 1) attCleanDuplicates_(sh, matches, rowIndex);
    }
  }

  const patch = {
    EmpID, Date: dateStr,
    TimeIn1: t1i, TimeOut1: t1o, Hours1: h1 === null ? '' : h1,
    TimeIn2: t2i, TimeOut2: t2o, Hours2: h2 === null ? '' : h2,
    TimeIn3: t3i, TimeOut3: t3o, Hours3: h3 === null ? '' : h3,
    TotalHours: total > 0 ? total : '',
    Status: Status || 'Present',
    Notes: Notes || ''
  };

  if (rowIndex === -1) {
    const newRow = Object.assign({ ID: attNewId_() }, patch);
    attAppend_('Attendance', newRow);

    const newV = sh.getDataRange().getValues();
    const newIdx = newV.length;
    ['Date','TimeIn1','TimeOut1','TimeIn2','TimeOut2','TimeIn3','TimeOut3'].forEach(name => {
      const col = h.indexOf(name);
      if (col !== -1) sh.getRange(newIdx, col + 1).setNumberFormat('@STRING@');
    });
    ['Hours1','Hours2','Hours3','TotalHours'].forEach(name => {
      const col = h.indexOf(name);
      if (col !== -1) sh.getRange(newIdx, col + 1).setNumberFormat('0.00');
    });

    attAudit_('Attendance', 'adminCreate', newRow.ID, { empId: EmpID, date: dateStr });
    return { ok: true, created: true, id: newRow.ID };
  } else {
    const newValues = h.map((key, idx) => (key in patch ? patch[key] : v[rowIndex - 1][idx]));
    sh.getRange(rowIndex, 1, 1, h.length).setValues([newValues]);

    ['Date','TimeIn1','TimeOut1','TimeIn2','TimeOut2','TimeIn3','TimeOut3'].forEach(name => {
      const col = h.indexOf(name);
      if (col !== -1) sh.getRange(rowIndex, col + 1).setNumberFormat('@STRING@');
    });
    ['Hours1','Hours2','Hours3','TotalHours'].forEach(name => {
      const col = h.indexOf(name);
      if (col !== -1) sh.getRange(rowIndex, col + 1).setNumberFormat('0.00');
    });

    attAudit_('Attendance', 'adminUpdate', ID || v[rowIndex - 1][h.indexOf('ID')], { empId: EmpID, date: dateStr });
    return { ok: true, updated: true };
  }
}

function att_delete(id) {
  const c = getContext_();
  if (c.role !== 'admin') throw new Error('Only admin can delete attendance');
  attAudit_('Attendance', 'adminDelete', id, {});
  return attDeleteById_('Attendance', id);
}

function att_bulkSaveMonth(empId, startDateStr, rowsArray) {
  const c = getContext_();
  if (c.role !== 'admin') throw new Error('Only admin can bulk import attendance');
  if (!empId || !startDateStr || !Array.isArray(rowsArray)) throw new Error('Invalid bulk payload');

  const sh = attSs_().getSheetByName('Attendance');
  const v = sh.getDataRange().getValues();
  const h = v[0].map(String);

  // Group all existing rows for this employee by date
  const existingByDate = {};
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (String(r[h.indexOf('EmpID')]).trim() === String(empId).trim()) {
      const d = normalizeDateStr_(r[h.indexOf('Date')]);
      if (!existingByDate[d]) existingByDate[d] = [];
      existingByDate[d].push(i + 1);
    }
  }

  const start = new Date(startDateStr + 'T12:00:00');
  const cleanTime = t => {
    if (!t) return '';
    const s = String(t).trim();
    const m = s.match(/(\d{1,2}):(\d{2})/);
    if (!m) return '';
    return String(m[1]).padStart(2,'0') + ':' + m[2];
  };

  let count = 0;

  rowsArray.forEach((cols, idx) => {
    const d = new Date(start);
    d.setDate(d.getDate() + idx);
    const dateStr = Utilities.formatDate(d, attTz_(), 'yyyy-MM-dd');

    const t1i = cleanTime(cols[0] || ''), t1o = cleanTime(cols[1] || '');
    const t2i = cleanTime(cols[2] || ''), t2o = cleanTime(cols[3] || '');
    const t3i = cleanTime(cols[4] || ''), t3o = cleanTime(cols[5] || '');

    const m1 = minutesBetween_(t1i, t1o);
    const m2 = minutesBetween_(t2i, t2o);
    const m3 = minutesBetween_(t3i, t3o);
    const h1 = m1 === null ? null : Math.round((m1 / 60) * 100) / 100;
    const h2 = m2 === null ? null : Math.round((m2 / 60) * 100) / 100;
    const h3 = m3 === null ? null : Math.round((m3 / 60) * 100) / 100;
    const total = Math.round((((m1 || 0) + (m2 || 0) + (m3 || 0)) / 60) * 100) / 100;

    const patch = {
      EmpID: empId, Date: dateStr,
      TimeIn1: t1i, TimeOut1: t1o, Hours1: h1 === null ? '' : h1,
      TimeIn2: t2i, TimeOut2: t2o, Hours2: h2 === null ? '' : h2,
      TimeIn3: t3i, TimeOut3: t3o, Hours3: h3 === null ? '' : h3,
      TotalHours: total > 0 ? total : '',
      Status: total > 0 ? 'Present' : 'Absent',
      Notes: ''
    };

    const rowNums = existingByDate[dateStr] || [];
    if (rowNums.length > 0) {
      const keepRow = rowNums[0];
      if (rowNums.length > 1) attCleanDuplicates_(sh, rowNums, keepRow);

      // Re-read current row to merge
      const curRow = sh.getRange(keepRow, 1, 1, h.length).getValues()[0];
      const merged = h.map((key, i2) => (key in patch ? patch[key] : curRow[i2]));
      sh.getRange(keepRow, 1, 1, h.length).setValues([merged]);
    } else {
      const newRow = Object.assign({ ID: attNewId_() }, patch);
      attAppend_('Attendance', newRow);
    }
    count++;
  });

  attAudit_('Attendance', 'bulkImport', empId, { startDate: startDateStr, count });
  return { ok: true, count };
}

function getSuspensionLogs() {
  attGuard_('attendance');
  const logs = attReadAll_('SuspensionLog');
  return logs.map(l => ({
    EmpID: String(l.EmpID),
    StartDate: normalizeDateStr_(l.StartDate),
    EndDate: normalizeDateStr_(l.EndDate),
    Reason: String(l.Reason || '')
  }));
}
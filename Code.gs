/*** ============ CONFIG ============ ***/
const SHEET_ID = '1xyfPxvqSLwdV-EcXNCS64H0LMgDT39I4RM_yrekdXOg';
const TZ = Session.getScriptTimeZone();

/*** ============ SCHEMA ============ ***/
const SCHEMA = {
  Employees:     ['ID','EmpNo','Name','Position','Department','Rate','RateType','HireDate','Status','Email','Phone','Mon','Tue','Wed','Thu','Fri','Sat','Sun', 'PayrollMode'],
  SuspensionLog: ['ID','EmpID','StartDate','EndDate','Reason','Status'],
  Attendance:    ['ID','EmpID','Date','TimeIn1','TimeOut1','Hours1','TimeIn2','TimeOut2','Hours2','TimeIn3','TimeOut3','Hours3','TotalHours','Status','Notes','SelfieIn1','SelfieOut1','SelfieIn2','SelfieOut2','SelfieIn3','SelfieOut3'],
  LeaveRequests: ['ID','EmpID','Type','StartDate','EndDate','Days','Reason','Status','ApprovedBy','ApprovedAt'],
  Loans:         ['ID','EmpID','Type','Amount','Balance','Installment','StartDate','Status','Notes'],
  Payroll:       ['ID','EmpID','PeriodStart','PeriodEnd','Hours','GrossPay','Deductions','LoanDeduct','NetPay','Status','GeneratedAt','PayslipUrl'],
  Products:      ['ID','SKU','Name','Cost','BasePricePct','BasePrice','Status'],
  Sales:         ['ID','Date','Type','ItemsJSON','Total','Discount','Customer','Contact','Address','Payment','Notes','Status','Salesperson'],
  Expenses:      ['ID','Date','Type','Category','Description','Amount','PaidTo','FundAmount','BankTransferred','ReporterName','Notes'],
  Announcements: ['ID','Title','Body','Author','PostedAt','Pinned','MediaURL'],
  ForumThreads:  ['ID','Title','Body','Author','PostedAt','Pinned','MediaURL'],
  ForumPosts:    ['ID','ThreadID','Body','Author','PostedAt'],
  Users:         ['Email','Role','EmpID','Name','Password'],
  AuditLog:      ['ID','When','Email','Name','Role','Module','Action','RecordID','Details']
};

/*** ============ HELPERS ============ ***/
function ss_() { return SpreadsheetApp.openById(SHEET_ID); }
function newId_() { return Utilities.getUuid().slice(0,8); }

function readAll_(sheetName) {
  const sh = ss_().getSheetByName(sheetName);
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];
  
  const v = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const [h, ...rows] = v;
  
  return rows.map(r => {
    const obj = {};
    for (let i = 0; i < h.length; i++) {
      const val = r[i];
      // Safely format Dates to local YYYY-MM-DD string so the frontend doesn't shift timezones
      if (val instanceof Date) {
        obj[h[i]] = Utilities.formatDate(val, TZ, 'yyyy-MM-dd');
      } else {
        obj[h[i]] = val;
      }
    }
    return obj;
  });
}

// PUBLIC WRAPPER: Safely gets suspension logs for the frontend
function getSuspensionLogs() {
  return readAll_('SuspensionLog');
}

function appendRow_(sheetName, obj) {
  const sh = ss_().getSheetByName(sheetName);
  if (!sh) throw new Error('Sheet not found: ' + sheetName);
  
  const lastCol = sh.getLastColumn();
  if (lastCol === 0) throw new Error('No headers found in sheet: ' + sheetName);
  
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const row = headers.map(h => obj[h] !== undefined ? obj[h] : '');
  
  sh.appendRow(row);
  return obj;
}

function updateRowById_(sheetName, id, patch) {
  const sh = ss_().getSheetByName(sheetName);
  if (!sh) return false;
  const v = sh.getDataRange().getValues();
  const h = v[0];
  const idCol = h.indexOf('ID');
  
  if (idCol === -1) throw new Error('No ID column in ' + sheetName);
  
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][idCol]) === String(id)) {
      const newValues = h.map((key, idx) => key in patch ? patch[key] : v[i][idx]);
      sh.getRange(i + 1, 1, 1, h.length).setValues([newValues]);
      return true;
    }
  }
  return false;
}

function deleteRowById_(sheetName, id) {
  const sh = ss_().getSheetByName(sheetName);
  if (!sh) return false;
  const v = sh.getDataRange().getValues();
  const h = v[0];
  const idCol = h.indexOf('ID');
  
  if (idCol === -1) throw new Error('No ID column in ' + sheetName);

  for (let i = v.length - 1; i >= 1; i--) {
    if (String(v[i][idCol]) === String(id)) {
      sh.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Not found' };
}

/*** ============ ROUTER ============ ***/
function doGet(e) {
  const p = (e && e.parameter) || {};
  storeRequestParams_(p);
  
  if (p.manifest === '1') return serveManifest_();
  if (p.sw === '1')       return serveServiceWorker_();
  if (p.offline === '1')  return serveOffline_();
  if (p.icon)             return serveIcon_(Number(p.icon) || 192);
  
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('EMS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function include(file) { 
  return HtmlService.createHtmlOutputFromFile(file).getContent(); 
}

function getModuleHtml(id) {
  guard_(id);
  const map = {
    dashboard:'DashboardUI', employees:'EmployeesUI', attendance:'AttendanceUI',
    leave:'LeaveUI', loans:'LoansUI', payroll:'PayrollUI', products:'ProductsUI',
    sales:'SalesUI', expenses:'ExpensesUI', announce:'AnnounceUI', forum:'ForumUI',
    users:'UsersUI', myinfo:'MyInfoUI', reports:'ReportsUI', audit:'AuditUI'
  };
  return HtmlService.createHtmlOutputFromFile(map[id] || 'DashboardUI').getContent();
}

/*** ============ USER CONTEXT ============ ***/
function getMyContext() {
  const c = getContext_();
  return {
    email: c.email, 
    role: c.role, 
    name: c.name, 
    empId: c.empId,
    permissions: ROLE_PERMISSIONS[c.role] || []
  };
}

function getMyProfileData() {
  const c = getContext_();
  let empData = null;
  if (c.empId) empData = readAll_('Employees').find(e => String(e.ID) === String(c.empId));
  if (!empData && c.email && c.email !== 'unknown') {
    empData = readAll_('Employees').find(e => String(e.Email).toLowerCase().trim() === c.email);
    if (empData) c.empId = empData.ID;
  }
  return { context: c, employee: empData };
}

/*** ============ NOTIFICATION BADGES ============ ***/
function getBadgeCounts() {
  const c = getContext_();
  if (!c.email || c.email === 'unknown') return { announce: 0, forum: 0, leave: 0 };
  const cache = CacheService.getScriptCache();
  const key = 'lastSeen_' + c.email;
  const raw = cache.get(key);
  const lastSeen = raw ? JSON.parse(raw) : { announce: 0, forum: 0, leave: 0 };

  const announceCutoff = lastSeen.announce || 0;
  const announceCount = readAll_('Announcements').filter(a => new Date(a.PostedAt).getTime() > announceCutoff).length;

  const forumCutoff = lastSeen.forum || 0;
  const forumCount = readAll_('ForumThreads').filter(t => new Date(t.PostedAt).getTime() > forumCutoff).length;

  let leaveCount = 0;
  const leaveCutoff = lastSeen.leave || 0;
  if (['admin','hr'].includes(c.role)) {
    leaveCount = readAll_('LeaveRequests').filter(l => {
      if (l.Status !== 'Pending') return false;
      return new Date(l.StartDate || 0).getTime() > leaveCutoff;
    }).length;
  } else if (c.empId) {
    leaveCount = readAll_('LeaveRequests').filter(l => {
      if (String(l.EmpID) !== String(c.empId)) return false;
      if (l.Status !== 'Approved' && l.Status !== 'Rejected') return false;
      return new Date(l.ApprovedAt || 0).getTime() > leaveCutoff;
    }).length;
  }
  return { announce: announceCount, forum: forumCount, leave: leaveCount };
}

function markModuleSeen(moduleId) {
  const c = getContext_();
  if (!c.email || c.email === 'unknown') return { ok: false };
  const cache = CacheService.getScriptCache();
  const key = 'lastSeen_' + c.email;
  const raw = cache.get(key);
  const lastSeen = raw ? JSON.parse(raw) : { announce: 0, forum: 0, leave: 0 };
  const now = Date.now();
  
  if (moduleId === 'announce') lastSeen.announce = now;
  if (moduleId === 'forum')    lastSeen.forum    = now;
  if (moduleId === 'leave')    lastSeen.leave    = now;
  
  cache.put(key, JSON.stringify(lastSeen), 86400 * 30);
  return { ok: true };
}

/*** ============ OFFLINE BATCH PUNCH ============ ***/

function att_punchBatch(entries) {
  guard_('attendance');
  const c = getContext_();
  if (!c.empId) return { synced: [], failed: (entries || []).map(e => ({ uuid: e.uuid, error: 'Not linked to employee' })) };
  if (!Array.isArray(entries) || !entries.length) return { synced: [], failed: [] };

  const synced = [];
  const failed = [];
  const cache = CacheService.getScriptCache();

  entries.forEach(entry => {
    try {
      const dupKey = 'punch_' + entry.uuid;
      if (cache.get(dupKey)) { synced.push(entry.uuid); return; }

      if (!entry.selfie) throw new Error('Missing selfie');
      if (!entry.mode || !['in','out'].includes(entry.mode)) throw new Error('Invalid mode');
      if (!entry.timeStr || !entry.dateStr) throw new Error('Missing date/time');

      att_punchOffline_(c.empId, entry.mode, entry.timeStr, entry.dateStr, entry.selfie, entry.uuid);
      cache.put(dupKey, '1', 86400 * 30);
      synced.push(entry.uuid);
    } catch (err) {
      failed.push({ uuid: entry.uuid, error: err.message });
    }
  });

  audit_('Attendance', 'offlineSync', c.empId, { synced: synced.length, failed: failed.length });
  return { synced, failed };
}

/*** ============ PERFORMANCE SCORE (STUBBED OUT) ============ ***/
// Since Logistics was removed, this function would fail. 
// We return a blank/neutral object to prevent the MyInfo page from breaking.
function getMyPerformanceScore(startDateStr, endDateStr) {
  return { currentScore: "0.00", rating: "N/A", color: "var(--text-tertiary)", bg: "var(--surface-2)", trends: [] };
}
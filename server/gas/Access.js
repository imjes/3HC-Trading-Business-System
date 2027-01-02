/*** ============ ACCESS CONTROL (v2 — secure) ============ ***/

const ROLE_PERMISSIONS = {
  admin:    ['dashboard','myinfo','employees','attendance','leave','loans','payroll','products','sales','expenses','announce','forum','reports','users','audit'],
  hr:       ['dashboard','myinfo','employees','attendance','leave','loans','payroll','announce','forum','reports'],
  finance:  ['dashboard','myinfo','loans','payroll','products','sales','expenses','announce','forum','reports'],
  employee: ['myinfo','attendance','leave','loans','announce','forum','payroll'],
  guest:    []
};

let __ctx = null;

/*** Salted scrypt hash (with SHA-256 fallback) ***/
function hashPass_(p) {
  if (typeof __hashPassword === 'function') {
    return __hashPassword(String(p));
  }
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(p) + '::ems-salt-v1'
  );
  return digest.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function verifyPass_(plain, stored) {
  if (typeof __verifyPassword === 'function') {
    return __verifyPassword(String(plain), String(stored));
  }
  const isHash = /^[a-f0-9]{64}$/.test(stored);
  return isHash ? (hashPass_(plain) === stored) : (plain === stored);
}

/*** Session-based identity (no URL impersonation) ***/
function getContext_() {
  if (__ctx) return __ctx;

  let email = '';
  try {
    email = (Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  } catch (e) {}

  if (!email) {
    __ctx = { email: 'unknown', role: 'guest', empId: '', name: 'Guest' };
    return __ctx;
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'user_' + email;
  const cached = cache.get(cacheKey);
  let user = null;
  if (cached) { try { user = JSON.parse(cached); } catch (e) {} }

  if (!user) {
    const sh = ss_().getSheetByName('Users');
    if (sh) {
      const lastRow = sh.getLastRow();
      if (lastRow >= 2) {
        const v = sh.getRange(1, 1, lastRow, sh.getLastColumn()).getValues();
        const h = v[0].map(x => String(x).toLowerCase().trim());
        const emailCol = h.indexOf('email');
        const roleCol  = h.indexOf('role');
        const empCol   = h.indexOf('empid');
        const nameCol  = h.indexOf('name');

        for (let i = 1; i < v.length; i++) {
          if (String(v[i][emailCol] || '').toLowerCase().trim() === email) {
            user = {
              email: email,
              role:  String(v[i][roleCol] || 'guest').toLowerCase().trim(),
              empId: String(v[i][empCol]  || ''),
              name:  String(v[i][nameCol] || email)
            };
            try { cache.put(cacheKey, JSON.stringify(user), 300); } catch (e) {}
            break;
          }
        }
      }
    }
  }

  if (!user) user = { email: email, role: 'guest', empId: '', name: email };
  __ctx = user;
  return __ctx;
}

/*** Passes permissions to Index.html so the sidebar renders ***/
function getMyContext() {
  const c = getContext_();
  return {
    email: c.email,
    role: c.role,
    empId: c.empId,
    name: c.name,
    permissions: ROLE_PERMISSIONS[c.role] || []
  };
}

/*** Login — supports hashed and legacy plaintext passwords ***/
function loginUser(email, password) {
  if (!email || !password) return { ok: false, error: 'Email and password are required.' };
  email    = String(email).toLowerCase().trim();
  password = String(password).trim();

  const sh = ss_().getSheetByName('Users');
  if (!sh) return { ok: false, error: 'Users tab not found.' };

  const v = sh.getDataRange().getValues();
  if (v.length < 2) return { ok: false, error: 'No users registered.' };

  const h = v[0].map(x => String(x).toLowerCase().trim());
  const emailCol = h.indexOf('email');
  const passCol  = h.indexOf('password');

  for (let i = 1; i < v.length; i++) {
    if (String(v[i][emailCol] || '').toLowerCase().trim() === email) {
      const stored = passCol !== -1 ? String(v[i][passCol] || '').trim() : '';
      if (!stored) return { ok: false, error: 'Account has no password set. Contact admin.' };

      const isStrongHash = String(stored).startsWith('scrypt:');
      const matches = verifyPass_(password, stored);

      if (!matches) return { ok: false, error: 'Incorrect password.' };

      // Auto-upgrade legacy or plaintext password on successful login
      if (!isStrongHash && passCol !== -1) {
        sh.getRange(i + 1, passCol + 1).setValue(hashPass_(password));
      }
      return { ok: true };
    }
  }
  return { ok: false, error: 'Email address not found.' };
}

/*** No-op stubs kept for backward compat ***/
function setMyEmail(email) { return { ok: true }; }
function logoutUser()       { return { ok: true }; }

/*** Employee map cache ***/
function getEmployeesMap_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('employees_map');
  if (cached) { try { return JSON.parse(cached); } catch (e) {} }
  const emps = readAll_('Employees');
  const map = {};
  emps.forEach(e => { map[String(e.ID)] = { ID: e.ID, Name: e.Name, EmpNo: e.EmpNo }; });
  try { cache.put('employees_map', JSON.stringify(map), 300); } catch (e) {}
  return map;
}

function clearUserCache_() {
  try { CacheService.getScriptCache().remove('employees_map'); } catch (e) {}
}

/*** Permission guard ***/
function guard_(moduleId) {
  const c = getContext_();
  const perms = ROLE_PERMISSIONS[c.role] || [];
  if (moduleId && !perms.includes(moduleId)) {
    throw new Error('Access denied (' + c.role + ' cannot use ' + moduleId + ')');
  }
}

function isAdmin_()    { return getContext_().role === 'admin'; }
function isHR_()       { return ['admin','hr'].includes(getContext_().role); }
function isFinance_()  { return ['admin','finance'].includes(getContext_().role); }
function myEmpId_()    { return getContext_().empId; }

function filterByOwnership_(rows, empIdField) {
  const c = getContext_();
  if (c.role === 'employee') {
    if (!c.empId) return [];
    return rows.filter(r => String(r[empIdField]) === String(c.empId));
  }
  return rows;
}

/*** ============ USERS CRUD (admin only) ============ ***/

function users_list() {
  if (!isAdmin_()) throw new Error('Admins only');
  
  const users = readAll_('Users');
  const emps = readAll_('Employees');
  
  // Attach the readable EmpNo (e.g. EMP-101) and Name for the UI
  return users.map(u => {
    const emp = emps.find(e => String(e.ID) === String(u.EmpID));
    return {
      Email: u.Email, 
      Name: u.Name, 
      Role: u.Role, 
      EmpID: u.EmpID,
      EmpNo: emp ? emp.EmpNo : '',
      LinkedName: emp ? emp.Name : ''
    };
  });
}

function users_save(rec) {
  if (!isAdmin_()) throw new Error('Admins only');
  const email = String(rec.Email || '').toLowerCase().trim();
  if (!email) throw new Error('Email required');

  const sh = ss_().getSheetByName('Users');
  const v  = sh.getDataRange().getValues();
  const h  = v[0].map(x => String(x).toLowerCase().trim());
  const emailCol = h.indexOf('email');

  for (let i = 1; i < v.length; i++) {
    if (String(v[i][emailCol] || '').toLowerCase().trim() === email) {
      const newRow = v[0].map((header, idx) => {
        const key = String(header).toLowerCase().trim();
        if (key === 'email') return email;
        if (key === 'role')  return rec.Role  || 'employee';
        if (key === 'empid') return rec.EmpID || '';
        if (key === 'name')  return rec.Name  || '';
        if (key === 'password' && rec.Password) return hashPass_(rec.Password);
        return v[i][idx];
      });
      sh.getRange(i + 1, 1, 1, v[0].length).setValues([newRow]);
      __ctx = null;
      try { CacheService.getScriptCache().remove('user_' + email); } catch (e) {}
      audit_('Users', 'update', email, { role: rec.Role });
      return { ok: true, updated: true };
    }
  }

  if (!rec.Password) throw new Error('Password required for new user');
  const newRow = v[0].map(header => {
    const key = String(header).toLowerCase().trim();
    if (key === 'email')    return email;
    if (key === 'role')     return rec.Role  || 'employee';
    if (key === 'empid')    return rec.EmpID || '';
    if (key === 'name')     return rec.Name  || '';
    if (key === 'password') return hashPass_(rec.Password);
    return '';
  });
  sh.appendRow(newRow);
  __ctx = null;
  audit_('Users', 'create', email, { role: rec.Role });
  return { ok: true, created: true };
}

function users_delete(email) {
  if (!isAdmin_()) throw new Error('Admins only');
  email = String(email || '').toLowerCase().trim();
  const sh = ss_().getSheetByName('Users');
  const v  = sh.getDataRange().getValues();
  const h  = v[0].map(x => String(x).toLowerCase().trim());
  const emailCol = h.indexOf('email');
  for (let i = v.length - 1; i >= 1; i--) {
    if (String(v[i][emailCol] || '').toLowerCase().trim() === email) {
      sh.deleteRow(i + 1);
      __ctx = null;
      try { CacheService.getScriptCache().remove('user_' + email); } catch (e) {}
      audit_('Users', 'delete', email, {});
      return { ok: true };
    }
  }
  return { ok: false, error: 'Not found' };
}

/*** ============ PASSWORD MANAGEMENT ============ ***/

// Allow the current logged-in user to change their own password
function user_changePassword(oldPass, newPass) {
  const c = getContext_();
  if (!c.email || c.email === 'unknown') throw new Error('Not logged in');
  if (!newPass || String(newPass).length < 6) throw new Error('New password must be at least 6 characters.');

  const sh = ss_().getSheetByName('Users');
  const v = sh.getDataRange().getValues();
  const h = v[0].map(x => String(x).toLowerCase().trim());
  const emailCol = h.indexOf('email');
  const passCol  = h.indexOf('password');

  for (let i = 1; i < v.length; i++) {
    if (String(v[i][emailCol] || '').toLowerCase().trim() === c.email) {
      const stored = String(v[i][passCol] || '').trim();
      const matches = verifyPass_(oldPass, stored);
      if (!matches) throw new Error('Incorrect current password.');

      sh.getRange(i + 1, passCol + 1).setValue(hashPass_(newPass));
      
      try { CacheService.getScriptCache().remove('user_' + c.email); } catch(e) {}
      
      audit_('Users', 'passwordChange', c.email, {});
      return { ok: true };
    }
  }
  throw new Error('User not found.');
}

// Allow Admin to reset someone else's password to a default
function user_resetPassword(email) {
  if (!isAdmin_()) throw new Error('Admins only');
  email = String(email || '').toLowerCase().trim();
  
  const sh = ss_().getSheetByName('Users');
  const v = sh.getDataRange().getValues();
  const h = v[0].map(x => String(x).toLowerCase().trim());
  const emailCol = h.indexOf('email');
  const passCol  = h.indexOf('pass');
  const passCol2 = h.indexOf('password');
  const actualPassCol = passCol !== -1 ? passCol : passCol2;

  for (let i = 1; i < v.length; i++) {
    if (String(v[i][emailCol] || '').toLowerCase().trim() === email) {
      const DEFAULT_PASS = '123456';
      sh.getRange(i + 1, actualPassCol + 1).setValue(hashPass_(DEFAULT_PASS));
      
      try { CacheService.getScriptCache().remove('user_' + email); } catch(e) {}
      
      audit_('Users', 'passwordReset', email, {});
      return { ok: true, defaultPass: DEFAULT_PASS };
    }
  }
  throw new Error('User not found.');
}

/*** Request params (still used for PWA routing) ***/
let __params = null;
function getRequestParams_() {
  if (__params) return __params;
  try {
    const raw = PropertiesService.getScriptProperties().getProperty('_lastParams');
    __params = raw ? JSON.parse(raw) : {};
  } catch (e) { __params = {}; }
  return __params;
}
function storeRequestParams_(params) {
  try {
    PropertiesService.getScriptProperties().setProperty('_lastParams', JSON.stringify(params || {}));
    __params = params || {};
  } catch (e) {}
}
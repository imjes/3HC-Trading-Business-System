/*** ============ AUDIT LOG SYSTEM ============ ***/

/*** Core logger — called by every mutating action ***/
function audit_(module, action, recordId, details) {
  try {
    const c = getContext_();
    const sh = ss_().getSheetByName('AuditLog');
    if (!sh) return; // Silently skip if tab doesn't exist (first run)

    sh.appendRow([
      Utilities.getUuid().slice(0,8),
      new Date().toISOString(),
      c.email || 'unknown',
      c.name || '',
      c.role || 'guest',
      module,
      action,
      String(recordId || ''),
      typeof details === 'string' ? details : JSON.stringify(details || {})
    ]);
  } catch (err) {
    // Never let audit failures break the main action
    console.error('Audit failed: ' + err.message);
  }
}

/*** List audit log (admin only) ***/
function audit_list(filters, opts) {
  if (!isAdmin_()) throw new Error('Admins only');
  filters = filters || {};
  opts = opts || {};
  let rows = readAll_('AuditLog');

  if (filters.email)  rows = rows.filter(r => r.Email === filters.email);
  if (filters.module) rows = rows.filter(r => r.Module === filters.module);
  if (filters.action) rows = rows.filter(r => r.Action === filters.action);
  if (filters.from)   rows = rows.filter(r => String(r.When).slice(0,10) >= filters.from);
  if (filters.to)     rows = rows.filter(r => String(r.When).slice(0,10) <= filters.to);

  rows.sort((a,b) => String(b.When||'').localeCompare(String(a.When||'')));
  return opts.noCap ? rows : rows.slice(0, 500);
}

/*** Distinct values for filter dropdowns ***/
function audit_filters() {
  if (!isAdmin_()) throw new Error('Admins only');
  const rows = readAll_('AuditLog');
  const uniq = arr => Array.from(new Set(arr)).filter(Boolean).sort();
  return {
    emails:  uniq(rows.map(r => r.Email)),
    modules: uniq(rows.map(r => r.Module)),
    actions: uniq(rows.map(r => r.Action))
  };
}

/*** Export audit log to CSV (full filtered set) ***/
function audit_export(filters) {
  if (!isAdmin_()) throw new Error('Admins only');
  const rows = audit_list(filters, { noCap: true });
  const csv = toCSV_(rows);
  const stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmm');
  const name = 'AuditLog-' + stamp + '.csv';
  const blob = Utilities.newBlob(csv, 'text/csv', name);
  const folder = getBackupFolder_();
  const file = folder.createFile(blob);
  return { url: file.getUrl(), name: name, rows: rows.length };
}
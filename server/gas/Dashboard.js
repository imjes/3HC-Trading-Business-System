/*** ============ DASHBOARD AGGREGATION ============ ***/

function dash_full() {
  guard_('dashboard');
  const c = getContext_();
  return {
    role: c.role,
    stats:  dash_fullStats_(c),
    alerts: dash_fullAlerts_(c),
    chartPL:  dash_chartPL_(),
    chartAtt: dash_chartAtt_(),
    chartTop: dash_chartTop_(),
    activity: dash_activity_(c)
  };
}

/*** ---- STATS ---- ***/
function dash_fullStats_(c) {
  const stats = {
    employees: 0, salesTotal: 0, expensesTotal: 0, profit: 0,
    pendingLeave: 0
  };

  if (['admin','hr'].includes(c.role)) {
    stats.employees = readAll_('Employees').filter(e => e.Status === 'Active').length;
  }
  if (['admin','finance','hr'].includes(c.role)) {
    stats.salesTotal    = readAll_('Sales').reduce((s,r) => s + Number(r.Total||0), 0);
    stats.expensesTotal = readAll_('Expenses').reduce((s,r) => s + Number(r.Amount||0), 0);
    stats.profit        = stats.salesTotal - stats.expensesTotal;
  }
  if (['admin','hr'].includes(c.role)) {
    stats.pendingLeave = readAll_('LeaveRequests').filter(l => l.Status === 'Pending').length;
  }
  return stats;
}

/*** ---- ALERTS ---- ***/
function dash_fullAlerts_(c) {
  const alerts = { pendingLeave: 0, overdueLoans: 0 };
  if (['admin','hr'].includes(c.role)) {
    alerts.pendingLeave = readAll_('LeaveRequests').filter(l => l.Status === 'Pending').length;
  }
  if (['admin','finance'].includes(c.role)) {
    const cutoff = new Date(Date.now() - 90*86400000).toISOString().slice(0,10);
    alerts.overdueLoans = readAll_('Loans').filter(l =>
      l.Status === 'Active' &&
      Number(l.Balance) > 0 &&
      l.StartDate && l.StartDate < cutoff
    ).length;
  }
  return alerts;
}

/*** ---- CHART: Sales vs Expenses last 6 months ---- ***/
function dash_chartPL_() {
  const months = [];
  const now = new Date();
  for (let i = 5; i >= 0; i--) {
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    months.push({
      key: Utilities.formatDate(d, TZ, 'yyyy-MM'),
      label: Utilities.formatDate(d, TZ, 'MMM yyyy')
    });
  }

  const sales = readAll_('Sales');
  const exps  = readAll_('Expenses');

  const salesByMonth = {};
  const expByMonth   = {};

  sales.forEach(s => {
    const k = String(s.Date||'').slice(0,7);
    if (k) salesByMonth[k] = (salesByMonth[k] || 0) + Number(s.Total||0);
  });
  exps.forEach(e => {
    const k = String(e.Date||'').slice(0,7);
    if (k) expByMonth[k] = (expByMonth[k] || 0) + Number(e.Amount||0);
  });

  return {
    labels: months.map(m => m.label),
    sales:  months.map(m => Math.round(salesByMonth[m.key] || 0)),
    expenses: months.map(m => Math.round(expByMonth[m.key] || 0))
  };
}

/*** ---- CHART: Attendance last 14 days ---- ***/
function dash_chartAtt_() {
  const labels = [];
  const counts = [];
  const now = new Date();
  const att = readAll_('Attendance');

  for (let i = 13; i >= 0; i--) {
    const d = new Date(now.getFullYear(), now.getMonth(), now.getDate() - i);
    const key = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    labels.push(Utilities.formatDate(d, TZ, 'MMM d'));
    counts.push(att.filter(a => a.Date === key && a.Status === 'Present').length);
  }
  return { labels, counts };
}

/*** ---- CHART: Top 5 products by revenue ---- ***/
function dash_chartTop_() {
  const sales = readAll_('Sales');
  const products = readAll_('Products');
  const totals = {};
  
  sales.forEach(s => {
    const isRealSale = s.Status === 'Paid' || s.Status === 'Completed' || (!s.Status && s.Type !== 'Quotation');
    if (!isRealSale) return;

    try {
      const items = JSON.parse(s.ItemsJSON || '[]');
      items.forEach(item => {
        const pid = item.id;
        if (!pid) return;
        totals[pid] = (totals[pid] || 0) + Number(item.total || 0);
      });
    } catch (e) {}
  });

  const arr = Object.entries(totals)
    .map(([pid, total]) => {
      const p = products.find(x => String(x.ID) === String(pid));
      return { name: p ? p.Name : pid, total };
    })
    .sort((a,b) => b.total - a.total)
    .slice(0, 5);

  return {
    labels: arr.map(x => x.name),
    values: arr.map(x => Math.round(x.total))
  };
}

/*** ---- ACTIVITY FEED ---- ***/
function dash_activity_(c) {
  const events = [];

  readAll_('LeaveRequests').slice(-4).forEach(l => {
    if (c.role === 'employee' && String(l.EmpID) !== String(c.empId)) return;
    events.push({
      when: l.ApprovedAt || l.StartDate || new Date().toISOString(),
      who: l.ApprovedBy ? l.ApprovedBy.split('@')[0] : 'Someone',
      what: l.Status === 'Pending'
        ? 'submitted a leave request'
        : 'marked leave as ' + l.Status
    });
  });

  if (['admin','finance'].includes(c.role)) {
    readAll_('Sales').slice(-3).forEach(s => {
      events.push({
        when: s.Date || new Date().toISOString(),
        who: 'A sale',
        what: 'was recorded for ' + (s.Customer || 'a customer') + ' (' + (s.Total || 0) + ')'
      });
    });
  }

  readAll_('Announcements').slice(-3).forEach(a => {
    events.push({
      when: a.PostedAt || new Date().toISOString(),
      who: a.Author || 'Someone',
      what: 'posted "' + (a.Title || 'an announcement') + '"'
    });
  });

  readAll_('ForumThreads').slice(-2).forEach(t => {
    events.push({
      when: t.PostedAt || new Date().toISOString(),
      who: t.Author || 'Someone',
      what: 'started a forum thread "' + (t.Title || '') + '"'
    });
  });

  events.sort((a,b) => String(b.when||'').localeCompare(String(a.when||'')));

  return events.slice(0, 10).map(e => ({
    who: e.who,
    what: e.what,
    when: e.when && e.when.length === 10 ? e.when + 'T00:00:00' : e.when
  }));
}
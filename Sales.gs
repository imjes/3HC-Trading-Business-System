/*** ============ SALES & TRANSACTIONS ============ ***/

function sales_list() {
  guard_('sales');
  const raw = readAll_('Sales');
  
  // readAll_ already formats Date objects to YYYY-MM-DD strings using the script timezone.
  // We just need to ensure the sort is correct.
  return raw.sort((a,b) => String(b.Date).localeCompare(String(a.Date)));
}

function sales_getAnalytics() {
  guard_('sales');
  const sales = readAll_('Sales');
  
  const labels = [];
  const revenue = [];
  const count = [];
  
  // Helper to check if a sale should count towards revenue
  const isRealSale = (s) => {
    return s.Status === 'Paid' || s.Status === 'Completed' || (!s.Status && s.Type !== 'Quotation');
  };

  for (let i = 6; i >= 0; i--) {
    const d = new Date();
    d.setDate(d.getDate() - i);
    const dateStr = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    const labelStr = Utilities.formatDate(d, TZ, 'MMM dd');
    
    labels.push(labelStr);
    
    // ONLY count sales marked as Paid, or Invoices that have no status
    const daySales = sales.filter(s => String(s.Date).slice(0,10) === dateStr && isRealSale(s));
    
    revenue.push(daySales.reduce((sum, s) => sum + Number(s.Total || 0), 0));
    count.push(daySales.length);
  }
  
  const totalRevenue = sales.filter(isRealSale).reduce((sum, s) => sum + Number(s.Total || 0), 0);
  
  return { labels, revenue, count, totalRevenue };
}

function sales_add(rec) {
  const c = getContext_();
  if (!['admin','finance'].includes(c.role)) throw new Error('Not allowed');
  
  rec.ID = newId_();
  
  // NEW: Automatically attach the name of the logged-in user
  rec.Salesperson = c.name || c.email || 'Unknown';
  
  let items = [];
  try {
    items = JSON.parse(rec.ItemsJSON || '[]');
    if (!Array.isArray(items)) items = [];
  } catch (e) {
    throw new Error('Invalid cart data format.');
  }

  if (items.length === 0) throw new Error('Cannot save an empty transaction.');

  // Default status if not provided
  if (!rec.Status) {
    rec.Status = (rec.Type === 'Quotation') ? 'Pending' : 'Paid';
  }

  // If it's an Invoice OR a Quotation marked as Paid, deduct stock
  const shouldDeductStock = (rec.Type !== 'Quotation') || (rec.Status === 'Paid');

  if (shouldDeductStock) {
    const products = readAll_('Products');
    
    // Check for enough stock first
    items.forEach(item => {
      const p = products.find(x => String(x.ID) === String(item.id));
      if (p) {
        const available = Number(p.Stock || 0);
        const requested = Number(item.qty || 0);
        if (available < requested) {
          throw new Error(`Insufficient stock for "${p.Name}". (Available: ${available}, Requested: ${requested})`);
        }
      }
    });

    // Deduct the stock
    items.forEach(item => {
      const p = products.find(x => String(x.ID) === String(item.id));
      if (p) {
        const newStock = Number(p.Stock || 0) - Number(item.qty);
        updateRowById_('Products', p.ID, { Stock: newStock });
      }
    });
  }

  appendRow_('Sales', rec);
  audit_('Sales', 'create', rec.ID, { total: rec.Total, customer: rec.Customer, type: rec.Type, status: rec.Status, salesperson: rec.Salesperson });
  
  return { ok: true, id: rec.ID };
}

/*** Archives a pending quotation when it is converted to an invoice ***/
function sales_archiveQuotation(id) {
  const c = getContext_();
  if (!['admin','finance'].includes(c.role)) throw new Error('Not allowed');
  
  try {
    const updated = updateRowById_('Sales', id, { Status: 'Converted' });
    if (!updated) throw new Error('Could not find quotation row to update.');
    
    audit_('Sales', 'convertQuotation', id, {});
    return { ok: true };
  } catch (e) {
    console.error('Archive failed:', e);
    throw new Error('Failed to archive quotation: ' + e.message);
  }
}

function sales_delete(id) {
  const c = getContext_();
  if (!['admin','finance'].includes(c.role)) throw new Error('Not allowed');
  
  const sale = readAll_('Sales').find(s => String(s.ID) === String(id));
  if (!sale) throw new Error('Transaction not found');

  // Return stock to inventory ONLY if it was actually deducted previously
  const wasDeducted = (sale.Type !== 'Quotation') || (sale.Status === 'Paid');
  
  if (wasDeducted && sale.ItemsJSON) {
    try {
      const items = JSON.parse(sale.ItemsJSON);
      const products = readAll_('Products');
      items.forEach(item => {
        const p = products.find(x => String(x.ID) === String(item.id));
        if (p) {
          const newStock = Number(p.Stock || 0) + Number(item.qty);
          updateRowById_('Products', p.ID, { Stock: newStock });
        }
      });
    } catch(e) { console.error('Failed to return stock:', e); }
  }

  audit_('Sales', 'delete', id, { total: sale.Total });
  return deleteRowById_('Sales', id);
}
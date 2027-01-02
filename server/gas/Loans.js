/*** ============ LOANS & CASH ADVANCES ============ ***/

function loan_list() {
  guard_('loans');
  const rows = readAll_('Loans');
  // Sort by newest start date first
  return rows.sort((a, b) => String(b.StartDate).localeCompare(String(a.StartDate)));
}

function loan_add(rec) {
  const c = getContext_();
  if (!['admin','finance'].includes(c.role)) throw new Error('Only Admin/Finance can manage loans');

  if (rec.ID) {
    // --- UPDATE EXISTING LOAN ---
    const existing = readAll_('Loans').find(l => String(l.ID) === String(rec.ID));
    if (!existing) throw new Error('Loan record not found.');

    const oldAmount = Number(existing.Amount) || 0;
    const oldBalance = Number(existing.Balance) || 0;
    const newAmount = Number(rec.Amount) || 0;

    // Step 1: Figure out how much they have already paid so far
    const alreadyPaid = oldAmount - oldBalance;

    // Step 2: Calculate the new balance based on the new total amount minus what they already paid
    let newBalance = newAmount - alreadyPaid;
    
    // Safety check: Balance shouldn't be negative if they overpaid
    if (newBalance < 0) newBalance = 0;

    const patch = {
      EmpID: rec.EmpID,
      Type: rec.Type,
      Amount: newAmount,
      Balance: newBalance, // <-- Apply the corrected balance
      Installment: Number(rec.Installment),
      StartDate: rec.StartDate,
      Notes: rec.Notes || ''
    };

    updateRowById_('Loans', rec.ID, patch);
    audit_('Loans', 'update', rec.ID, { empId: rec.EmpID, amount: newAmount, newBalance: newBalance });
    
    return { ok: true };
  } else {
    // --- CREATE NEW LOAN ---
    rec.ID = newId_();
    rec.Balance = Number(rec.Amount);
    rec.Status = 'Active';
    
    appendRow_('Loans', rec);
    
    try { notify_loanAdded_(rec); } catch (e) { console.error('Notification failed', e); }
    
    audit_('Loans', 'create', rec.ID, { empId: rec.EmpID, amount: rec.Amount });
    
    return { ok: true, id: rec.ID };
  }
}

function loan_delete(id) {
  const c = getContext_();
  if (!['admin','finance'].includes(c.role)) throw new Error('Only Admin/Finance can delete loans');
  
  audit_('Loans', 'delete', id, {});
  return deleteRowById_('Loans', id);
}
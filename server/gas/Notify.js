/*** ============ EMAIL NOTIFICATIONS ============ ***/

const COMPANY_NAME = 'My Company';
const FROM_NAME    = 'EMS System';

function sendMail_(to, subject, htmlBody) {
  if (!to) return;
  try {
    MailApp.sendEmail({ to: to, subject: '[' + COMPANY_NAME + '] ' + subject, htmlBody: htmlBody, name: FROM_NAME });
  } catch (err) {
    console.error('Email failed to ' + to + ': ' + err.message);
  }
}

function emailTemplate_(title, bodyHtml) {
  return `
    <div style="font-family:system-ui,Arial,sans-serif;max-width:600px;margin:auto;padding:20px;background:#f5f6fa">
      <div style="background:#1a73e8;color:white;padding:14px 20px;border-radius:8px 8px 0 0">
        <h2 style="margin:0;font-size:18px">${COMPANY_NAME}</h2>
      </div>
      <div style="background:white;padding:20px;border-radius:0 0 8px 8px;box-shadow:0 1px 3px rgba(0,0,0,.08)">
        <h3 style="margin-top:0;color:#1a73e8">${title}</h3>
        ${bodyHtml}
        <p style="color:#888;font-size:12px;margin-top:24px;border-top:1px solid #eee;padding-top:12px">This is an automated message from ${COMPANY_NAME}. Do not reply.</p>
      </div>
    </div>`;
}

function emailsByRoles_(roles) {
  return readAll_('Users').filter(u => roles.includes(String(u.Role).toLowerCase()) && u.Email).map(u => String(u.Email).trim()).filter((v, i, a) => a.indexOf(v) === i);
}

function emailForEmp_(empId) {
  const u = readAll_('Users').find(x => String(x.EmpID) === String(empId));
  return u && u.Email ? String(u.Email).trim() : '';
}

function empById_(empId) { return readAll_('Employees').find(e => String(e.ID) === String(empId)); }

function notify_leaveSubmitted_(leave) {
  const emp = empById_(leave.EmpID);
  const empName = emp ? emp.Name : leave.EmpID;
  const recipients = emailsByRoles_(['hr','admin']);
  if (!recipients.length) return;

  const subject = 'New Leave Request — ' + empName;
  const body = `<p><b>${empName}</b> submitted a leave request.</p><table style="border-collapse:collapse;width:100%"><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Type</b></td><td style="padding:6px;border-bottom:1px solid #eee">${leave.Type||''}</td></tr><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>From</b></td><td style="padding:6px;border-bottom:1px solid #eee">${leave.StartDate||''}</td></tr><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>To</b></td><td style="padding:6px;border-bottom:1px solid #eee">${leave.EndDate||''}</td></tr><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Days</b></td><td style="padding:6px;border-bottom:1px solid #eee">${leave.Days||''}</td></tr></table>`;
  recipients.forEach(to => sendMail_(to, subject, emailTemplate_('New Leave Request', body)));
}

function notify_leaveDecision_(leave, decision) {
  const emp = empById_(leave.EmpID);
  if (!emp) return;
  const to = emailForEmp_(emp.ID);
  if (!to) return;

  const subject = 'Your leave request was ' + decision.toLowerCase();
  const color = decision === 'Approved' ? '#155724' : '#721c24';
  const body = `<p>Hi <b>${emp.Name}</b>,</p><p>Your leave request has been <b style="color:${color}">${decision.toUpperCase()}</b>.</p><table style="border-collapse:collapse;width:100%"><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Type</b></td><td style="padding:6px;border-bottom:1px solid #eee">${leave.Type||''}</td></tr><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>From</b></td><td style="padding:6px;border-bottom:1px solid #eee">${leave.StartDate||''}</td></tr><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>To</b></td><td style="padding:6px;border-bottom:1px solid #eee">${leave.EndDate||''}</td></tr></table>`;
  sendMail_(to, subject, emailTemplate_('Leave ' + decision, body));
}

function notify_announcement_(ann) {
  const recipients = readAll_('Users').map(u => String(u.Email || '').trim()).filter(Boolean).filter((v, i, a) => a.indexOf(v) === i);
  if (!recipients.length) return;
  const subject = 'Announcement: ' + ann.Title;
  const body = `<p style="white-space:pre-wrap">${ann.Body || ''}</p><p style="color:#888;font-size:13px">Posted by ${ann.Author || ''}</p>`;
  const chunks = []; for (let i = 0; i < recipients.length; i += 40) chunks.push(recipients.slice(i, i + 40));
  chunks.forEach(chunk => {
    try { MailApp.sendEmail({ to: Session.getActiveUser().getEmail() || FROM_NAME, bcc: chunk.join(','), subject: '[' + COMPANY_NAME + '] ' + subject, htmlBody: emailTemplate_('New Announcement', body), name: FROM_NAME }); } catch (err) { console.error('Announcement send failed: ' + err.message); }
  });
}

function notify_loanAdded_(loan) {
  const emp = empById_(loan.EmpID);
  if (!emp) return;
  const to = emailForEmp_(emp.ID);
  if (!to) return;
  const body = `<p>Hi <b>${emp.Name}</b>,</p><p>A new <b>${loan.Type || 'Loan'}</b> has been recorded for you.</p><table style="border-collapse:collapse;width:100%"><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Amount</b></td><td style="padding:6px;border-bottom:1px solid #eee">${loan.Amount||''}</td></tr><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Installment</b></td><td style="padding:6px;border-bottom:1px solid #eee">${loan.Installment||''}</td></tr></table>`;
  sendMail_(to, 'New Loan Recorded', emailTemplate_('New Loan', body));
}

function notify_payslip_(payrollRow, emp) {
  const to = emailForEmp_(emp.ID);
  if (!to) return;

  const pdfLink = payrollRow.PayslipUrl ? `<p style="margin:20px 0"><a href="${payrollRow.PayslipUrl}" target="_blank" style="background:#1a73e8;color:white;padding:12px 24px;text-decoration:none;border-radius:6px;display:inline-block;font-weight:600">📄 Download PDF Payslip</a></p>` : '<p style="color:#888">PDF payslip will be available shortly.</p>';
  const body = `<p>Hi <b>${emp.Name}</b>,</p><p>Your payslip for <b>${payrollRow.PeriodStart} → ${payrollRow.PeriodEnd}</b> is ready.</p><table style="border-collapse:collapse;width:100%"><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Gross Pay</b></td><td style="padding:6px;border-bottom:1px solid #eee">${payrollRow.GrossPay}</td></tr><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Deductions</b></td><td style="padding:6px;border-bottom:1px solid #eee">${payrollRow.Deductions}</td></tr><tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Loan Deduction</b></td><td style="padding:6px;border-bottom:1px solid #eee">${payrollRow.LoanDeduct}</td></tr><tr><td style="padding:8px;border-top:2px solid #1a73e8;background:#e8f0fe"><b>NET PAY</b></td><td style="padding:8px;border-top:2px solid #1a73e8;background:#e8f0fe"><b>${payrollRow.NetPay}</b></td></tr></table>${pdfLink}`;

  sendMail_(to, 'Payslip — ' + payrollRow.PeriodStart + ' to ' + payrollRow.PeriodEnd, emailTemplate_('Your Payslip', body));
}

function notify_lowStock_(products) {
  if (!products.length) return;
  const recipients = emailsByRoles_(['admin','finance']);
  if (!recipients.length) return;
  const rows = products.map(p => `<tr><td style="padding:6px;border-bottom:1px solid #eee">${p.Name||''}</td><td style="padding:6px;border-bottom:1px solid #eee">${p.SKU||''}</td><td style="padding:6px;border-bottom:1px solid #eee">${p.Stock||0}</td><td style="padding:6px;border-bottom:1px solid #eee">${p.ReorderLevel||0}</td></tr>`).join('');
  const body = `<p>The following products are at or below their reorder level:</p><table style="border-collapse:collapse;width:100%"><thead><tr style="background:#f0f2f5"><th style="padding:6px;text-align:left">Product</th><th style="padding:6px;text-align:left">SKU</th><th style="padding:6px;text-align:left">Stock</th><th style="padding:6px;text-align:left">Reorder</th></tr></thead><tbody>${rows}</tbody></table>`;
  recipients.forEach(to => sendMail_(to, 'Low Stock Alert', emailTemplate_('Low Stock Alert', body)));
}

function testEmail() {
  const me = Session.getActiveUser().getEmail();
  sendMail_(me, 'Test Email', emailTemplate_('It works!', '<p>Your EMS email system is working.</p>'));
  Logger.log('Test email sent to ' + me);
}
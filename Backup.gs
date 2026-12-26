/*** ============ AUTO BACKUP SYSTEM ============ ***/

const BACKUP_FOLDER_NAME = 'EMS-Backups';
const BACKUP_KEEP_COUNT  = 30; // keep last N backups

function getBackupFolder_() {
  const folders = DriveApp.getFoldersByName(BACKUP_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(BACKUP_FOLDER_NAME);
}

function runBackup() {
  try {
    const srcFile = DriveApp.getFileById(SHEET_ID);
    const folder  = getBackupFolder_();

    const stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd-HHmm');
    const name  = 'EMS-backup-' + stamp;

    srcFile.makeCopy(name, folder);

    // Cleanup old backups
    const files = [];
    const it = folder.getFiles();
    while (it.hasNext()) {
      const f = it.next();
      if (f.getName().startsWith('EMS-backup-')) {
        files.push({ file: f, date: f.getDateCreated() });
      }
    }
    files.sort((a,b) => b.date - a.date);

    const toDelete = files.slice(BACKUP_KEEP_COUNT);
    toDelete.forEach(f => f.file.setTrashed(true));

    // Email summary to admins
    const recipients = emailsByRoles_(['admin']);
    if (recipients.length) {
      const body = `
        <p>Daily backup complete.</p>
        <table style="border-collapse:collapse;width:100%">
          <tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Backup name</b></td><td style="padding:6px;border-bottom:1px solid #eee">${name}</td></tr>
          <tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Location</b></td><td style="padding:6px;border-bottom:1px solid #eee">${BACKUP_FOLDER_NAME}</td></tr>
          <tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Total kept</b></td><td style="padding:6px;border-bottom:1px solid #eee">${Math.min(files.length, BACKUP_KEEP_COUNT)}</td></tr>
          <tr><td style="padding:6px;border-bottom:1px solid #eee"><b>Old removed</b></td><td style="padding:6px;border-bottom:1px solid #eee">${toDelete.length}</td></tr>
        </table>
        <p style="color:#888;font-size:12px">Folder: <a href="${folder.getUrl()}">${folder.getUrl()}</a></p>`;
      recipients.forEach(to =>
        sendMail_(to, 'Backup Report', emailTemplate_('Backup Complete', body))
      );
    }

    return { ok: true, name, kept: Math.min(files.length, BACKUP_KEEP_COUNT), removed: toDelete.length };
  } catch (err) {
    console.error('Backup failed: ' + err.message);
    // Notify admins of the failure
    const recipients = emailsByRoles_(['admin']);
    recipients.forEach(to =>
      sendMail_(to, 'BACKUP FAILED',
        emailTemplate_('Backup Failed',
          '<p style="color:#721c24"><b>Error:</b> ' + err.message + '</p>'))
    );
    return { ok: false, error: err.message };
  }
}

/*** Run this ONCE to install the daily 2 AM trigger ***/
function installBackupTrigger() {
  // Remove existing triggers for runBackup
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'runBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runBackup')
    .timeBased()
    .atHour(2)          // 2 AM
    .everyDays(1)
    .inTimezone(TZ)
    .create();
  Logger.log('Daily backup trigger installed for 2 AM.');
}

/*** Run this to remove the trigger (if needed) ***/
function removeBackupTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'runBackup') ScriptApp.deleteTrigger(t);
  });
  Logger.log('Backup trigger removed.');
}

/*** Manual backup — run from the editor to test ***/
function backupNow() {
  const res = runBackup();
  Logger.log(JSON.stringify(res));
}
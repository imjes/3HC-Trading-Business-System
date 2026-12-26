/*** ============ ANNOUNCEMENTS BACKEND ============ ***/

function ann_list() {
  guard_('announce');
  
  // readAll_ returns everything, so we just sort it.
  // We ensure boolean checks work whether the sheet returns "true" or true.
  return readAll_('Announcements').sort((a,b) => {
    const aPin = (a.Pinned === true || a.Pinned === 'true') ? 1 : 0;
    const bPin = (b.Pinned === true || b.Pinned === 'true') ? 1 : 0;
    
    // Sort pinned first, then by date descending
    if (aPin !== bPin) return bPin - aPin;
    return String(b.PostedAt || '').localeCompare(String(a.PostedAt || ''));
  });
}

function ann_post(rec) {
  const c = getContext_();
  // Only allow Admin and HR to create announcements
  if (!['admin','hr'].includes(c.role)) throw new Error('Only Admins and HR can post announcements');
  
  rec.ID = newId_();
  rec.Author = c.name || c.email;
  rec.PostedAt = new Date().toISOString();
  rec.Pinned = rec.Pinned === true || rec.Pinned === 'true'; 
  
  // The frontend sends the compressed base64 string as rec.MediaURL.
  // appendRow_ will automatically map it to the MediaURL column in the sheet.
  appendRow_('Announcements', rec);
  
  try { 
    notify_announcement_(rec); 
  } catch (e) { 
    console.error('Notification failed', e); 
  }
  
  audit_('Announcements', 'create', rec.ID, { title: rec.Title, hasImage: !!rec.MediaURL });
  return { ok: true };
}

function ann_delete(id) {
  const c = getContext_();
  if (!['admin','hr'].includes(c.role)) throw new Error('Only admins/HR can delete');
  
  audit_('Announcements', 'delete', id, {});
  return deleteRowById_('Announcements', id);
}
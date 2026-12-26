/*** ============ FORUM BACKEND ============ ***/

// Get all threads and posts in ONE request to make loading instant
function forum_getAll() {
  guard_('forum');
  const threads = readAll_('ForumThreads').sort((a,b) => String(b.PostedAt||'').localeCompare(String(a.PostedAt||'')));
  const posts = readAll_('ForumPosts').sort((a,b) => String(a.PostedAt||'').localeCompare(String(b.PostedAt||'')));
  return { threads, posts };
}

function forum_newThread(rec) {
  guard_('forum');
  const c = getContext_();
  rec.ID = newId_();
  rec.Author = c.name || c.email;
  rec.PostedAt = new Date().toISOString();
  rec.Pinned = false;
  
  // AppendRow_ automatically saves the MediaURL if it's in the schema
  appendRow_('ForumThreads', rec);
  audit_('Forum', 'thread', rec.ID, { title: rec.Title, hasImage: !!rec.MediaURL });
  return { ok: true, id: rec.ID };
}

function forum_reply(rec) {
  guard_('forum');
  const c = getContext_();
  rec.ID = newId_();
  rec.Author = c.name || c.email;
  rec.PostedAt = new Date().toISOString();
  
  appendRow_('ForumPosts', rec);
  audit_('Forum', 'reply', rec.ID, { threadId: rec.ThreadID });
  return { ok: true };
}

function forum_deleteThread(id) {
  const c = getContext_();
  if (!['admin','hr'].includes(c.role)) throw new Error('Only admins/HR can delete threads');
  audit_('Forum', 'deleteThread', id, {});
  return deleteRowById_('ForumThreads', id);
}
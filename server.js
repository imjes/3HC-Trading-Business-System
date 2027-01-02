import express from 'express';
import crypto from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { gasRuntime } from './server/gasRuntime.js';
import {
  BOOTSTRAPPED_ADMIN_EMAIL,
  getFirebasePublicConfig,
  verifyFirebaseIdToken,
  ensureUserAccountInFirestore,
  checkCloudSeeded,
  pullAllFromFirestore,
  seedAllToFirestore,
  syncSnapshotDiffToFirestore
} from './server/firestoreSync.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PUBLIC_DIR = path.join(__dirname, 'public');
const PORT = Number(
  process.env.PORT && process.env.PORT !== process.env.NGINX_PORT
    ? process.env.PORT
    : (process.env.DEFAULT_APP_PORT || 3000)
);

const SESSION_COOKIE = 'ems_session';
const SESSION_TTL_MS = 24 * 60 * 60 * 1000;
const REMEMBER_TTL_MS = 30 * 24 * 60 * 60 * 1000;
const sessions = new Map(); // token -> { email, uid, authProvider, firebaseIdToken, cloudSeeded, remember, createdAt, expiresAt }
let globalCloudSeeded = false;

// Lightweight login rate limiter (per IP+email)
const loginAttempts = new Map(); // key -> { count, resetAt }
const LOGIN_WINDOW_MS = 5 * 60 * 1000;
const LOGIN_MAX_ATTEMPTS = 15;

// Block direct RPC access to internal auth/legacy impersonation helpers
const BLOCKED_RPC = new Set([
  'loginUser',
  'logoutUser',
  'setMyEmail',
  'doGet',
  'include',
  'cleanupStraySuspendedStatuses'
]);

const app = express();
app.set('trust proxy', 1);
app.disable('x-powered-by');
app.use(express.json({ limit: '15mb' }));

// Security headers (no X-Frame-Options so AI Studio preview iframe works cleanly)
app.use((_req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
  next();
});

function parseCookies(cookieHeader) {
  const out = {};
  if (!cookieHeader) return out;
  for (const part of String(cookieHeader).split(';')) {
    const idx = part.indexOf('=');
    if (idx === -1) continue;
    const key = part.slice(0, idx).trim();
    const val = part.slice(idx + 1).trim();
    if (key) out[key] = decodeURIComponent(val);
  }
  return out;
}

function extractToken(req) {
  const auth = req.headers.authorization || '';
  if (auth.startsWith('Bearer ')) {
    const tok = auth.slice(7).trim();
    if (tok) return { token: tok, fromCookie: false };
  }
  const cookies = parseCookies(req.headers.cookie);
  if (cookies[SESSION_COOKIE]) {
    return { token: cookies[SESSION_COOKIE], fromCookie: true };
  }
  return { token: '', fromCookie: false };
}

function getSession(req) {
  const { token, fromCookie } = extractToken(req);
  if (!token) return null;
  const sess = sessions.get(token);
  if (!sess) return null;
  if (Date.now() > sess.expiresAt) {
    sessions.delete(token);
    return null;
  }
  return { token, fromCookie, ...sess };
}

function isSameOriginRequest(req) {
  const xrw = req.headers['x-requested-with'];
  if (xrw === 'XMLHttpRequest') return true;
  const origin = req.headers.origin;
  if (!origin) return true;
  try {
    const originHost = new URL(origin).host;
    const expectedHost = String(req.headers['x-forwarded-host'] || req.headers.host || '').split(',')[0].trim();
    return Boolean(expectedHost && originHost === expectedHost);
  } catch {
    return false;
  }
}

function setSessionCookie(res, token, remember = false) {
  const maxAge = remember ? `; Max-Age=${Math.floor(REMEMBER_TTL_MS / 1000)}` : '';
  res.setHeader(
    'Set-Cookie',
    `${SESSION_COOKIE}=${encodeURIComponent(token)}; HttpOnly; Secure; SameSite=None; Partitioned; Path=/${maxAge}`
  );
}

function clearSessionCookie(res) {
  res.setHeader(
    'Set-Cookie',
    `${SESSION_COOKIE}=; HttpOnly; Secure; SameSite=None; Partitioned; Path=/; Max-Age=0`
  );
}

// Periodically purge expired sessions and rate-limit buckets
setInterval(() => {
  const now = Date.now();
  for (const [k, s] of sessions) {
    if (now > s.expiresAt) sessions.delete(k);
  }
  for (const [k, r] of loginAttempts) {
    if (now > r.resetAt) loginAttempts.delete(k);
  }
}, 5 * 60 * 1000).unref();

// Health check
app.get('/api/health', (_req, res) => {
  res.json({ ok: true });
});

// Public Firebase web SDK configuration (no secrets / no service account keys)
app.get('/firebase-applet-config.json', (_req, res) => {
  try {
    res.setHeader('Cache-Control', 'no-store');
    return res.json(getFirebasePublicConfig());
  } catch (err) {
    return res.status(500).json({ ok: false, error: 'Firebase configuration unavailable.' });
  }
});

// Legacy local-only login is disabled so all sign-ins connect directly to Firebase Auth + Firestore.
app.post('/api/auth/login', (_req, res) => {
  return res.status(410).json({
    ok: false,
    error: 'Email/password sign-in now connects directly to the cloud database. Please refresh the page and sign in again.'
  });
});

// Unified Firebase Auth endpoint (Google Sign-In & verified Email/Password)
app.post('/api/auth/firebase', async (req, res) => {
  const authHeader = String(req.headers.authorization || '');
  const idToken = authHeader.startsWith('Bearer ')
    ? authHeader.slice(7).trim()
    : String(req.body?.idToken || '').trim();
  const remember = Boolean(req.body?.remember);

  const verified = await verifyFirebaseIdToken(idToken);
  if (!verified.ok) {
    return res.status(401).json({
      ok: false,
      code: verified.code || '',
      error: verified.error || 'Sign-in verification failed.'
    });
  }

  try {
    const matchedEmp = gasRuntime.findEmployeeByEmail(verified.email);
    const localExisting = gasRuntime.getUserContext(verified.email);
    const desiredRole = verified.email === BOOTSTRAPPED_ADMIN_EMAIL
      ? 'admin'
      : (localExisting?.role || (matchedEmp ? 'employee' : 'employee'));
    const empId = matchedEmp?.ID || localExisting?.empId || '';

    const fsUser = await ensureUserAccountInFirestore(idToken, verified, desiredRole, empId);
    if (!fsUser.ok) {
      console.warn('[auth/firebase] Firestore user sync warning:', fsUser.error);
    }

    const effectiveRole = fsUser.ok ? fsUser.role : desiredRole;
    const effectiveEmpId = fsUser.ok ? (fsUser.empId || empId) : empId;

    gasRuntime.ensureWorkspaceUser({
      email: verified.email,
      name: verified.name,
      role: effectiveRole,
      empId: effectiveEmpId
    });

    // Check if the cloud database has been initialized (never auto-seed on login!).
    const seedCheck = await checkCloudSeeded(idToken);
    if (!seedCheck.ok) {
      console.warn('[auth/firebase] checkCloudSeeded warning:', seedCheck.error);
    }
    const seeded = Boolean(seedCheck.ok && seedCheck.seeded);
    if (seeded) {
      globalCloudSeeded = true;
      const pulled = await pullAllFromFirestore(idToken, verified, effectiveRole);
      if (pulled.ok) {
        gasRuntime.hydrateFromFirestore(pulled.sheets, pulled.props);
        // Re-resolve employee link from freshly pulled Firestore Employees (handles newly added employees).
        const hydratedEmp = gasRuntime.findEmployeeByEmail(verified.email);
        const linkedEmpId = hydratedEmp?.ID || effectiveEmpId || '';
        gasRuntime.ensureWorkspaceUser({
          email: verified.email,
          name: verified.name,
          role: effectiveRole,
          empId: linkedEmpId
        });
      } else {
        console.warn('[auth/firebase] pullAllFromFirestore warning:', pulled.error || 'unknown error');
      }
    }

    const user = gasRuntime.getUserContext(verified.email);
    if (!user || !user.permissions || user.permissions.length === 0) {
      return res.status(403).json({ ok: false, error: 'Your account does not have workspace permissions yet. Ask an administrator to assign a role.' });
    }

    const now = Date.now();
    const ttl = remember ? REMEMBER_TTL_MS : SESSION_TTL_MS;
    const token = crypto.randomBytes(32).toString('hex');
    sessions.set(token, {
      email: verified.email,
      uid: verified.uid,
      authProvider: 'firebase',
      firebaseIdToken: idToken,
      cloudSeeded: seeded,
      remember,
      createdAt: now,
      expiresAt: now + ttl
    });

    setSessionCookie(res, token, remember);
    return res.json({
      ok: true,
      token,
      remember,
      cloudConnected: true,
      cloudSeeded: seeded,
      user
    });
  } catch (err) {
    console.error('[auth/firebase]', err?.message || err);
    return res.status(500).json({ ok: false, error: 'Unable to complete sign-in right now.' });
  }
});

// Keep Firebase ID token fresh for active server sessions
app.post('/api/auth/refresh-token', async (req, res) => {
  const sess = getSession(req);
  if (!sess || sess.authProvider !== 'firebase') {
    return res.status(401).json({ ok: false, error: 'No active cloud session.' });
  }
  const newToken = String(req.body?.idToken || '').trim();
  const verified = await verifyFirebaseIdToken(newToken);
  if (!verified.ok || verified.uid !== sess.uid) {
    return res.status(401).json({ ok: false, error: 'Invalid refreshed token.' });
  }
  const stored = sessions.get(sess.token);
  if (stored) stored.firebaseIdToken = newToken;
  return res.json({ ok: true });
});

app.get('/api/cloud/status', async (req, res) => {
  const sess = getSession(req);
  if (!sess) return res.status(401).json({ ok: false, error: 'Not authenticated' });
  if (sess.authProvider !== 'firebase' || !sess.firebaseIdToken) {
    return res.json({ ok: true, cloudConnected: false, cloudSeeded: globalCloudSeeded });
  }
  const seedCheck = await checkCloudSeeded(sess.firebaseIdToken);
  const seeded = Boolean(seedCheck.ok && seedCheck.seeded);
  const stored = sessions.get(sess.token);
  if (stored) stored.cloudSeeded = seeded;
  if (seeded) globalCloudSeeded = true;
  return res.json({ ok: true, cloudConnected: true, cloudSeeded: seeded, seededAt: seedCheck.seededAt || '' });
});

// One-time explicit admin-triggered seed into Firestore (guarded by settings/seedState sentinel)
app.post('/api/cloud/seed', async (req, res) => {
  const sess = getSession(req);
  if (!sess) return res.status(401).json({ ok: false, error: 'Not authenticated' });
  if (sess.fromCookie && !isSameOriginRequest(req)) {
    return res.status(403).json({ ok: false, error: 'Forbidden cross-origin request' });
  }
  if (sess.authProvider !== 'firebase' || !sess.firebaseIdToken) {
    return res.status(400).json({ ok: false, error: 'Sign in with Google first to initialize the cloud database.' });
  }
  const user = gasRuntime.getUserContext(sess.email);
  if (!user || user.role !== 'admin') {
    return res.status(403).json({ ok: false, error: 'Only an administrator can initialize the cloud database.' });
  }
  const snap = gasRuntime.exportSnapshot();
  const result = await seedAllToFirestore(sess.firebaseIdToken, sess.uid, snap);
  if (!result.ok) {
    return res.status(500).json({ ok: false, error: result.error });
  }
  globalCloudSeeded = true;
  const stored = sessions.get(sess.token);
  if (stored) stored.cloudSeeded = true;
  return res.json({ ok: true, ...result });
});

// Manual refresh pull from Firestore
app.post('/api/cloud/sync', async (req, res) => {
  const sess = getSession(req);
  if (!sess) return res.status(401).json({ ok: false, error: 'Not authenticated' });
  if (sess.fromCookie && !isSameOriginRequest(req)) {
    return res.status(403).json({ ok: false, error: 'Forbidden cross-origin request' });
  }
  if (sess.authProvider !== 'firebase' || !sess.firebaseIdToken) {
    return res.status(400).json({ ok: false, error: 'Sign in with Google to sync with cloud storage.' });
  }
  const user = gasRuntime.getUserContext(sess.email);
  const pulled = await pullAllFromFirestore(sess.firebaseIdToken, { uid: sess.uid, email: sess.email }, user?.role || 'employee');
  if (!pulled.ok) {
    return res.status(500).json({ ok: false, error: 'Could not sync from cloud database.' });
  }
  gasRuntime.hydrateFromFirestore(pulled.sheets, pulled.props);
  return res.json({ ok: true, cloudSeeded: true });
});

app.get('/api/auth/me', (req, res) => {
  const sess = getSession(req);
  if (!sess) {
    return res.status(401).json({ ok: false, error: 'Not authenticated' });
  }
  const user = gasRuntime.getUserContext(sess.email);
  if (!user || !user.permissions || user.permissions.length === 0) {
    sessions.delete(sess.token);
    clearSessionCookie(res);
    return res.status(401).json({ ok: false, error: 'Session no longer valid' });
  }
  return res.json({
    ok: true,
    token: sess.token,
    remember: Boolean(sess.remember),
    cloudConnected: sess.authProvider === 'firebase',
    cloudSeeded: Boolean(sess.cloudSeeded || globalCloudSeeded),
    user
  });
});

app.post('/api/auth/logout', (req, res) => {
  const sess = getSession(req);
  if (sess && sess.fromCookie && !isSameOriginRequest(req)) {
    return res.status(403).json({ ok: false, error: 'Forbidden' });
  }
  if (sess) sessions.delete(sess.token);
  clearSessionCookie(res);
  return res.json({ ok: true });
});

// Protected file downloads (CSV exports, payslips, selfies)
app.get('/api/files/:id', (req, res) => {
  const sess = getSession(req);
  if (!sess) {
    return res.status(401).send('Sign in required to access this file.');
  }
  const file = gasRuntime.getFile(req.params.id);
  if (!file || file.trashed) {
    return res.status(404).send('File not found');
  }
  res.setHeader('Content-Type', file.contentType || 'application/octet-stream');
  if (file.contentType === 'text/csv' || file.name.endsWith('.csv')) {
    res.setHeader('Content-Disposition', `attachment; filename="${file.name.replace(/"/g, '')}"`);
  }
  return res.send(file.buffer);
});

// Protected RPC bridge for google.script.run.* calls
app.post('/api/rpc/:fnName', async (req, res) => {
  const { fnName } = req.params;
  if (BLOCKED_RPC.has(fnName)) {
    return res.status(403).json({ ok: false, error: 'Endpoint disabled. Use /api/auth routes.' });
  }

  const sess = getSession(req);
  if (!sess) {
    return res.status(401).json({ ok: false, error: 'Session expired. Please sign in again.' });
  }
  if (sess.fromCookie && !isSameOriginRequest(req)) {
    return res.status(403).json({ ok: false, error: 'Forbidden cross-origin request' });
  }

  const args = Array.isArray(req.body?.args) ? req.body.args : [];
  const shouldSyncCloud = sess.authProvider === 'firebase' && sess.firebaseIdToken && (sess.cloudSeeded || globalCloudSeeded);
  const beforeSnap = shouldSyncCloud ? gasRuntime.exportSnapshot() : null;
  try {
    const result = await gasRuntime.invoke(fnName, args, sess.email);
    let cloudSyncError = '';
    if (shouldSyncCloud && beforeSnap) {
      const afterSnap = gasRuntime.exportSnapshot();
      try {
        const syncRes = await syncSnapshotDiffToFirestore(sess.firebaseIdToken, sess.uid, beforeSnap, afterSnap);
        if (syncRes && !syncRes.ok) {
          const first = syncRes.errors?.[0];
          const isAuthErr = first && (first.status === 401 || String(first.error || '').includes('UNAUTHENTICATED'));
          cloudSyncError = isAuthErr
            ? 'Your Google session expired — changes were NOT saved to the cloud database. Please sign in with Google again.'
            : `Cloud save warning (${first?.sheet || 'database'}): ${first?.error || 'Could not save to database.'}`;
        }
      } catch (syncErr) {
        const msg = syncErr?.message || String(syncErr);
        console.warn(`[cloud sync after ${fnName}]`, msg);
        cloudSyncError = `Cloud save warning: ${msg}`;
      }
    }
    const payload = { ok: true, result: result === undefined ? null : result };
    if (cloudSyncError) payload.cloudSyncError = cloudSyncError;
    return res.json(payload);
  } catch (err) {
    console.error(`[RPC ${fnName}]`, err?.message || err);
    return res.status(400).json({ ok: false, error: err?.message || String(err) });
  }
});

// Handle PWA query routes (?manifest=1, ?sw=1, ?offline=1, ?icon=192)
app.get('/', (req, res, next) => {
  if (req.query.manifest === '1') {
    return res.type('application/json').json({
      name: '3HC Trading Business System',
      short_name: '3HC Workspace',
      description: 'Employee Management System and business operations workspace',
      start_url: '/',
      scope: '/',
      display: 'standalone',
      orientation: 'portrait',
      background_color: '#f4f6f9',
      theme_color: '#0f172a',
      icons: [
        { src: '/?icon=192', sizes: '192x192', type: 'image/svg+xml', purpose: 'any maskable' },
        { src: '/?icon=512', sizes: '512x512', type: 'image/svg+xml', purpose: 'any maskable' }
      ]
    });
  }
  if (req.query.sw === '1') {
    return res.type('application/javascript').send(
      "self.addEventListener('install',e=>{self.skipWaiting();});" +
      "self.addEventListener('activate',e=>{" +
      "e.waitUntil(caches.keys().then(keys=>Promise.all(keys.map(k=>caches.delete(k)))).then(()=>self.registration.unregister()));" +
      "});"
    );
  }
  if (req.query.offline === '1') {
    return res.type('text/html').send(
      '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>3HC Workspace — Offline</title>' +
      '<style>body{font-family:system-ui,sans-serif;background:#f4f6f9;margin:0;display:flex;align-items:center;justify-content:center;min-height:100vh;padding:20px;text-align:center}.box{background:#fff;padding:36px 28px;border-radius:12px;border:1px solid #e2e6ed;max-width:360px}h1{color:#0f172a;margin:0 0 10px;font-size:20px}p{color:#475569;font-size:14px;line-height:1.5}button{background:#1d4ed8;color:#fff;border:none;padding:11px 22px;border-radius:8px;font-size:14px;font-weight:600;margin-top:16px;cursor:pointer}</style></head>' +
      '<body><div class="box"><h1>You are offline</h1><p>3HC Trading Workspace needs an internet connection. Check your network and try again.</p><button onclick="location.reload()">Retry</button></div></body></html>'
    );
  }
  if (req.query.icon) {
    const size = Math.min(Math.max(Number(req.query.icon) || 192, 32), 1024);
    return res.type('image/svg+xml').send(
      `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 512 512">` +
      `<rect width="512" height="512" rx="96" fill="#0f172a"/>` +
      `<text x="50%" y="52%" dominant-baseline="middle" text-anchor="middle" font-family="system-ui,sans-serif" font-size="168" font-weight="800" letter-spacing="-6" fill="#ffffff">3HC</text>` +
      `</svg>`
    );
  }
  return next();
});

// Fast static caching for assets/images, no-cache for HTML shell & modules
app.use('/assets', express.static(path.join(PUBLIC_DIR, 'assets'), { maxAge: '7d' }));
app.use(express.static(PUBLIC_DIR, { maxAge: 0, etag: true }));

app.get('*', (_req, res) => {
  res.sendFile(path.join(PUBLIC_DIR, 'index.html'));
});

const server = app.listen(PORT, '0.0.0.0', () => {
  console.log(`3HC Trading Business System running at http://0.0.0.0:${PORT}`);
});

const shutdown = () => {
  server.close(() => process.exit(0));
  setTimeout(() => process.exit(0), 2000).unref();
};
process.on('SIGTERM', shutdown);
process.on('SIGINT', shutdown);

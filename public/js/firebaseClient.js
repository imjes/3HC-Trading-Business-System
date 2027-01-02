import { initializeApp } from 'https://www.gstatic.com/firebasejs/11.4.0/firebase-app.js';
import {
  getAuth,
  signInWithEmailAndPassword,
  createUserWithEmailAndPassword,
  sendEmailVerification,
  sendPasswordResetEmail,
  signOut,
  onIdTokenChanged
} from 'https://www.gstatic.com/firebasejs/11.4.0/firebase-auth.js';
import {
  getFirestore,
  doc,
  getDocFromServer
} from 'https://www.gstatic.com/firebasejs/11.4.0/firebase-firestore.js';

export const OperationType = Object.freeze({
  CREATE: 'create',
  UPDATE: 'update',
  DELETE: 'delete',
  LIST: 'list',
  GET: 'get',
  WRITE: 'write'
});

let app = null;
let auth = null;
let db = null;
let config = null;
let initPromise = null;
let currentUser = null;
let lastPushedToken = '';

export function handleFirestoreError(error, operationType, path) {
  const user = auth?.currentUser || null;
  const errInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: user?.uid || null,
      email: user?.email || null,
      emailVerified: Boolean(user?.emailVerified),
      isAnonymous: Boolean(user?.isAnonymous),
      tenantId: user?.tenantId || null,
      providerInfo: (user?.providerData || []).map((p) => ({
        providerId: p.providerId,
        displayName: p.displayName,
        email: p.email
      }))
    },
    operationType,
    path
  };
  console.error('Firestore Error:', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

async function testConnection() {
  if (!db) return;
  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error);
    if (msg.includes('the client is offline') || msg.includes('Failed to get document because the client is offline')) {
      console.error('Please check your Firebase configuration.');
    }
    // Permission denials are expected when the rules lock down /test/connection.
  }
}

async function syncTokenToServer(user) {
  if (!user) return;
  try {
    const idToken = await user.getIdToken();
    if (!idToken || idToken === lastPushedToken) return;
    lastPushedToken = idToken;
    const headers = { 'Content-Type': 'application/json', 'X-Requested-With': 'XMLHttpRequest' };
    if (window.__authToken) {
      headers.Authorization = 'Bearer ' + window.__authToken;
    }
    await fetch('/api/auth/refresh-token', {
      method: 'POST',
      credentials: 'include',
      headers,
      body: JSON.stringify({ idToken })
    }).catch(() => {});
  } catch {
    // Best-effort refresh; server will prompt sign-in if expired.
  }
}

export function initFirebaseClient() {
  if (initPromise) return initPromise;
  initPromise = (async () => {
    const res = await fetch('/firebase-applet-config.json', { cache: 'no-store' });
    if (!res.ok) {
      throw new Error('Unable to load Firebase configuration.');
    }
    config = await res.json();
    app = initializeApp(config);
    auth = getAuth(app);
    // Pass the provisioned firestoreDatabaseId explicitly (never default).
    db = getFirestore(app, config.firestoreDatabaseId);

    onIdTokenChanged(auth, (user) => {
      currentUser = user || null;
      if (user && user.emailVerified && window.__cloudConnected) {
        syncTokenToServer(user);
      }
      window.dispatchEvent(new CustomEvent('firebase-auth-state', { detail: { user: currentUser } }));
    });

    testConnection().catch(() => {});
    return { app, auth, db, config };
  })();
  return initPromise;
}

export async function getFreshIdToken(forceRefresh = false) {
  await initFirebaseClient();
  if (!auth.currentUser) return '';
  const token = await auth.currentUser.getIdToken(forceRefresh);
  lastPushedToken = token;
  return token;
}

export async function signOutFirebase() {
  try {
    await initFirebaseClient();
    lastPushedToken = '';
    if (auth.currentUser) {
      await signOut(auth);
    }
  } catch {
    // Ignore sign-out errors if user was signed in locally only.
  }
}

export async function syncTokenNow() {
  try {
    await initFirebaseClient();
    if (!auth.currentUser) return false;
    lastPushedToken = '';
    await syncTokenToServer(auth.currentUser);
    return true;
  } catch {
    return false;
  }
}

export function mapFirebaseAuthError(err) {
  const code = String(err?.code || '');
  switch (code) {
    case 'auth/operation-not-allowed':
      return "Email/Password sign-in isn't enabled in Firebase Console yet. Open Authentication → Sign-in method → Email/Password and enable it.";
    case 'auth/invalid-credential':
    case 'auth/wrong-password':
    case 'auth/user-not-found':
      return 'Incorrect email or password. If this is your first time signing in with cloud sync, click "Create an account" below using your work email.';
    case 'auth/email-already-in-use':
      return 'An account with this work email already exists. Switch to "Sign in" or use "Forgot password?" to reset it.';
    case 'auth/weak-password':
      return 'Please choose a stronger password (at least 6 characters).';
    case 'auth/invalid-email':
      return 'Please enter a valid work email address.';
    case 'auth/user-disabled':
      return 'This account has been disabled. Contact your workspace administrator.';
    case 'auth/too-many-requests':
      return 'Too many attempts. Please wait a few minutes and try again.';
    case 'auth/network-request-failed':
      return 'Network error while connecting to authentication service. Check your connection and try again.';
    default:
      return err && err.message ? err.message : 'Authentication failed. Please try again.';
  }
}

export async function signInWithEmail(email, password) {
  await initFirebaseClient();
  const cleanEmail = String(email || '').trim();
  const credential = await signInWithEmailAndPassword(auth, cleanEmail, String(password || ''));
  const user = credential.user;
  if (!user.emailVerified) {
    lastPushedToken = '';
    return { user, idToken: '', emailVerified: false };
  }
  const idToken = await user.getIdToken(true);
  lastPushedToken = idToken;
  return { user, idToken, emailVerified: true };
}

export async function signUpWithEmail(email, password) {
  await initFirebaseClient();
  const cleanEmail = String(email || '').trim();
  const credential = await createUserWithEmailAndPassword(auth, cleanEmail, String(password || ''));
  const user = credential.user;
  let verificationSent = false;
  if (!user.emailVerified) {
    try {
      await sendEmailVerification(user);
      verificationSent = true;
    } catch {
      verificationSent = false;
    }
  }
  lastPushedToken = '';
  return { user, emailVerified: Boolean(user.emailVerified), verificationSent };
}

export async function resendVerificationEmail() {
  await initFirebaseClient();
  if (!auth.currentUser) {
    throw new Error('Sign in with your email and password first so we can resend the verification link.');
  }
  if (auth.currentUser.emailVerified) {
    return { alreadyVerified: true };
  }
  await sendEmailVerification(auth.currentUser);
  return { alreadyVerified: false, sent: true };
}

export async function resetPassword(email) {
  await initFirebaseClient();
  const cleanEmail = String(email || '').trim();
  if (!cleanEmail) {
    throw new Error('Enter your work email address first, then click "Forgot password?".');
  }
  await sendPasswordResetEmail(auth, cleanEmail);
  return { ok: true };
}

window.firebaseAuthClient = {
  init: initFirebaseClient,
  signInWithEmail,
  signUpWithEmail,
  resendVerificationEmail,
  resetPassword,
  mapAuthError: mapFirebaseAuthError,
  signOut: signOutFirebase,
  getFreshIdToken,
  syncTokenNow,
  getCurrentUser: () => currentUser,
  isReady: () => Boolean(auth && db),
  OperationType,
  handleFirestoreError
};

// Warm up Firebase silently on load.
initFirebaseClient().catch((err) => {
  console.warn('[firebaseClient] Init skipped:', err?.message || err);
});

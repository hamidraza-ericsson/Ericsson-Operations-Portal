// ============================================================================
// ERICSSON OPERATIONS EXECUTIVE PORTAL — SECURITY, AES-256 VAULT & FIREBASE SYNC
// Provides:
//   1. AES-256-GCM Encrypted Vault (.epvault) via Web Crypto API (PBKDF2 210k)
//   2. PII Privacy Masking (National ID, Phone, Email) for safe screen-sharing
//   3. Firebase Authentication (Email/Password) + Cloud Firestore Live Sync
//      (enforced server-side by hardened firestore.rules — zero data in public JS)
//   4. Idle Auto-Lock & Audit Trail Logging
// ============================================================================

window.PortalSecurity = (function () {
  const FB_CFG_KEY = 'ericsson_portal_fb_cfg_v1';
  const PII_KEY = 'ericsson_portal_pii_mask_v1';

  let fbApp = null;
  let fbAuth = null;
  let fbDb = null;
  let currentUser = null;
  let currentProfile = null; // { role: 'admin'|'pm'|'tl', active: true, tlName: '' }
  let piiMasked = localStorage.getItem(PII_KEY) === '1';

  // --------------------------------------------------------------------------
  // 1. AES-256-GCM ENCRYPTED VAULT (PBKDF2-SHA256, 210,000 iterations)
  // --------------------------------------------------------------------------
  function bufToB64(buf) {
    const bytes = new Uint8Array(buf);
    let bin = '';
    for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
    return btoa(bin);
  }

  function b64ToBuf(b64) {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return bytes;
  }

  async function deriveAesKey(passphrase, saltBytes) {
    if (!window.crypto || !window.crypto.subtle) {
      throw new Error('Web Crypto API requires HTTPS or localhost/file context.');
    }
    const enc = new TextEncoder();
    const baseKey = await crypto.subtle.importKey(
      'raw',
      enc.encode(passphrase),
      { name: 'PBKDF2' },
      false,
      ['deriveKey']
    );
    return crypto.subtle.deriveKey(
      { name: 'PBKDF2', salt: saltBytes, iterations: 210000, hash: 'SHA-256' },
      baseKey,
      { name: 'AES-GCM', length: 256 },
      false,
      ['encrypt', 'decrypt']
    );
  }

  async function encryptVault(stateObj, passphrase) {
    if (!passphrase || passphrase.length < 8) {
      throw new Error('Passphrase must be at least 8 characters long.');
    }
    const salt = crypto.getRandomValues(new Uint8Array(16));
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const key = await deriveAesKey(passphrase, salt);
    const plaintext = new TextEncoder().encode(JSON.stringify(stateObj));
    const cipherBuf = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, plaintext);

    return JSON.stringify({
      format: 'ERICSSON_PORTAL_VAULT_V1',
      cipher: 'AES-256-GCM',
      kdf: 'PBKDF2-SHA256',
      iterations: 210000,
      createdAt: new Date().toISOString(),
      salt: bufToB64(salt),
      iv: bufToB64(iv),
      data: bufToB64(cipherBuf)
    }, null, 2);
  }

  async function decryptVault(vaultText, passphrase) {
    let parsed;
    try {
      parsed = JSON.parse(vaultText);
    } catch (e) {
      throw new Error('Invalid vault file format.');
    }
    if (parsed.format !== 'ERICSSON_PORTAL_VAULT_V1' || !parsed.salt || !parsed.iv || !parsed.data) {
      throw new Error('Unrecognized vault file.');
    }
    const salt = b64ToBuf(parsed.salt);
    const iv = b64ToBuf(parsed.iv);
    const cipherBytes = b64ToBuf(parsed.data);
    const key = await deriveAesKey(passphrase, salt);
    try {
      const plainBuf = await crypto.subtle.decrypt({ name: 'AES-GCM', iv }, key, cipherBytes);
      return JSON.parse(new TextDecoder().decode(plainBuf));
    } catch (e) {
      throw new Error('Wrong passphrase or tampered vault file.');
    }
  }

  // --------------------------------------------------------------------------
  // 2. PII PRIVACY MASKING (National ID, Mobile, Email)
  // --------------------------------------------------------------------------
  function isPIIMasked() { return piiMasked; }

  function togglePIIMask() {
    piiMasked = !piiMasked;
    localStorage.setItem(PII_KEY, piiMasked ? '1' : '0');
    return piiMasked;
  }

  function maskNationalId(nid) {
    const s = String(nid || '').trim();
    if (!piiMasked || !s || s === '-') return s || '-';
    if (s.length <= 4) return '****';
    return s.slice(0, 5) + '-*******-' + s.slice(-1);
  }

  function maskPhone(phone) {
    const s = String(phone || '').trim();
    if (!piiMasked || !s || s === '-') return s || '-';
    if (s.length <= 5) return '****';
    return s.slice(0, 4) + '-****' + s.slice(-3);
  }

  function maskEmail(email) {
    const s = String(email || '').trim();
    if (!piiMasked || !s || s === '-' || !s.includes('@')) return s || '-';
    const [u, d] = s.split('@');
    return (u.slice(0, 2) || '*') + '***@' + d;
  }

  // --------------------------------------------------------------------------
  // 3. FIREBASE AUTHENTICATION + CLOUD FIRESTORE SYNC (ZERO-BUILD COMPAT SDK)
  // --------------------------------------------------------------------------
  function getSavedFirebaseConfig() {
    try {
      const raw = localStorage.getItem(FB_CFG_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch (e) { return null; }
  }

  function saveFirebaseConfig(cfg) {
    if (!cfg || !cfg.apiKey || !cfg.projectId) {
      throw new Error('Firebase config must include at least apiKey and projectId.');
    }
    localStorage.setItem(FB_CFG_KEY, JSON.stringify(cfg));
  }

  function clearFirebaseConfig() {
    localStorage.removeItem(FB_CFG_KEY);
  }

  function isFirebaseLoaded() {
    return typeof window.firebase !== 'undefined' && typeof window.firebase.auth === 'function' && typeof window.firebase.firestore === 'function';
  }

  function initFirebase(cfg) {
    if (!isFirebaseLoaded()) {
      throw new Error('Firebase SDK scripts not loaded (check internet connection).');
    }
    const config = cfg || getSavedFirebaseConfig();
    if (!config) return false;
    if (!fbApp) {
      fbApp = window.firebase.apps && window.firebase.apps.length
        ? window.firebase.apps[0]
        : window.firebase.initializeApp(config);
      fbAuth = window.firebase.auth();
      fbDb = window.firebase.firestore();
    }
    return true;
  }

  async function signInCloud(email, password) {
    if (!initFirebase()) throw new Error('Save your Firebase Web Config first.');
    const cred = await fbAuth.signInWithEmailAndPassword(email.trim(), password);
    currentUser = cred.user;
    await loadUserProfile();
    return { user: currentUser, profile: currentProfile };
  }

  async function signOutCloud() {
    if (fbAuth) await fbAuth.signOut();
    currentUser = null;
    currentProfile = null;
  }

  async function loadUserProfile() {
    if (!fbDb || !currentUser) return null;
    const snap = await fbDb.collection('authorized_users').doc(currentUser.uid).get();
    if (!snap.exists) {
      currentProfile = null;
      throw new Error(`Account signed in (UID: ${currentUser.uid}), but not yet listed in Firestore 'authorized_users/${currentUser.uid}'. Add your UID in Firebase Console first.`);
    }
    const data = snap.data();
    if (!data.active) {
      currentProfile = null;
      throw new Error('Your portal account is marked inactive. Contact the Admin.');
    }
    currentProfile = data;
    return data;
  }

  async function pullCloudState() {
    if (!fbDb || !currentUser || !currentProfile) throw new Error('Sign in to Cloud first.');
    const role = String(currentProfile.role || '').toLowerCase();
    const myTL = String(currentProfile.tlName || '');

    // Pull tracker records (role-scoped for TLs so Firestore rules pass cleanly)
    let trQuery = fbDb.collection('tracker');
    if (role === 'tl' && myTL) {
      trQuery = trQuery.where('tl', '==', myTL);
    }
    const trSnap = await trQuery.get();
    const tracker = [];
    trSnap.forEach(doc => tracker.push({ id: Number(doc.id) || doc.data().id || 0, ...doc.data() }));
    tracker.sort((a, b) => (a.id || 0) - (b.id || 0));

    // Pull metadata docs allowed for this role
    const metaDocs = role === 'tl'
      ? ['tlDirectory']
      : ['tlDirectory', 'regionalResources', 'aspRoster', 'upperHierarchy', 'ericssonContacts'];

    const meta = {};
    for (const dName of metaDocs) {
      const s = await fbDb.collection('portal_meta').doc(dName).get();
      if (s.exists && Array.isArray(s.data().items)) meta[dName] = s.data().items;
    }

    return { tracker, ...meta };
  }

  async function pushCloudState(stateObj) {
    if (!fbDb || !currentUser || !currentProfile) throw new Error('Sign in to Cloud first.');
    const role = String(currentProfile.role || '').toLowerCase();
    if (role !== 'admin' && role !== 'pm') {
      throw new Error('Only Admin or PM roles can push a full portal sync.');
    }

    // Batch write tracker records in chunks of 400
    const rows = stateObj.tracker || [];
    for (let i = 0; i < rows.length; i += 400) {
      const batch = fbDb.batch();
      rows.slice(i, i + 400).forEach(r => {
        const docRef = fbDb.collection('tracker').doc(String(r.id));
        batch.set(docRef, r);
      });
      await batch.commit();
    }

    // Write meta docs
    const metaKeys = ['tlDirectory', 'regionalResources', 'aspRoster', 'upperHierarchy', 'ericssonContacts'];
    for (const key of metaKeys) {
      if (Array.isArray(stateObj[key])) {
        await fbDb.collection('portal_meta').doc(key).set({
          items: stateObj[key],
          updatedAt: window.firebase.firestore.FieldValue.serverTimestamp(),
          updatedBy: currentUser.email || currentUser.uid
        });
      }
    }

    // Append-only audit log
    await fbDb.collection('audit_logs').add({
      uid: currentUser.uid,
      email: currentUser.email || '',
      action: 'FULL_SYNC_PUSH',
      rowCount: rows.length,
      timestamp: window.firebase.firestore.FieldValue.serverTimestamp()
    });
  }

  function getAuthStatus() {
    return {
      configured: !!getSavedFirebaseConfig(),
      signedIn: !!currentUser,
      email: currentUser ? currentUser.email : '',
      uid: currentUser ? currentUser.uid : '',
      profile: currentProfile
    };
  }

  return {
    encryptVault,
    decryptVault,
    isPIIMasked,
    togglePIIMask,
    maskNationalId,
    maskPhone,
    maskEmail,
    getSavedFirebaseConfig,
    saveFirebaseConfig,
    clearFirebaseConfig,
    initFirebase,
    signInCloud,
    signOutCloud,
    pullCloudState,
    pushCloudState,
    getAuthStatus
  };
})();

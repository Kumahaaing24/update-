import { initializeApp } from 'firebase/app';
import {
  getAuth,
  GoogleAuthProvider,
  signInAnonymously,
  type User,
} from 'firebase/auth';
import {
  doc,
  getDocFromServer,
  getFirestore,
  initializeFirestore,
  persistentLocalCache,
  persistentMultipleTabManager,
  persistentSingleTabManager,
  type Firestore,
} from 'firebase/firestore';
import firebaseConfig from '../firebase-applet-config.json';

export const BOOTSTRAP_ADMIN_EMAIL = 'aing.kumah4@gmail.com';

const PLACEHOLDER_TOKENS = [
  'remixed',
  'your-',
  'your_',
  'placeholder',
  'changeme',
  'replace-me',
  'replace_me',
  'example',
  'todo',
];

function isPlaceholderValue(val: unknown): boolean {
  const s = String(val ?? '').trim().toLowerCase();
  if (!s) return true;
  return PLACEHOLDER_TOKENS.some((tok) => s.includes(tok));
}

function validateFirebaseConfig(cfg: Record<string, unknown>): {
  configured: boolean;
  issue: string | null;
} {
  if (!cfg || typeof cfg !== 'object') {
    return {
      configured: false,
      issue:
        'Konfigurasi Firebase (firebase-applet-config.json) belum tersedia. Aplikasi tetap bisa dipakai dalam Mode Lokal, atau hubungkan proyek Firebase terlebih dahulu untuk sinkronisasi cloud.',
    };
  }
  const missing: string[] = [];
  if (isPlaceholderValue(cfg.apiKey)) missing.push('apiKey');
  if (isPlaceholderValue(cfg.projectId)) missing.push('projectId');
  if (isPlaceholderValue(cfg.authDomain)) missing.push('authDomain');

  if (missing.length > 0) {
    return {
      configured: false,
      issue: `Konfigurasi Firebase belum aktif (${missing.join(', ')} kosong/placeholder). Hubungkan proyek Firebase di AI Studio / Firebase Console atau lanjutkan dengan Mode Lokal.`,
    };
  }
  return { configured: true, issue: null };
}

const configCheck = validateFirebaseConfig(
  firebaseConfig as Record<string, unknown>
);
export const isFirebaseConfigured = configCheck.configured;
export const firebaseConfigIssue = configCheck.issue;

const safeFirebaseConfig = isFirebaseConfigured
  ? firebaseConfig
  : {
      projectId: 'mybranch-local-fallback',
      appId: '1:000000000000:web:0000000000000000000000',
      apiKey: 'AIzaSyLocalFallbackPlaceholderKey00000000',
      authDomain: 'localhost',
      firestoreDatabaseId: '(default)',
      storageBucket: '',
      messagingSenderId: '000000000000',
      measurementId: '',
    };

const app = initializeApp(safeFirebaseConfig);

function createResilientFirestore(): Firestore {
  const databaseId =
    safeFirebaseConfig.firestoreDatabaseId || '(default)';
  if (!isFirebaseConfigured) {
    return getFirestore(app, databaseId);
  }
  try {
    return initializeFirestore(
      app,
      {
        localCache: persistentLocalCache({
          tabManager: persistentMultipleTabManager(),
        }),
      },
      databaseId
    );
  } catch {
    try {
      return initializeFirestore(
        app,
        {
          localCache: persistentLocalCache({
            tabManager: persistentSingleTabManager(undefined),
          }),
        },
        databaseId
      );
    } catch {
      return getFirestore(app, databaseId);
    }
  }
}

export const db = createResilientFirestore();
export const auth = getAuth(app);
export const googleProvider = new GoogleAuthProvider();
googleProvider.setCustomParameters({ prompt: 'select_account' });

export interface ClassifiedFirebaseAuthError {
  code: string;
  title: string;
  message: string;
  isConfigOrDomainIssue: boolean;
  isCancelled: boolean;
}

export function classifyFirebaseAuthError(
  error: unknown
): ClassifiedFirebaseAuthError {
  if (!isFirebaseConfigured) {
    return {
      code: 'app/firebase-not-configured',
      title: 'Firebase Belum Terhubung',
      message:
        firebaseConfigIssue ||
        'Konfigurasi Firebase belum aktif. Anda tetap dapat masuk menggunakan Email yang didaftarkan (Mode Lokal).',
      isConfigOrDomainIssue: true,
      isCancelled: false,
    };
  }

  const rawCode =
    typeof error === 'object' &&
    error !== null &&
    'code' in error &&
    typeof (error as { code?: unknown }).code === 'string'
      ? (error as { code: string }).code.trim()
      : '';
  const rawMsg =
    error instanceof Error ? error.message : String(error ?? '');
  const lowerMsg = rawMsg.toLowerCase();
  const host =
    typeof window !== 'undefined' && window.location?.hostname
      ? window.location.hostname
      : 'domain aplikasi ini';

  if (
    rawCode === 'auth/popup-closed-by-user' ||
    rawCode === 'auth/cancelled-popup-request'
  ) {
    return {
      code: rawCode,
      title: 'Login Google Dibatalkan',
      message:
        'Jendela pilih akun Google ditutup sebelum selesai. Klik lagi untuk menghubungkan akun Google Anda.',
      isConfigOrDomainIssue: false,
      isCancelled: true,
    };
  }

  if (
    rawCode === 'auth/unauthorized-domain' ||
    lowerMsg.includes('unauthorized-domain') ||
    lowerMsg.includes('unauthorized domain')
  ) {
    return {
      code: rawCode || 'auth/unauthorized-domain',
      title: 'Domain Belum Diizinkan di Firebase',
      message: `Domain "${host}" belum ditambahkan ke Authorized Domains di Firebase Console (Authentication → Settings). Anda tetap bisa lanjut login dengan Email Pemilik / Staf di bawah agar aplikasi tidak terkunci.`,
      isConfigOrDomainIssue: true,
      isCancelled: false,
    };
  }

  if (
    rawCode === 'auth/operation-not-allowed' ||
    lowerMsg.includes('operation-not-allowed')
  ) {
    return {
      code: rawCode || 'auth/operation-not-allowed',
      title: 'Login Google Belum Diaktifkan di Firebase',
      message:
        'Metode Sign-in Google belum diaktifkan pada Firebase Console (Authentication → Sign-in method → Google). Anda tetap bisa masuk dengan Email terdaftar (Mode Lokal) sementara waktu.',
      isConfigOrDomainIssue: true,
      isCancelled: false,
    };
  }

  if (
    rawCode === 'auth/invalid-api-key' ||
    rawCode === 'auth/configuration-not-found' ||
    rawCode === 'auth/project-not-found' ||
    rawCode === 'auth/app-not-authorized' ||
    rawCode === 'auth/api-key-not-valid.-please-pass-a-valid-api-key.' ||
    lowerMsg.includes('api-key-not-valid') ||
    lowerMsg.includes('configuration-not-found')
  ) {
    return {
      code: rawCode || 'auth/configuration-not-found',
      title: 'Konfigurasi Firebase Belum Aktif',
      message:
        'Layanan Firebase Auth pada proyek ini belum siap atau API key tidak cocok. Periksa koneksi Firebase Anda, atau lanjutkan login menggunakan Email terdaftar (Mode Lokal).',
      isConfigOrDomainIssue: true,
      isCancelled: false,
    };
  }

  if (
    rawCode === 'auth/popup-blocked' ||
    lowerMsg.includes('popup-blocked') ||
    lowerMsg.includes('unable to open')
  ) {
    return {
      code: rawCode || 'auth/popup-blocked',
      title: 'Popup Login Google Diblokir',
      message:
        'Browser atau WebView APK memblokir popup Google Sign-In. Izinkan popup, atau gunakan kolom Email (Mode Lokal) di bawah untuk tetap bisa masuk.',
      isConfigOrDomainIssue: true,
      isCancelled: false,
    };
  }

  if (
    rawCode === 'auth/network-request-failed' ||
    rawCode === 'auth/internal-error' ||
    lowerMsg.includes('network-request-failed') ||
    (typeof navigator !== 'undefined' && !navigator.onLine)
  ) {
    return {
      code: rawCode || 'auth/network-request-failed',
      title: 'Koneksi ke Layanan Google Terganggu',
      message:
        'Tidak dapat menghubungi server Google/Firebase saat ini. Periksa koneksi internet, atau gunakan Email terdaftar (Mode Lokal) untuk tetap masuk.',
      isConfigOrDomainIssue: true,
      isCancelled: false,
    };
  }

  return {
    code: rawCode || 'auth/unknown',
    title: 'Gagal Menghubungkan Akun Google',
    message:
      'Login Google belum berhasil diproses. Pastikan popup tidak diblokir dan layanan Firebase aktif, atau gunakan Email terdaftar (Mode Lokal) di bawah.',
    isConfigOrDomainIssue: true,
    isCancelled: false,
  };
}

let pendingAuthEnsurePromise: Promise<User | null> | null = null;

export async function ensureFirebaseAuth(options?: {
  forceRefreshToken?: boolean;
  allowAnonymous?: boolean;
}): Promise<User | null> {
  if (!isFirebaseConfigured) {
    return null;
  }

  const allowAnonymous = options?.allowAnonymous ?? true;
  const forceRefreshToken = options?.forceRefreshToken ?? false;

  // Saat perangkat sedang offline (mode pesawat), jangan blokir / paksa panggilan jaringan Auth
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return auth.currentUser;
  }

  if (pendingAuthEnsurePromise && !forceRefreshToken) {
    return pendingAuthEnsurePromise;
  }

  const run = async (): Promise<User | null> => {
    try {
      if (typeof auth.authStateReady === 'function') {
        await auth.authStateReady();
      }
    } catch {
      // Ignore authStateReady errors and inspect currentUser directly
    }

    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      return auth.currentUser;
    }

    let current = auth.currentUser;
    if (current) {
      try {
        await current.getIdToken(forceRefreshToken);
        return current;
      } catch {
        if (typeof navigator !== 'undefined' && !navigator.onLine) {
          return auth.currentUser;
        }
        try {
          await current.getIdToken(true);
          return current;
        } catch {
          // Keep current user reference if offline token refresh failed
          if (auth.currentUser) return auth.currentUser;
        }
      }
    }

    if (!current && allowAnonymous) {
      if (typeof navigator !== 'undefined' && !navigator.onLine) {
        return auth.currentUser;
      }
      try {
        const cred = await signInAnonymously(auth);
        current = cred.user;
        try {
          await current.getIdToken(false);
        } catch {
          // ignore token pre-warm error
        }
        return current;
      } catch (err) {
        console.warn('[Firebase Auth] signInAnonymously gagal:', err);
        return auth.currentUser;
      }
    }

    return current;
  };

  const promise = run().finally(() => {
    if (pendingAuthEnsurePromise === promise) {
      pendingAuthEnsurePromise = null;
    }
  });
  pendingAuthEnsurePromise = promise;
  return promise;
}

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  code?: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

export interface DecoratedFirestoreError extends Error {
  code?: string;
  firebaseMessage?: string;
  firestorePath?: string | null;
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  const firebaseCode =
    typeof error === 'object' &&
    error !== null &&
    'code' in error &&
    typeof (error as { code?: unknown }).code === 'string'
      ? (error as { code: string }).code
      : '';
  const rawMessage = error instanceof Error ? error.message : String(error);

  const errInfo: FirestoreErrorInfo = {
    error: rawMessage,
    ...(firebaseCode ? { code: firebaseCode } : {}),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo:
        auth.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email,
        })) || [],
    },
    operationType,
    path,
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  const wrapped = new Error(JSON.stringify(errInfo)) as DecoratedFirestoreError;
  if (firebaseCode) {
    wrapped.code = firebaseCode;
  }
  wrapped.firebaseMessage = rawMessage;
  wrapped.firestorePath = path;
  throw wrapped;
}

export interface ExtractedFirebaseErrorDetails {
  code: string;
  message: string;
  path: string;
  summary: string;
}

export function extractFirebaseErrorDetails(
  error: unknown
): ExtractedFirebaseErrorDetails {
  if (!error) {
    return {
      code: '',
      message: 'Terjadi kesalahan tidak diketahui.',
      path: '',
      summary: 'Terjadi kesalahan tidak diketahui.',
    };
  }

  const errObj = error as Partial<DecoratedFirestoreError> & {
    code?: unknown;
    message?: unknown;
  };
  let code = typeof errObj.code === 'string' ? errObj.code.trim() : '';
  let message =
    typeof errObj.firebaseMessage === 'string'
      ? errObj.firebaseMessage.trim()
      : error instanceof Error
      ? error.message.trim()
      : String(error).trim();
  let path =
    typeof errObj.firestorePath === 'string' ? errObj.firestorePath.trim() : '';

  if (message.startsWith('{') && message.endsWith('}')) {
    try {
      const parsed = JSON.parse(message) as Partial<FirestoreErrorInfo>;
      if (typeof parsed.error === 'string' && parsed.error.trim()) {
        message = parsed.error.trim();
      }
      if (!code && typeof parsed.code === 'string' && parsed.code.trim()) {
        code = parsed.code.trim();
      }
      if (!path && typeof parsed.path === 'string' && parsed.path.trim()) {
        path = parsed.path.trim();
      }
    } catch {
      // keep raw message if not JSON
    }
  }

  const cleanMessage =
    message || 'Gagal menulis data ke Firebase Firestore.';
  const codePrefix = code ? `[${code}] ` : '';
  const pathSuffix = path ? ` (${path})` : '';
  const summary = `${codePrefix}${cleanMessage}${pathSuffix}`;

  return {
    code,
    message: cleanMessage,
    path,
    summary,
  };
}

export function formatFirebaseErrorForDisplay(error: unknown): string {
  return extractFirebaseErrorDetails(error).summary;
}

export async function testConnection(): Promise<void> {
  if (!isFirebaseConfigured) {
    return;
  }
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return;
  }
  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
  } catch (error) {
    if (
      error instanceof Error &&
      error.message.includes('the client is offline')
    ) {
      console.warn('Firestore berjalan dalam mode offline.');
    }
  }
}

void testConnection();

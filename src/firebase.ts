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

const app = initializeApp(firebaseConfig);

function createResilientFirestore(): Firestore {
  try {
    return initializeFirestore(
      app,
      {
        localCache: persistentLocalCache({
          tabManager: persistentMultipleTabManager(),
        }),
      },
      firebaseConfig.firestoreDatabaseId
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
        firebaseConfig.firestoreDatabaseId
      );
    } catch {
      return getFirestore(app, firebaseConfig.firestoreDatabaseId);
    }
  }
}

export const db = createResilientFirestore();
export const auth = getAuth(app);
export const googleProvider = new GoogleAuthProvider();
googleProvider.setCustomParameters({ prompt: 'select_account' });

let pendingAuthEnsurePromise: Promise<User | null> | null = null;

export async function ensureFirebaseAuth(options?: {
  forceRefreshToken?: boolean;
  allowAnonymous?: boolean;
}): Promise<User | null> {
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

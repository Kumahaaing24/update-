export interface BackgroundReportSyncConfig {
  projectId: string;
  firestoreDatabaseId: string;
  idToken: string;
  uid: string;
  staffFilterName: string | null;
  userDisplayName?: string;
  notifyDueReminder: boolean;
  browserPermissionGranted: boolean;
  lastShareRevision: number;
  lastUploadedAt: string;
  lastNotifiedSignature?: string;
  updatedAtMs: number;
}

export const BG_SYNC_DB_NAME = 'mybranch_bg_sync_db';
export const BG_SYNC_STORE_NAME = 'config';
export const BG_SYNC_CONFIG_KEY = 'active';
export const BG_PERIODIC_SYNC_TAG = 'mybranch-report-check';
export const BG_ONE_OFF_SYNC_TAG = 'mybranch-report-sync';

function openBgSyncDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === 'undefined') return Promise.resolve(null);
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(BG_SYNC_DB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(BG_SYNC_STORE_NAME)) {
          db.createObjectStore(BG_SYNC_STORE_NAME);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function readBackgroundSyncConfig(): Promise<BackgroundReportSyncConfig | null> {
  const db = await openBgSyncDb();
  if (!db) return null;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(BG_SYNC_STORE_NAME, 'readonly');
      const store = tx.objectStore(BG_SYNC_STORE_NAME);
      const req = store.get(BG_SYNC_CONFIG_KEY);
      req.onsuccess = () => {
        resolve((req.result as BackgroundReportSyncConfig | undefined) || null);
      };
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function saveBackgroundSyncConfig(
  patch: Partial<BackgroundReportSyncConfig>
): Promise<void> {
  const db = await openBgSyncDb();
  if (!db) return;
  const existing = await readBackgroundSyncConfig();
  const next: BackgroundReportSyncConfig = {
    projectId: patch.projectId ?? existing?.projectId ?? '',
    firestoreDatabaseId:
      patch.firestoreDatabaseId ?? existing?.firestoreDatabaseId ?? '',
    idToken: patch.idToken ?? existing?.idToken ?? '',
    uid: patch.uid ?? existing?.uid ?? '',
    staffFilterName:
      patch.staffFilterName !== undefined
        ? patch.staffFilterName
        : existing?.staffFilterName ?? null,
    userDisplayName:
      patch.userDisplayName !== undefined
        ? patch.userDisplayName
        : existing?.userDisplayName ?? '',
    notifyDueReminder:
      patch.notifyDueReminder ?? existing?.notifyDueReminder ?? true,
    browserPermissionGranted:
      patch.browserPermissionGranted ??
      existing?.browserPermissionGranted ??
      false,
    lastShareRevision:
      patch.lastShareRevision ?? existing?.lastShareRevision ?? 0,
    lastUploadedAt: patch.lastUploadedAt ?? existing?.lastUploadedAt ?? '',
    lastNotifiedSignature:
      patch.lastNotifiedSignature !== undefined
        ? patch.lastNotifiedSignature
        : existing?.lastNotifiedSignature,
    updatedAtMs: Date.now(),
  };

  await new Promise<void>((resolve) => {
    try {
      const tx = db.transaction(BG_SYNC_STORE_NAME, 'readwrite');
      const store = tx.objectStore(BG_SYNC_STORE_NAME);
      store.put(next, BG_SYNC_CONFIG_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    } catch {
      resolve();
    }
  });

  if (typeof navigator !== 'undefined' && 'serviceWorker' in navigator) {
    try {
      const reg = await navigator.serviceWorker.ready;
      reg.active?.postMessage({ type: 'SYNC_BG_CONFIG', config: next });
    } catch {
      // ignore SW postMessage errors
    }
  }
}

export async function clearBackgroundSyncConfig(): Promise<void> {
  const db = await openBgSyncDb();
  if (db) {
    await new Promise<void>((resolve) => {
      try {
        const tx = db.transaction(BG_SYNC_STORE_NAME, 'readwrite');
        tx.objectStore(BG_SYNC_STORE_NAME).delete(BG_SYNC_CONFIG_KEY);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      } catch {
        resolve();
      }
    });
  }

  if (typeof navigator !== 'undefined' && 'serviceWorker' in navigator) {
    try {
      const reg = await navigator.serviceWorker.ready;
      reg.active?.postMessage({ type: 'CLEAR_BG_CONFIG' });
    } catch {
      // ignore SW postMessage errors
    }
  }
}

export async function registerBackgroundReportSync(): Promise<void> {
  if (typeof navigator === 'undefined' || !('serviceWorker' in navigator)) {
    return;
  }
  try {
    const reg = (await navigator.serviceWorker.ready) as ServiceWorkerRegistration & {
      periodicSync?: {
        register: (tag: string, options?: { minInterval?: number }) => Promise<void>;
      };
      sync?: {
        register: (tag: string) => Promise<void>;
      };
    };

    if (reg.periodicSync && 'permissions' in navigator) {
      try {
        const status = await navigator.permissions.query({
          name: 'periodic-background-sync' as PermissionName,
        });
        if (status.state === 'granted') {
          await reg.periodicSync.register(BG_PERIODIC_SYNC_TAG, {
            minInterval: 60 * 60 * 1000,
          });
        }
      } catch {
        // fallback silently when periodicSync permission is unavailable
      }
    }

    if (reg.sync) {
      try {
        await reg.sync.register(BG_ONE_OFF_SYNC_TAG);
      } catch {
        // ignore one-off sync registration errors
      }
    }
  } catch {
    // ignore SW ready errors
  }
}

export async function triggerServiceWorkerReportCheck(
  forceShow = false
): Promise<void> {
  if (typeof navigator === 'undefined' || !('serviceWorker' in navigator)) {
    return;
  }
  try {
    const reg = await navigator.serviceWorker.ready;
    reg.active?.postMessage({
      type: 'CHECK_REPORTS_NOW',
      forceShow,
    });
  } catch {
    // ignore
  }
}

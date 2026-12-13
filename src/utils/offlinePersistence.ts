import type {
  AdmChecklistMap,
  AdmLocalDraftMap,
  AnnualProgressData,
  ExcelDataState,
  ManagerAssignedTarget,
  MonitoringCompletedMap,
  StaffMissionBoard,
  StaffTargetReport,
  UserProfile,
} from '../types/branch';

const VAULT_DB_NAME = 'mybranch_offline_vault_v1';
const VAULT_DB_VERSION = 1;
const VAULT_STORE_NAME = 'kv';

export const OFFLINE_META_STORAGE_KEY = 'mybranch_offline_meta_v1';

export type OfflineVaultKey =
  | 'excelData'
  | 'annualProgressData'
  | 'appCore'
  | 'admChecklist'
  | 'admLocalDrafts'
  | 'monitoringCompletedMap'
  | 'staffTargets'
  | 'managerAssignedTargets'
  | 'staffMissions'
  | 'session'
  | 'meta';

export interface OfflineStorageMeta {
  savedAtMs: number;
  savedAtLabel: string;
  fileName: string;
  uploadedAt: string;
  totalRows: number;
  storageEngine: 'indexeddb' | 'localstorage';
  isPersistentGranted?: boolean;
}

export interface VaultExcelRecord {
  data: ExcelDataState;
  savedAtMs: number;
  savedAtLabel: string;
  totalRows: number;
}

export interface VaultAnnualProgressRecord {
  data: AnnualProgressData;
  savedAtMs: number;
  savedAtLabel: string;
}

export interface VaultSessionRecord {
  profile: UserProfile;
  isLoggedOut: boolean;
  savedAtMs: number;
}

export interface OfflineVaultSnapshot {
  available: boolean;
  excelRecord: VaultExcelRecord | null;
  annualProgressRecord: VaultAnnualProgressRecord | null;
  appCore: { data: Record<string, unknown>; savedAtMs: number } | null;
  admChecklist: { data: AdmChecklistMap; savedAtMs: number } | null;
  admLocalDrafts: { data: AdmLocalDraftMap; savedAtMs: number } | null;
  monitoringCompletedMap: {
    data: MonitoringCompletedMap;
    savedAtMs: number;
  } | null;
  staffTargets: { data: StaffTargetReport[]; savedAtMs: number } | null;
  managerAssignedTargets: {
    data: ManagerAssignedTarget[];
    savedAtMs: number;
  } | null;
  staffMissions: {
    data: Record<string, StaffMissionBoard>;
    savedAtMs: number;
  } | null;
  session: VaultSessionRecord | null;
  meta: OfflineStorageMeta | null;
}

let cachedDbPromise: Promise<IDBDatabase | null> | null = null;
let persistentStorageChecked = false;
let persistentStorageGranted = false;

export function countExcelDataRows(excelData?: ExcelDataState | null): number {
  if (!excelData?.sheets || typeof excelData.sheets !== 'object') return 0;
  let total = 0;
  for (const rows of Object.values(excelData.sheets)) {
    if (Array.isArray(rows)) {
      total += rows.length;
    }
  }
  return total;
}

export function formatOfflineTimestamp(ms: number = Date.now()): string {
  try {
    const dt = new Date(ms);
    if (Number.isNaN(dt.getTime())) return '';
    const datePart = dt.toLocaleDateString('id-ID', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
    });
    const timePart = dt.toLocaleTimeString('id-ID', {
      hour: '2-digit',
      minute: '2-digit',
    });
    return `${datePart}, ${timePart}`;
  } catch {
    return '';
  }
}

export function safeWriteLocalStorage(key: string, value: string): boolean {
  try {
    localStorage.setItem(key, value);
    return true;
  } catch {
    return false;
  }
}

export function safeRemoveLocalStorage(key: string): void {
  try {
    localStorage.removeItem(key);
  } catch {
    // ignore storage removal errors
  }
}

export function readOfflineMetaFromLocalStorage(): OfflineStorageMeta | null {
  try {
    const raw = localStorage.getItem(OFFLINE_META_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<OfflineStorageMeta> | null;
    if (!parsed || typeof parsed !== 'object') return null;
    return {
      savedAtMs: Number(parsed.savedAtMs) || 0,
      savedAtLabel: String(parsed.savedAtLabel || ''),
      fileName: String(parsed.fileName || ''),
      uploadedAt: String(parsed.uploadedAt || ''),
      totalRows: Number(parsed.totalRows) || 0,
      storageEngine:
        parsed.storageEngine === 'indexeddb' ? 'indexeddb' : 'localstorage',
      isPersistentGranted: Boolean(parsed.isPersistentGranted),
    };
  } catch {
    return null;
  }
}

export function writeOfflineMetaToLocalStorage(
  meta: OfflineStorageMeta
): void {
  safeWriteLocalStorage(OFFLINE_META_STORAGE_KEY, JSON.stringify(meta));
}

export async function requestPersistentStorage(): Promise<boolean> {
  if (persistentStorageChecked) return persistentStorageGranted;
  persistentStorageChecked = true;
  if (
    typeof navigator === 'undefined' ||
    !navigator.storage ||
    typeof navigator.storage.persist !== 'function'
  ) {
    return false;
  }
  try {
    const alreadyPersisted =
      typeof navigator.storage.persisted === 'function'
        ? await navigator.storage.persisted()
        : false;
    if (alreadyPersisted) {
      persistentStorageGranted = true;
      return true;
    }
    persistentStorageGranted = await navigator.storage.persist();
    return persistentStorageGranted;
  } catch {
    return false;
  }
}

function openVaultDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === 'undefined') {
    return Promise.resolve(null);
  }
  if (cachedDbPromise) {
    return cachedDbPromise;
  }
  cachedDbPromise = new Promise<IDBDatabase | null>((resolve) => {
    try {
      const request = indexedDB.open(VAULT_DB_NAME, VAULT_DB_VERSION);
      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains(VAULT_STORE_NAME)) {
          db.createObjectStore(VAULT_STORE_NAME);
        }
      };
      request.onsuccess = () => {
        const db = request.result;
        db.onversionchange = () => {
          db.close();
          cachedDbPromise = null;
        };
        db.onclose = () => {
          cachedDbPromise = null;
        };
        resolve(db);
      };
      request.onerror = () => {
        cachedDbPromise = null;
        resolve(null);
      };
      request.onblocked = () => {
        cachedDbPromise = null;
        resolve(null);
      };
    } catch {
      cachedDbPromise = null;
      resolve(null);
    }
  });
  return cachedDbPromise;
}

export async function saveOfflineVaultBatch(
  entries: Partial<Record<OfflineVaultKey, unknown>>
): Promise<boolean> {
  const keys = Object.keys(entries) as OfflineVaultKey[];
  if (keys.length === 0) return true;
  const db = await openVaultDb();
  if (!db) return false;
  return new Promise<boolean>((resolve) => {
    try {
      const tx = db.transaction(VAULT_STORE_NAME, 'readwrite');
      const store = tx.objectStore(VAULT_STORE_NAME);
      for (const key of keys) {
        const val = entries[key];
        if (val === undefined) {
          store.delete(key);
        } else {
          store.put(val, key);
        }
      }
      tx.oncomplete = () => resolve(true);
      tx.onerror = () => resolve(false);
      tx.onabort = () => resolve(false);
    } catch {
      resolve(false);
    }
  });
}

export async function saveSingleVaultKey(
  key: OfflineVaultKey,
  value: unknown
): Promise<boolean> {
  return saveOfflineVaultBatch({ [key]: value });
}

export async function loadOfflineVaultSnapshot(): Promise<OfflineVaultSnapshot> {
  const empty: OfflineVaultSnapshot = {
    available: false,
    excelRecord: null,
    annualProgressRecord: null,
    appCore: null,
    admChecklist: null,
    admLocalDrafts: null,
    monitoringCompletedMap: null,
    staffTargets: null,
    managerAssignedTargets: null,
    staffMissions: null,
    session: null,
    meta: null,
  };

  const db = await openVaultDb();
  if (!db) return empty;

  return new Promise<OfflineVaultSnapshot>((resolve) => {
    try {
      const tx = db.transaction(VAULT_STORE_NAME, 'readonly');
      const store = tx.objectStore(VAULT_STORE_NAME);
      const result: OfflineVaultSnapshot = { ...empty, available: true };

      const readKey = <T>(
        key: OfflineVaultKey,
        assign: (val: T | null) => void
      ) => {
        const req = store.get(key);
        req.onsuccess = () => {
          assign((req.result as T | undefined) ?? null);
        };
        req.onerror = () => {
          assign(null);
        };
      };

      readKey<VaultExcelRecord>('excelData', (v) => {
        result.excelRecord = v;
      });
      readKey<VaultAnnualProgressRecord>('annualProgressData', (v) => {
        result.annualProgressRecord = v;
      });
      readKey<{ data: Record<string, unknown>; savedAtMs: number }>(
        'appCore',
        (v) => {
          result.appCore = v;
        }
      );
      readKey<{ data: AdmChecklistMap; savedAtMs: number }>(
        'admChecklist',
        (v) => {
          result.admChecklist = v;
        }
      );
      readKey<{ data: AdmLocalDraftMap; savedAtMs: number }>(
        'admLocalDrafts',
        (v) => {
          result.admLocalDrafts = v;
        }
      );
      readKey<{ data: MonitoringCompletedMap; savedAtMs: number }>(
        'monitoringCompletedMap',
        (v) => {
          result.monitoringCompletedMap = v;
        }
      );
      readKey<{ data: StaffTargetReport[]; savedAtMs: number }>(
        'staffTargets',
        (v) => {
          result.staffTargets = v;
        }
      );
      readKey<{ data: ManagerAssignedTarget[]; savedAtMs: number }>(
        'managerAssignedTargets',
        (v) => {
          result.managerAssignedTargets = v;
        }
      );
      readKey<{ data: Record<string, StaffMissionBoard>; savedAtMs: number }>(
        'staffMissions',
        (v) => {
          result.staffMissions = v;
        }
      );
      readKey<VaultSessionRecord>('session', (v) => {
        result.session = v;
      });
      readKey<OfflineStorageMeta>('meta', (v) => {
        result.meta = v;
      });

      tx.oncomplete = () => resolve(result);
      tx.onerror = () => resolve(empty);
      tx.onabort = () => resolve(empty);
    } catch {
      resolve(empty);
    }
  });
}

export async function clearSessionInVault(
  fallbackProfile: UserProfile
): Promise<void> {
  await saveSingleVaultKey('session', {
    profile: { ...fallbackProfile, saveSession: false },
    isLoggedOut: true,
    savedAtMs: Date.now(),
  } satisfies VaultSessionRecord);
}

import type {
  DataTransferRow,
  DetilTransaksiRow,
  FileParseError,
  ManualParResolution,
  PendapatanMemberRow,
  PendapatanSavingsRow,
  ReportKind,
  UploadedFileRecord,
} from '../types/report';

export interface SamplingFolderParseMeta {
  errors: FileParseError[];
  ignoredIrrelevantFiles: string[];
  ignoredNonPdfCount: number;
}

export interface SamplingPublishMeta {
  publishedAtMs: number;
  publishedAtLabel: string;
  publishedByName: string;
  payloadHash: string;
  totalItems: number;
  staffCount: number;
  syncSource: 'cloud' | 'local';
}

export interface PersistedSamplingState {
  version: number;
  branchKey: string;
  savedAtMs: number;
  uploadedFiles: UploadedFileRecord[];
  pendapatanMembers: PendapatanMemberRow[];
  pendapatanSavings: PendapatanSavingsRow[];
  detilRows: DetilTransaksiRow[];
  transferRows: DataTransferRow[];
  manualNotes: Record<string, string>;
  rtlNotes: Record<string, string>;
  sukarelaNotes: Record<string, string>;
  hariRayaNotes: Record<string, string>;
  checkedTransfers: Record<string, boolean>;
  checkedDobelAngsuran: Record<string, boolean>;
  manualResolutions: ManualParResolution[];
  activeTab: 'par' | 'sukarela' | 'center_nol';
  savingsSubTab: 'sukarela' | 'hari_raya';
  hasAnalyzed: boolean;
  folderMeta: Record<ReportKind, SamplingFolderParseMeta>;
  lastPublishMeta: SamplingPublishMeta | null;
  uploadedByName?: string;
  uploadedAt?: string;
  uploadedAtMs?: number;
  cloudRevision?: number;
  cloudDataRevision?: number;
}

const SAMPLING_DB_NAME = 'mybranch_sampling_vault_v1';
const SAMPLING_DB_VERSION = 1;
const SAMPLING_STORE_NAME = 'sessions';
const SAMPLING_LS_PREFIX = 'mybranch_sampling_state_v1:';
const STATE_VERSION = 1;

// Synchronous in-memory cache so switching between Sampling and other menus
// restores immediately on mount without a flash of empty/zero state.
const memorySessionCache = new Map<string, PersistedSamplingState>();
let cachedSamplingDbPromise: Promise<IDBDatabase | null> | null = null;

export function normalizeSamplingBranchKey(raw?: string | null): string {
  const cleaned = String(raw || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 64);
  return cleaned || 'default_branch';
}

function openSamplingVaultDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === 'undefined') {
    return Promise.resolve(null);
  }
  if (cachedSamplingDbPromise) {
    return cachedSamplingDbPromise;
  }
  cachedSamplingDbPromise = new Promise<IDBDatabase | null>((resolve) => {
    try {
      const request = indexedDB.open(SAMPLING_DB_NAME, SAMPLING_DB_VERSION);
      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains(SAMPLING_STORE_NAME)) {
          db.createObjectStore(SAMPLING_STORE_NAME);
        }
      };
      request.onsuccess = () => {
        const db = request.result;
        db.onversionchange = () => {
          db.close();
          cachedSamplingDbPromise = null;
        };
        db.onclose = () => {
          cachedSamplingDbPromise = null;
        };
        resolve(db);
      };
      request.onerror = () => {
        cachedSamplingDbPromise = null;
        resolve(null);
      };
      request.onblocked = () => {
        cachedSamplingDbPromise = null;
        resolve(null);
      };
    } catch {
      cachedSamplingDbPromise = null;
      resolve(null);
    }
  });
  return cachedSamplingDbPromise;
}

function isValidPersistedState(raw: unknown): raw is PersistedSamplingState {
  if (!raw || typeof raw !== 'object') return false;
  const obj = raw as Partial<PersistedSamplingState>;
  return (
    Array.isArray(obj.uploadedFiles) &&
    Array.isArray(obj.pendapatanMembers) &&
    Array.isArray(obj.pendapatanSavings) &&
    Array.isArray(obj.detilRows) &&
    Array.isArray(obj.transferRows)
  );
}

export function getSamplingStateFromMemory(
  branchKey: string
): PersistedSamplingState | null {
  const key = normalizeSamplingBranchKey(branchKey);
  const mem = memorySessionCache.get(key);
  if (mem) return mem;

  // Synchronous fallback check in localStorage for small sessions
  try {
    const raw = localStorage.getItem(`${SAMPLING_LS_PREFIX}${key}`);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as unknown;
    if (isValidPersistedState(parsed)) {
      memorySessionCache.set(key, parsed);
      return parsed;
    }
  } catch {
    // ignore storage parse error
  }
  return null;
}

export async function loadPersistedSamplingState(
  branchKey: string
): Promise<PersistedSamplingState | null> {
  const key = normalizeSamplingBranchKey(branchKey);
  const mem = memorySessionCache.get(key);
  if (mem) return mem;

  const db = await openSamplingVaultDb();
  if (db) {
    const fromIdb = await new Promise<PersistedSamplingState | null>((resolve) => {
      try {
        const tx = db.transaction(SAMPLING_STORE_NAME, 'readonly');
        const store = tx.objectStore(SAMPLING_STORE_NAME);
        const req = store.get(key);
        req.onsuccess = () => {
          const val = req.result as unknown;
          resolve(isValidPersistedState(val) ? val : null);
        };
        req.onerror = () => resolve(null);
      } catch {
        resolve(null);
      }
    });

    if (fromIdb) {
      memorySessionCache.set(key, fromIdb);
      return fromIdb;
    }
  }

  try {
    const raw = localStorage.getItem(`${SAMPLING_LS_PREFIX}${key}`);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as unknown;
    if (isValidPersistedState(parsed)) {
      memorySessionCache.set(key, parsed);
      return parsed;
    }
  } catch {
    // ignore localStorage read error
  }

  return null;
}

export async function savePersistedSamplingState(
  branchKey: string,
  state: Omit<PersistedSamplingState, 'version' | 'branchKey' | 'savedAtMs'>
): Promise<boolean> {
  const key = normalizeSamplingBranchKey(branchKey);
  const record: PersistedSamplingState = {
    ...state,
    version: STATE_VERSION,
    branchKey: key,
    savedAtMs: Date.now(),
  };

  memorySessionCache.set(key, record);

  let savedToIdb = false;
  const db = await openSamplingVaultDb();
  if (db) {
    savedToIdb = await new Promise<boolean>((resolve) => {
      try {
        const tx = db.transaction(SAMPLING_STORE_NAME, 'readwrite');
        const store = tx.objectStore(SAMPLING_STORE_NAME);
        store.put(record, key);
        tx.oncomplete = () => resolve(true);
        tx.onerror = () => resolve(false);
        tx.onabort = () => resolve(false);
      } catch {
        resolve(false);
      }
    });
  }

  // Write to localStorage as fallback if payload fits cleanly (< 1.5MB) or if IDB unavailable
  try {
    const serialized = JSON.stringify(record);
    if (!savedToIdb || serialized.length < 1_500_000) {
      localStorage.setItem(`${SAMPLING_LS_PREFIX}${key}`, serialized);
    } else {
      // Remove stale localStorage copy so IDB remains single source of truth for large datasets
      localStorage.removeItem(`${SAMPLING_LS_PREFIX}${key}`);
    }
  } catch {
    // Ignore QuotaExceededError when IDB already holds the dataset
  }

  return savedToIdb;
}

export async function clearPersistedSamplingState(
  branchKey: string
): Promise<void> {
  const key = normalizeSamplingBranchKey(branchKey);
  memorySessionCache.delete(key);

  try {
    localStorage.removeItem(`${SAMPLING_LS_PREFIX}${key}`);
  } catch {
    // ignore storage removal error
  }

  const db = await openSamplingVaultDb();
  if (db) {
    await new Promise<void>((resolve) => {
      try {
        const tx = db.transaction(SAMPLING_STORE_NAME, 'readwrite');
        const store = tx.objectStore(SAMPLING_STORE_NAME);
        store.delete(key);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
        tx.onabort = () => resolve();
      } catch {
        resolve();
      }
    });
  }
}

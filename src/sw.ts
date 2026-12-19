import { CacheableResponsePlugin } from 'workbox-cacheable-response';
import { clientsClaim } from 'workbox-core';
import { ExpirationPlugin } from 'workbox-expiration';
import {
  cleanupOutdatedCaches,
  matchPrecache,
  precacheAndRoute,
} from 'workbox-precaching';
import { NavigationRoute, registerRoute } from 'workbox-routing';
import { CacheFirst, StaleWhileRevalidate } from 'workbox-strategies';
import {
  BG_ONE_OFF_SYNC_TAG,
  BG_PERIODIC_SYNC_TAG,
  BG_SYNC_CONFIG_KEY,
  BG_SYNC_DB_NAME,
  BG_SYNC_STORE_NAME,
  type BackgroundReportSyncConfig,
} from './utils/backgroundSync';

interface SwExtendableEvent extends Event {
  waitUntil(promise: Promise<unknown>): void;
}

interface SwMessageEvent extends SwExtendableEvent {
  data?: {
    type?: string;
    config?: BackgroundReportSyncConfig;
    forceShow?: boolean;
  };
}

interface SwSyncEvent extends SwExtendableEvent {
  tag?: string;
}

interface SwPushEvent extends SwExtendableEvent {
  data?: {
    json?: () => Record<string, unknown>;
    text?: () => string;
  } | null;
}

interface SwNotificationEvent extends SwExtendableEvent {
  notification: {
    close: () => void;
    data?: {
      url?: string;
    };
  };
}

interface SwClient {
  url: string;
  focus: () => Promise<SwClient>;
}

interface SwGlobalScope {
  __WB_MANIFEST: Array<{ url: string; revision: string | null }>;
  location: Location;
  skipWaiting: () => Promise<void>;
  registration: {
    showNotification: (
      title: string,
      options?: NotificationOptions
    ) => Promise<void>;
  };
  clients: {
    matchAll: (opts?: {
      type?: 'window' | 'worker' | 'sharedworker' | 'all';
      includeUncontrolled?: boolean;
    }) => Promise<SwClient[]>;
    openWindow?: (url: string) => Promise<SwClient | null>;
  };
  addEventListener: (
    type: string,
    listener: (event: SwExtendableEvent) => void
  ) => void;
}

const sw = self as unknown as SwGlobalScope;

const ID_WEEKDAYS = [
  'Minggu',
  'Senin',
  'Selasa',
  'Rabu',
  'Kamis',
  'Jumat',
  'Sabtu',
];

const EN_WEEKDAYS = [
  'Sunday',
  'Monday',
  'Tuesday',
  'Wednesday',
  'Thursday',
  'Friday',
  'Saturday',
];

const ID_MONTH_MAP: Record<string, number> = {
  jan: 0,
  feb: 1,
  mar: 2,
  apr: 3,
  mei: 4,
  may: 4,
  jun: 5,
  jul: 6,
  agu: 7,
  aug: 7,
  sep: 8,
  okt: 9,
  oct: 9,
  nov: 10,
  des: 11,
  dec: 11,
};

// Versi build unik dari Vite agar setiap deploy baru otomatis memicu deteksi pembaruan SW
const SW_BUILD_ID =
  typeof __APP_BUILD_ID__ !== 'undefined' ? __APP_BUILD_ID__ : 'v1';

const APP_SHELL_CACHE = `mybranch-app-shell-${SW_BUILD_ID}`;
const STATIC_ASSETS_CACHE = `mybranch-static-assets-${SW_BUILD_ID}`;

// Jangan panggil skipWaiting() di event install agar versi baru menunggu (waiting)
// dan aplikasi bisa menampilkan banner "Update Tersedia" ke pengguna terlebih dahulu.
cleanupOutdatedCaches();
clientsClaim();
precacheAndRoute((self as unknown as SwGlobalScope).__WB_MANIFEST || [], {
  ignoreURLParametersMatching: [/.*/],
});

// Hangatkan cache app shell (/index.html, /, /manifest.json) saat instalasi SW
// agar cold-start offline setelah aplikasi ditutup & dibersihkan dari recent apps selalu terbuka mulus.
sw.addEventListener('install', (event) => {
  event.waitUntil(
    (async () => {
      try {
        const shellCache = await caches.open(APP_SHELL_CACHE);
        await Promise.all(
          ['/index.html', '/', '/manifest.json'].map(async (assetUrl) => {
            try {
              const res = await fetch(assetUrl, { cache: 'no-cache' });
              if (res && res.ok) {
                await shellCache.put(assetUrl, res.clone());
              }
            } catch {
              // Abaikan bila gagal fetch salah satu aset saat instalasi
            }
          })
        );
      } catch {
        // Abaikan bila Cache Storage tidak tersedia
      }
    })()
  );
});

// Saat SW baru aktif (setelah pengguna klik "Update Sekarang"), bersihkan hanya cache aset HTML/JS/CSS lama
// tanpa pernah menyentuh localStorage ataupun IndexedDB.
sw.addEventListener('activate', (event) => {
  event.waitUntil(
    (async () => {
      const cacheNames = await caches.keys();
      await Promise.all(
        cacheNames.map((cacheName) => {
          const isOutdatedAppAssetCache =
            (cacheName.startsWith('mybranch-app-shell-') &&
              cacheName !== APP_SHELL_CACHE) ||
            (cacheName.startsWith('mybranch-static-assets-') &&
              cacheName !== STATIC_ASSETS_CACHE);
          if (isOutdatedAppAssetCache) {
            return caches.delete(cacheName);
          }
          return Promise.resolve(false);
        })
      );
    })()
  );
});

// Navigation Fallback: Cache-First dari precache/app-shell dengan pembaruan latar belakang saat online
registerRoute(
  new NavigationRoute(
    async ({ request }) => {
      const precached =
        (await matchPrecache('/index.html')) ||
        (await matchPrecache('index.html')) ||
        (await matchPrecache('/'));
      if (precached) {
        void fetch('/index.html', { cache: 'no-cache' })
          .then(async (netRes) => {
            if (netRes && netRes.ok) {
              const shellCache = await caches.open(APP_SHELL_CACHE);
              await shellCache.put('/index.html', netRes.clone());
            }
          })
          .catch(() => {
            // Sedang offline — abaikan pembaruan latar belakang
          });
        return precached;
      }

      const shellCache = await caches.open(APP_SHELL_CACHE);
      const cachedShell =
        (await shellCache.match('/index.html', { ignoreSearch: true })) ||
        (await shellCache.match('/', { ignoreSearch: true })) ||
        (await caches.match('/index.html', { ignoreSearch: true })) ||
        (await caches.match('/', { ignoreSearch: true })) ||
        (await caches.match(request, { ignoreSearch: true }));

      const networkFetch = fetch(request)
        .then(async (netRes) => {
          if (netRes && netRes.ok) {
            await shellCache.put('/index.html', netRes.clone());
          }
          return netRes;
        })
        .catch(() => null);

      if (cachedShell) {
        void networkFetch;
        return cachedShell;
      }

      const liveRes = await networkFetch;
      if (liveRes) return liveRes;

      return new Response(
        '<!doctype html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>mY Branch Offline</title></head><body style="font-family:sans-serif;padding:24px;text-align:center;color:#0f172a;background:#F4F6F7;"><h2>mY Branch</h2><p>Buka aplikasi sekali saat terhubung internet agar seluruh aset tersimpan untuk mode offline.</p></body></html>',
        { status: 200, headers: { 'Content-Type': 'text/html; charset=utf-8' } }
      );
    },
    {
      denylist: [/^\/api\//, /^\/__/, /^\/version\.json$/, /^\/sw\.js$/],
    }
  )
);

// Cache-First dengan pembaruan latar belakang (StaleWhileRevalidate) untuk aset statis lokal
registerRoute(
  ({ sameOrigin, request, url }) =>
    sameOrigin &&
    !url.pathname.startsWith('/api/') &&
    !url.pathname.startsWith('/node_modules/') &&
    !url.pathname.startsWith('/@') &&
    url.pathname !== '/version.json' &&
    url.pathname !== '/sw.js' &&
    (request.destination === 'script' ||
      request.destination === 'style' ||
      request.destination === 'font' ||
      request.destination === 'manifest' ||
      request.destination === 'worker' ||
      url.pathname.startsWith('/assets/') ||
      url.pathname.startsWith('/src/assets/')),
  new StaleWhileRevalidate({
    cacheName: STATIC_ASSETS_CACHE,
    plugins: [
      new ExpirationPlugin({
        maxEntries: 120,
        maxAgeSeconds: 60 * 60 * 24 * 60,
      }),
      new CacheableResponsePlugin({ statuses: [0, 200] }),
    ],
  })
);

registerRoute(
  ({ sameOrigin, request }) => sameOrigin && request.destination === 'image',
  new StaleWhileRevalidate({
    cacheName: 'local-images-cache',
    plugins: [
      new ExpirationPlugin({
        maxEntries: 80,
        maxAgeSeconds: 60 * 60 * 24 * 90,
      }),
      new CacheableResponsePlugin({ statuses: [0, 200] }),
    ],
  })
);

registerRoute(
  ({ url }) => /^https:\/\/fonts\.googleapis\.com\/.*/i.test(url.href),
  new StaleWhileRevalidate({
    cacheName: 'google-fonts-cache',
    plugins: [
      new ExpirationPlugin({
        maxEntries: 30,
        maxAgeSeconds: 60 * 60 * 24 * 365,
      }),
      new CacheableResponsePlugin({ statuses: [0, 200] }),
    ],
  })
);

registerRoute(
  ({ url }) => /^https:\/\/fonts\.gstatic\.com\/.*/i.test(url.href),
  new CacheFirst({
    cacheName: 'gstatic-fonts-cache',
    plugins: [
      new ExpirationPlugin({
        maxEntries: 40,
        maxAgeSeconds: 60 * 60 * 24 * 365,
      }),
      new CacheableResponsePlugin({ statuses: [0, 200] }),
    ],
  })
);

function openSyncDb(): Promise<IDBDatabase | null> {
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

async function readStoredConfig(): Promise<BackgroundReportSyncConfig | null> {
  const db = await openSyncDb();
  if (!db) return null;
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(BG_SYNC_STORE_NAME, 'readonly');
      const req = tx.objectStore(BG_SYNC_STORE_NAME).get(BG_SYNC_CONFIG_KEY);
      req.onsuccess = () =>
        resolve((req.result as BackgroundReportSyncConfig | undefined) || null);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

async function writeStoredConfig(
  cfg: BackgroundReportSyncConfig
): Promise<void> {
  const db = await openSyncDb();
  if (!db) return;
  await new Promise<void>((resolve) => {
    try {
      const tx = db.transaction(BG_SYNC_STORE_NAME, 'readwrite');
      tx.objectStore(BG_SYNC_STORE_NAME).put(cfg, BG_SYNC_CONFIG_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    } catch {
      resolve();
    }
  });
}

async function deleteStoredConfig(): Promise<void> {
  const db = await openSyncDb();
  if (!db) return;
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

type FirestoreField = Record<string, unknown>;

function decodeFirestoreValue(val: unknown): unknown {
  if (!val || typeof val !== 'object') return undefined;
  const f = val as FirestoreField;
  if ('stringValue' in f) return String(f.stringValue ?? '');
  if ('integerValue' in f) return Number(f.integerValue ?? 0);
  if ('doubleValue' in f) return Number(f.doubleValue ?? 0);
  if ('booleanValue' in f) return Boolean(f.booleanValue);
  if ('nullValue' in f) return null;
  if ('timestampValue' in f) return String(f.timestampValue ?? '');
  if ('arrayValue' in f) {
    const arr = (f.arrayValue as { values?: unknown[] } | undefined)?.values;
    return Array.isArray(arr) ? arr.map(decodeFirestoreValue) : [];
  }
  if ('mapValue' in f) {
    const fields =
      (f.mapValue as { fields?: Record<string, unknown> } | undefined)
        ?.fields || {};
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(fields)) {
      out[k] = decodeFirestoreValue(v);
    }
    return out;
  }
  return undefined;
}

async function fetchFirestoreDocument(
  baseUrl: string,
  docPath: string,
  idToken: string
): Promise<Record<string, unknown> | null> {
  const res = await fetch(`${baseUrl}/${docPath}`, {
    method: 'GET',
    headers: {
      Authorization: `Bearer ${idToken}`,
    },
    cache: 'no-store',
  });
  if (!res.ok) return null;
  const json = (await res.json()) as { fields?: Record<string, unknown> };
  if (!json?.fields) return null;
  const decoded: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(json.fields)) {
    decoded[k] = decodeFirestoreValue(v);
  }
  return decoded;
}

function isSummaryRow(nameVal: unknown): boolean {
  const s = String(nameVal || '').trim().toUpperCase();
  return (
    s === '' ||
    s === 'TOTAL' ||
    s === 'SUBTOTAL' ||
    s === 'GRAND TOTAL' ||
    s === 'JUMLAH' ||
    s === 'KOMULATIF' ||
    s === 'KUMULATIF'
  );
}

function getPersonalGreetingName(fullName?: string): string {
  const cleaned = String(fullName || '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned || cleaned === '-') return 'Rekan';
  const tokens = cleaned.split(' ').filter(Boolean);
  let candidate = tokens[0] || '';
  if (tokens.length > 1 && /^[A-Za-z]{1,2}\.$/.test(candidate)) {
    candidate = tokens[1];
  }
  const cleanWord = candidate.replace(/^[^A-Za-z0-9]+|[^A-Za-z0-9]+$/g, '');
  if (!cleanWord) return 'Rekan';
  return cleanWord.charAt(0).toUpperCase() + cleanWord.slice(1).toLowerCase();
}

function matchesStaffFilter(
  rowStaffName: unknown,
  filterName: string | null
): boolean {
  const normFilter = String(filterName || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  if (!normFilter) return true;
  const normRow = String(rowStaffName || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  if (!normRow || normRow === '-' || isSummaryRow(normRow)) {
    return false;
  }
  return (
    normRow === normFilter ||
    (normRow.length >= 2 &&
      normFilter.length >= 2 &&
      (normRow.includes(normFilter) || normFilter.includes(normRow)))
  );
}

function parseCalendarDateParts(
  val: unknown
): { year: number; month: number; day: number } | null {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
    if (!Number.isNaN(dt.getTime())) {
      return {
        year: dt.getUTCFullYear(),
        month: dt.getUTCMonth(),
        day: dt.getUTCDate(),
      };
    }
  }
  const raw = String(val).replace(/\s+/g, ' ').trim();
  if (!raw || raw === '-') return null;
  if (/^\d{5}$/.test(raw)) {
    const serial = parseInt(raw, 10);
    if (serial > 20000 && serial < 90000) {
      const dt = new Date(Math.round((serial - 25569) * 86400 * 1000));
      if (!Number.isNaN(dt.getTime())) {
        return {
          year: dt.getUTCFullYear(),
          month: dt.getUTCMonth(),
          day: dt.getUTCDate(),
        };
      }
    }
  }
  const stripped = raw.replace(/^[A-Za-z]+,\s*/, '');
  const textMatch = stripped.match(/^(\d{1,2})\s+([A-Za-z]{3,})\s+(\d{4})$/);
  if (textMatch) {
    const day = parseInt(textMatch[1], 10);
    const month = ID_MONTH_MAP[textMatch[2].slice(0, 3).toLowerCase()];
    const year = parseInt(textMatch[3], 10);
    if (month !== undefined && !Number.isNaN(day) && !Number.isNaN(year)) {
      return { year, month, day };
    }
  }
  const slashMatch = stripped.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (slashMatch) {
    const day = parseInt(slashMatch[1], 10);
    const month = parseInt(slashMatch[2], 10) - 1;
    const year = parseInt(slashMatch[3], 10);
    if (month >= 0 && month <= 11 && !Number.isNaN(day) && !Number.isNaN(year)) {
      return { year, month, day };
    }
  }
  const isoMatch = stripped.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoMatch) {
    const year = parseInt(isoMatch[1], 10);
    const month = parseInt(isoMatch[2], 10) - 1;
    const day = parseInt(isoMatch[3], 10);
    if (month >= 0 && month <= 11) {
      return { year, month, day };
    }
  }
  return null;
}

function matchesTodayDateOrWeekday(val: unknown, now: Date): boolean {
  const parsed = parseCalendarDateParts(val);
  if (parsed) {
    const isExactToday =
      parsed.year === now.getFullYear() &&
      parsed.month === now.getMonth() &&
      parsed.day === now.getDate();
    if (isExactToday) return true;
    const dt = new Date(Date.UTC(parsed.year, parsed.month, parsed.day));
    return !Number.isNaN(dt.getTime()) && dt.getUTCDay() === now.getDay();
  }
  const rawLower = String(val ?? '').trim().toLowerCase();
  if (!rawLower || rawLower === '-') return false;
  const dayIdx = now.getDay();
  return (
    rawLower.includes(ID_WEEKDAYS[dayIdx].toLowerCase()) ||
    rawLower.includes(EN_WEEKDAYS[dayIdx].toLowerCase())
  );
}

async function runDailyBackgroundReportCheck(forceShow = false): Promise<void> {
  const cfg = await readStoredConfig();
  if (
    !cfg ||
    !cfg.projectId ||
    !cfg.firestoreDatabaseId ||
    !cfg.idToken ||
    !cfg.uid
  ) {
    return;
  }
  if (!forceShow && (!cfg.notifyDueReminder || !cfg.browserPermissionGranted)) {
    return;
  }

  const baseUrl = `https://firestore.googleapis.com/v1/projects/${cfg.projectId}/databases/${cfg.firestoreDatabaseId}/documents`;

  const [branchConfigDoc, admSheetDoc, monSheetDoc, admStateDoc] =
    await Promise.all([
      fetchFirestoreDocument(baseUrl, 'branchConfig/main', cfg.idToken).catch(
        () => null
      ),
      fetchFirestoreDocument(baseUrl, 'branchSheets/ADM', cfg.idToken).catch(
        () => null
      ),
      fetchFirestoreDocument(
        baseUrl,
        'branchSheets/DETAIL_MONITORING',
        cfg.idToken
      ).catch(() => null),
      fetchFirestoreDocument(baseUrl, 'admState/checklist', cfg.idToken).catch(
        () => null
      ),
    ]);

  if (!branchConfigDoc && !admSheetDoc && !monSheetDoc) return;

  const shareRevision = Number(branchConfigDoc?.shareRevision || 0);
  const uploadedAt = String(branchConfigDoc?.uploadedAt || '');
  const admRows = Array.isArray(admSheetDoc?.rows)
    ? (admSheetDoc.rows as Record<string, unknown>[])
    : [];
  const monRows = Array.isArray(monSheetDoc?.rows)
    ? (monSheetDoc.rows as Record<string, unknown>[])
    : [];
  const admChecklist =
    (admStateDoc?.items as
      | Record<string, { done?: boolean; returnedByAdmin?: boolean }>
      | undefined) || {};

  const now = new Date();
  const todayDateKey = `${now.getFullYear()}-${String(
    now.getMonth() + 1
  ).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;

  let admCount = 0;
  admRows.forEach((r, idx) => {
    const cols = Array.isArray(r._cols) ? r._cols : [];
    const namaStaf = String(
      cols[1] !== undefined && cols[1] !== ''
        ? cols[1]
        : r['NAMA STAF '] || r['NAMA STAF'] || r['Nama Staf'] || ''
    ).trim();
    const namaAnggota = String(
      cols[2] !== undefined && cols[2] !== ''
        ? cols[2]
        : r['NAMA ANGGOTA '] || r['NAMA ANGGOTA'] || ''
    ).trim();
    const center = String(
      cols[3] !== undefined && cols[3] !== '' ? cols[3] : r['CENTER'] || '-'
    ).trim();
    const rawTgl =
      cols[4] !== undefined && cols[4] !== '' ? cols[4] : r['TANGGAL'] || '';
    if (
      !namaStaf ||
      !namaAnggota ||
      !matchesStaffFilter(namaStaf, cfg.staffFilterName)
    ) {
      return;
    }
    const buildStableKey = (
      cat: 'adm' | 'monitoring',
      ang: string,
      ctr: string
    ) => {
      const nAng = String(ang || '')
        .replace(/\u00A0/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '');
      const nCtr = String(ctr || '')
        .replace(/\u00A0/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '');
      return `${cat}__${nAng || 'anggota'}__${nCtr || 'ctr'}`.slice(0, 120);
    };
    const legacyKey = `ADM_${idx}_${namaAnggota}_${center}`.replace(
      /[^a-zA-Z0-9_]/g,
      '_'
    );
    const stableKey = buildStableKey('adm', namaAnggota, center);
    if ((admChecklist[stableKey] || admChecklist[legacyKey])?.done) return;
    if (matchesTodayDateOrWeekday(rawTgl, now)) {
      admCount += 1;
    }
  });

  const colLetterToIdx = (raw: unknown, fallbackLetter: string): number => {
    const clean =
      String(raw ?? fallbackLetter)
        .trim()
        .toUpperCase()
        .replace(/[^A-Z]/g, '') || fallbackLetter;
    let res = 0;
    for (let i = 0; i < clean.length; i++) {
      res = res * 26 + (clean.charCodeAt(i) - 64);
    }
    const idx = res - 1;
    return idx >= 0 && idx <= 119 ? idx : colLetterToIdx(fallbackLetter, fallbackLetter);
  };
  const monColsCfg =
    (branchConfigDoc?.monitoringColumns as Record<string, unknown> | undefined) ||
    {};
  const monAnggotaIdx = colLetterToIdx(monColsCfg.namaAnggota, 'E');
  const monCenterIdx = colLetterToIdx(monColsCfg.center, 'F');
  const monStafIdx = colLetterToIdx(monColsCfg.namaStaf, 'N');
  const monStatusIdx = colLetterToIdx(monColsCfg.statusMonitoring, 'Q');

  let monCount = 0;
  monRows.forEach((r, idx) => {
    const cols = Array.isArray(r._cols) ? r._cols : [];
    const namaAnggota = String(
      cols[monAnggotaIdx] !== undefined && cols[monAnggotaIdx] !== ''
        ? cols[monAnggotaIdx]
        : monAnggotaIdx === 4
        ? r['Nama Anggota'] || ''
        : r[`COL_${monAnggotaIdx}`] || ''
    ).trim();
    const center = String(
      cols[monCenterIdx] !== undefined && cols[monCenterIdx] !== ''
        ? cols[monCenterIdx]
        : monCenterIdx === 5
        ? r['Ctr.'] || r['Ctr'] || '-'
        : r[`COL_${monCenterIdx}`] || '-'
    ).trim();
    const namaStaf = String(
      cols[monStafIdx] !== undefined && cols[monStafIdx] !== ''
        ? cols[monStafIdx]
        : monStafIdx === 13
        ? r['Nama Staf'] || r['NAMA STAF'] || r['Officer Name'] || '-'
        : r[`COL_${monStafIdx}`] || '-'
    ).trim();
    const hari = String(
      cols[14] !== undefined && cols[14] !== ''
        ? cols[14]
        : r['HARI MINGGON'] || '-'
    ).trim();
    if (
      !namaAnggota ||
      namaAnggota.toUpperCase() === 'TOTAL' ||
      !matchesStaffFilter(namaStaf, cfg.staffFilterName)
    ) {
      return;
    }
    const statusColQ = String(
      cols[monStatusIdx] !== undefined && cols[monStatusIdx] !== ''
        ? cols[monStatusIdx]
        : monStatusIdx === 16
        ? r['Status Monitoring'] || r['STATUS MONITORING'] || r['COL_16'] || ''
        : r[`COL_${monStatusIdx}`] || ''
    )
      .replace(/\s+/g, ' ')
      .trim()
      .toUpperCase();
    const legacyKey = `MON_${idx}_${namaAnggota}_${center}`.replace(
      /[^a-zA-Z0-9_]/g,
      '_'
    );
    const nAng = String(namaAnggota || '')
      .replace(/\u00A0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '');
    const nCtr = String(center || '')
      .replace(/\u00A0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '');
    const stableKey = `monitoring__${nAng || 'anggota'}__${nCtr || 'ctr'}`.slice(
      0,
      120
    );
    const monCheck = admChecklist[stableKey] || admChecklist[legacyKey];
    const isCompleted =
      !monCheck?.returnedByAdmin &&
      (statusColQ === 'OKE' || Boolean(monCheck?.done));
    if (isCompleted) return;
    if (matchesTodayDateOrWeekday(hari, now)) {
      monCount += 1;
    }
  });

  const greetingName = getPersonalGreetingName(
    cfg.userDisplayName || cfg.staffFilterName || ''
  );
  const signature = `${todayDateKey}:${shareRevision}:${uploadedAt}:${monCount}:${admCount}:${greetingName}`;
  const isNewReport =
    (shareRevision > 0 && shareRevision > (cfg.lastShareRevision || 0)) ||
    (Boolean(uploadedAt) && uploadedAt !== cfg.lastUploadedAt);
  const alreadyNotifiedTodayWithSameCount =
    cfg.lastNotifiedSignature === signature;

  if (!forceShow) {
    if (monCount === 0 && admCount === 0) {
      await writeStoredConfig({
        ...cfg,
        lastShareRevision: Math.max(cfg.lastShareRevision || 0, shareRevision),
        lastUploadedAt: uploadedAt || cfg.lastUploadedAt,
      });
      return;
    }
    if (!isNewReport && alreadyNotifiedTodayWithSameCount) {
      return;
    }
  }

  const title = `Hai ${greetingName}, hari ini ada monitoring dan kekurangan ADM yang bisa dilengkapi`;
  const body = `Hari ini ada ${monCount} jadwal monitoring dan ${admCount} kekurangan ADM yang bisa diselesaikan.`;

  await sw.registration.showNotification(title, {
    body,
    icon: '/icon-192.png',
    badge: '/icon-192.png',
    tag: `mybranch-daily-${todayDateKey}`,
    data: { url: '/' },
  });

  await writeStoredConfig({
    ...cfg,
    lastShareRevision: Math.max(cfg.lastShareRevision || 0, shareRevision),
    lastUploadedAt: uploadedAt || cfg.lastUploadedAt,
    lastNotifiedSignature: signature,
  });
}

sw.addEventListener('message', (rawEvent) => {
  const event = rawEvent as SwMessageEvent;
  const type = event.data?.type;
  if (type === 'SKIP_WAITING') {
    event.waitUntil(sw.skipWaiting());
    return;
  }
  if (type === 'SYNC_BG_CONFIG' && event.data?.config) {
    event.waitUntil(writeStoredConfig(event.data.config));
    return;
  }
  if (type === 'CLEAR_BG_CONFIG') {
    event.waitUntil(deleteStoredConfig());
    return;
  }
  if (type === 'CHECK_REPORTS_NOW') {
    event.waitUntil(
      runDailyBackgroundReportCheck(Boolean(event.data?.forceShow))
    );
  }
});

sw.addEventListener('periodicsync', (rawEvent) => {
  const event = rawEvent as SwSyncEvent;
  if (!event.tag || event.tag === BG_PERIODIC_SYNC_TAG) {
    event.waitUntil(runDailyBackgroundReportCheck(false));
  }
});

sw.addEventListener('sync', (rawEvent) => {
  const event = rawEvent as SwSyncEvent;
  if (!event.tag || event.tag === BG_ONE_OFF_SYNC_TAG) {
    event.waitUntil(runDailyBackgroundReportCheck(false));
  }
});

sw.addEventListener('push', (rawEvent) => {
  const event = rawEvent as SwPushEvent;
  event.waitUntil(
    (async () => {
      if (event.data) {
        try {
          const payload = event.data.json?.();
          if (payload?.title && payload?.body) {
            await sw.registration.showNotification(String(payload.title), {
              body: String(payload.body),
              icon: '/icon-192.png',
              badge: '/icon-192.png',
              data: { url: '/' },
            });
            return;
          }
        } catch {
          // fallback to live Firestore check
        }
      }
      await runDailyBackgroundReportCheck(false);
    })()
  );
});

sw.addEventListener('notificationclick', (rawEvent) => {
  const event = rawEvent as SwNotificationEvent;
  event.notification.close();
  const targetUrl = event.notification.data?.url || '/';
  event.waitUntil(
    (async () => {
      const clientList = await sw.clients.matchAll({
        type: 'window',
        includeUncontrolled: true,
      });
      for (const client of clientList) {
        if ('focus' in client) {
          return client.focus();
        }
      }
      if (sw.clients.openWindow) {
        return sw.clients.openWindow(targetUrl);
      }
      return undefined;
    })()
  );
});

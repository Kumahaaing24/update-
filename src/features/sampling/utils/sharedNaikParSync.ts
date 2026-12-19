import {
  doc,
  getDoc,
  onSnapshot,
  serverTimestamp,
  setDoc,
  updateDoc,
  type Unsubscribe,
} from 'firebase/firestore';
import { auth, db, ensureFirebaseAuth } from '../../../firebase';
import type { UserProfile } from '../../../types/branch';
import {
  createGlobalStaffSessionFilter,
  normalizeStaffName,
} from '../../../utils/excelParser';
import type { FindingItem } from '../types/report';
import { normalizeSamplingBranchKey } from './samplingPersistence';

export interface SharedNaikParItem {
  id: string;
  safeKey: string;
  namaNasabah: string;
  noCenter: string;
  namaStaf: string;
  normalizedStaffName?: string;
  staffNik?: string;
  branchKey?: string;
  status: 'Naik PAR';
  jumlahOs: number;
  hariTanggal: string;
  noId: string;
  kelompok: string;
  jenis: string;
  keterangan: string;
  rtl: string;
  publishedAtMs: number;
  publishedAtLabel: string;
  updatedByName?: string;
  updatedAtMs?: number;
  updatedAtLabel?: string;
}

export interface SharedNaikParMeta {
  branchKey: string;
  publishedAtMs: number;
  publishedAtLabel: string;
  publishedByName: string;
  publishedByRole: string;
  transactionDateLabel: string;
  payloadHash: string;
  totalItems: number;
  staffCount: number;
  revision: number;
  syncSource: 'cloud' | 'local';
}

export interface SharedNaikParBundle {
  meta: SharedNaikParMeta | null;
  items: SharedNaikParItem[];
}

export interface StaffDirectoryLookupItem {
  name: string;
  nik?: string;
  assignedStaff?: string;
}

export const SHARED_NAIK_PAR_EVENT = 'mybranch:shared-naik-par-updated';
const SHARED_NAIK_PAR_LS_PREFIX = 'mybranch_shared_sampling_naik_par_v1:';
const CANONICAL_CACHE_KEY = `${SHARED_NAIK_PAR_LS_PREFIX}__canonical__`;
const PENDING_PUBLISH_KEY = 'mybranch_shared_sampling_naik_par_pending_v1';
const FIRESTORE_COLLECTION = 'admState';
const FIRESTORE_DOC_ID = 'sampling_par_naik';
const META_KEY = '_meta';
const RESERVED_FIRESTORE_FIELD_RE = /^__.*__$/;

export function formatSamplingTimestamp(ms: number = Date.now()): string {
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

export function normalizeSharedStaffNik(rawNik: unknown): string {
  return String(rawNik ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/[^a-zA-Z0-9]/g, '')
    .trim()
    .toUpperCase();
}

/**
 * Normalize staff name coming from Sampling PDFs or Staff Directory:
 * strips common PDF prefixes/suffixes like "LO:", "FO:", "01 - ", "(12345)", "/ FO", punctuation,
 * and collapses whitespace into canonical lowercase tokens.
 */
export function normalizeSharedStaffName(rawName: unknown): string {
  const cleaned = String(rawName ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/^\s*(?:LO|FO|AO|STAF|STAFF|PETUGAS)\s*[:\-–.]+\s*/i, '')
    .replace(/^\s*\d{1,4}\s*[-–.)/]+\s*/, '')
    .replace(/\([^)]*\)/g, ' ')
    .replace(/\[[^\]]*\]/g, ' ')
    .replace(/\s*(?:\/|-)\s*(?:FO|LO|AO|STAF|STAFF|LAPANG(?:AN)?)\s*$/i, '')
    .replace(/[.,/\\_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return normalizeStaffName(cleaned);
}

function isSameNormalizedStaffText(aRaw: unknown, bRaw: unknown): boolean {
  const a = normalizeSharedStaffName(aRaw);
  const b = normalizeSharedStaffName(bRaw);
  if (!a || !b || a === '-' || b === '-' || a === 'all' || b === 'all') {
    return false;
  }
  if (a === b) return true;

  const aTokens = a.split(' ').filter(Boolean);
  const bTokens = b.split(' ').filter(Boolean);
  if (aTokens.length === 0 || bTokens.length === 0) return false;

  if (aTokens.length === 1 && a.length >= 3) {
    if (bTokens.includes(a) || (a.length >= 4 && b.includes(a))) return true;
  }
  if (bTokens.length === 1 && b.length >= 3) {
    if (aTokens.includes(b) || (b.length >= 4 && a.includes(b))) return true;
  }
  if (aTokens.length >= 2 && bTokens.length >= 2 && (a.includes(b) || b.includes(a))) {
    return true;
  }

  return false;
}

function resolveStaffNikFromDirectory(
  namaStaf: string,
  directory?: StaffDirectoryLookupItem[]
): string {
  if (!Array.isArray(directory) || directory.length === 0) return '';
  const targetNorm = normalizeSharedStaffName(namaStaf);
  if (!targetNorm || targetNorm === 'tidak terdeteksi') return '';

  // Prefer exact normalized match first
  for (const entry of directory) {
    const entryNik = normalizeSharedStaffNik(entry.nik);
    if (!entryNik) continue;
    if (
      normalizeSharedStaffName(entry.name) === targetNorm ||
      (entry.assignedStaff &&
        normalizeSharedStaffName(entry.assignedStaff) === targetNorm)
    ) {
      return entryNik;
    }
  }

  // Fallback to token-containment match (e.g. "ASMAD" <-> "M. ASMAD")
  for (const entry of directory) {
    const entryNik = normalizeSharedStaffNik(entry.nik);
    if (!entryNik) continue;
    if (
      isSameNormalizedStaffText(entry.name, namaStaf) ||
      (entry.assignedStaff && isSameNormalizedStaffText(entry.assignedStaff, namaStaf))
    ) {
      return entryNik;
    }
  }

  return '';
}

export function matchesSharedNaikParStaff(
  item: SharedNaikParItem,
  params: {
    profile: UserProfile;
    cloudAccessStatus?: string;
    matchedStaffEntry?: StaffDirectoryLookupItem | null;
    staffFilter?: ReturnType<typeof createGlobalStaffSessionFilter>;
  }
): boolean {
  const { profile, cloudAccessStatus, matchedStaffEntry } = params;
  const staffFilter =
    params.staffFilter ??
    createGlobalStaffSessionFilter(profile, cloudAccessStatus);

  // 1. Primary NIK identity match (strongest cross-device identifier when available)
  const itemNik = normalizeSharedStaffNik(item.staffNik);
  if (itemNik) {
    const profileNik = normalizeSharedStaffNik(profile.nik);
    const matchedEntryNik = normalizeSharedStaffNik(matchedStaffEntry?.nik);
    if (
      (profileNik && profileNik === itemNik) ||
      (matchedEntryNik && matchedEntryNik === itemNik)
    ) {
      return true;
    }
  }

  // 2. Existing global Indonesian staff session filter against both raw & cleaned staff name
  const cleanedItemStaff = normalizeSharedStaffName(
    item.normalizedStaffName || item.namaStaf
  );
  if (
    staffFilter.matches(item.namaStaf) ||
    (cleanedItemStaff && staffFilter.matches(cleanedItemStaff))
  ) {
    return true;
  }

  // 3. Normalized cross-candidate fallback (covers profile.name, assignedStaff, matchedActiveStaffEntry.name)
  const candidateNames = [
    profile.name,
    profile.assignedStaff,
    matchedStaffEntry?.name,
    matchedStaffEntry?.assignedStaff,
  ].filter(
    (v): v is string =>
      typeof v === 'string' &&
      v.trim() !== '' &&
      v.trim() !== '-' &&
      v.trim().toUpperCase() !== 'ALL'
  );

  return candidateNames.some(
    (cand) =>
      isSameNormalizedStaffText(item.namaStaf, cand) ||
      (cleanedItemStaff && isSameNormalizedStaffText(cleanedItemStaff, cand))
  );
}

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

/**
 * Recursively sanitizes plain objects/arrays before Firestore setDoc/updateDoc:
 * strips undefined values and any field matching Firestore's reserved /^__.*__$/ pattern.
 */
export function sanitizeFirestoreDataDeep<T>(value: T): T {
  if (Array.isArray(value)) {
    return value
      .filter((entry) => entry !== undefined)
      .map((entry) => sanitizeFirestoreDataDeep(entry)) as unknown as T;
  }
  if (!isPlainRecord(value)) {
    return value;
  }
  const clean: Record<string, unknown> = {};
  for (const [key, val] of Object.entries(value)) {
    if (val === undefined) continue;
    if (RESERVED_FIRESTORE_FIELD_RE.test(key)) continue;
    clean[key] = sanitizeFirestoreDataDeep(val);
  }
  return clean as T;
}

export function toSafeFirestoreMapKey(rawId: string, indexFallback: number): string {
  const cleaned = String(rawId || '')
    .replace(/[^a-zA-Z0-9_-]/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 110);
  if (
    !cleaned ||
    cleaned === META_KEY ||
    cleaned === 'meta' ||
    RESERVED_FIRESTORE_FIELD_RE.test(cleaned)
  ) {
    return `item_${indexFallback}`;
  }
  const candidate = `p_${cleaned}`;
  return RESERVED_FIRESTORE_FIELD_RE.test(candidate)
    ? `item_${indexFallback}`
    : candidate;
}

export function buildNaikParPayloadHash(
  items: Array<{
    id: string;
    namaNasabah: string;
    noCenter: string;
    namaStaf: string;
    jumlahOs: number;
    keterangan: string;
    rtl: string;
  }>
): string {
  const normalized = [...items]
    .sort((a, b) => a.id.localeCompare(b.id))
    .map((item) =>
      [
        item.id.trim(),
        item.namaNasabah.trim().toUpperCase(),
        item.noCenter.trim(),
        normalizeSharedStaffName(item.namaStaf) || item.namaStaf.trim().toUpperCase(),
        Math.round(Number(item.jumlahOs) || 0),
        item.keterangan.trim(),
        item.rtl.trim(),
      ].join('|')
    )
    .join('\n');

  let hash = 5381;
  for (let i = 0; i < normalized.length; i++) {
    hash = ((hash << 5) + hash + normalized.charCodeAt(i)) >>> 0;
  }
  return `${items.length}_${hash.toString(16)}`;
}

export function buildSharedNaikParItems(
  findings: FindingItem[],
  checkedTransfers: Record<string, boolean>,
  publishedAtMs: number,
  publishedAtLabel: string,
  options?: {
    branchKey?: string;
    staffDirectory?: StaffDirectoryLookupItem[];
  }
): SharedNaikParItem[] {
  const usedKeys = new Set<string>();
  const result: SharedNaikParItem[] = [];
  const normBranch = normalizeSamplingBranchKey(options?.branchKey);

  for (let i = 0; i < findings.length; i++) {
    const item = findings[i];
    if (item.status !== 'Naik PAR') continue;
    if (checkedTransfers[item.id]) continue;

    let safeKey = toSafeFirestoreMapKey(item.id, i);
    if (usedKeys.has(safeKey)) {
      safeKey = `${safeKey}_${i}`;
    }
    usedKeys.add(safeKey);

    const rawStaff = String(item.namaStaf || '-').trim().slice(0, 120);
    const normalizedStaff = normalizeSharedStaffName(rawStaff).slice(0, 120);
    const staffNik = resolveStaffNikFromDirectory(
      rawStaff,
      options?.staffDirectory
    ).slice(0, 64);

    result.push({
      id: item.id,
      safeKey,
      namaNasabah: String(item.namaNasabah || '').trim().slice(0, 160),
      noCenter: String(item.noCenter || '-').trim().slice(0, 40),
      namaStaf: rawStaff,
      normalizedStaffName: normalizedStaff,
      staffNik,
      branchKey: normBranch,
      status: 'Naik PAR',
      jumlahOs: Math.max(0, Math.round(Number(item.jumlahOs) || 0)),
      hariTanggal: String(item.hariTanggal || '-').trim().slice(0, 80),
      noId: String(item.noId || '').trim().slice(0, 40),
      kelompok: String(item.kelompok || '').trim().slice(0, 40),
      jenis: String(item.jenis || '').trim().slice(0, 40),
      keterangan: String(item.keterangan || '').trim().slice(0, 400),
      rtl: String(item.rtl || '').trim().slice(0, 400),
      publishedAtMs,
      publishedAtLabel,
    });
  }

  return result;
}

export function groupNaikParItemsByStaff(
  items: SharedNaikParItem[]
): Record<string, SharedNaikParItem[]> {
  const grouped: Record<string, SharedNaikParItem[]> = {};
  for (const item of items) {
    const staffKey =
      normalizeSharedStaffName(item.normalizedStaffName || item.namaStaf) ||
      String(item.namaStaf || 'Tanpa Staf').trim() ||
      'Tanpa Staf';
    if (!grouped[staffKey]) {
      grouped[staffKey] = [];
    }
    grouped[staffKey].push(item);
  }
  return grouped;
}

function getLocalStorageKey(branchKey: string): string {
  return `${SHARED_NAIK_PAR_LS_PREFIX}${normalizeSamplingBranchKey(branchKey)}`;
}

function parseLocalBundleJson(raw: string | null): SharedNaikParBundle | null {
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw) as Partial<SharedNaikParBundle> | null;
    if (!parsed || typeof parsed !== 'object') return null;
    const items = Array.isArray(parsed.items)
      ? parsed.items.filter(
          (it): it is SharedNaikParItem =>
            Boolean(it && typeof it === 'object' && it.id && it.namaNasabah)
        )
      : [];
    const meta =
      parsed.meta && typeof parsed.meta === 'object'
        ? (parsed.meta as SharedNaikParMeta)
        : null;
    if (!meta && items.length === 0) return null;
    return { meta, items };
  } catch {
    return null;
  }
}

export function readSharedNaikParLocal(branchKey: string): SharedNaikParBundle {
  const normBranch = normalizeSamplingBranchKey(branchKey);
  try {
    const branchBundle = parseLocalBundleJson(
      localStorage.getItem(getLocalStorageKey(normBranch))
    );
    const canonicalBundle = parseLocalBundleJson(
      localStorage.getItem(CANONICAL_CACHE_KEY)
    );

    if (branchBundle && canonicalBundle) {
      const branchTs = branchBundle.meta?.publishedAtMs || 0;
      const canonicalTs = canonicalBundle.meta?.publishedAtMs || 0;
      const canonicalBranch = normalizeSamplingBranchKey(
        canonicalBundle.meta?.branchKey || normBranch
      );
      if (
        canonicalTs > branchTs &&
        (normBranch === 'default_branch' ||
          canonicalBranch === normBranch ||
          canonicalBundle.meta?.syncSource === 'cloud')
      ) {
        return canonicalBundle;
      }
      return branchBundle;
    }

    if (branchBundle) return branchBundle;

    if (canonicalBundle) {
      const canonicalBranch = normalizeSamplingBranchKey(
        canonicalBundle.meta?.branchKey || normBranch
      );
      if (
        normBranch === 'default_branch' ||
        canonicalBranch === 'default_branch' ||
        canonicalBranch === normBranch ||
        canonicalBundle.meta?.syncSource === 'cloud'
      ) {
        return canonicalBundle;
      }
    }

    return { meta: null, items: [] };
  } catch {
    return { meta: null, items: [] };
  }
}

export function writeSharedNaikParLocal(
  branchKey: string,
  bundle: SharedNaikParBundle
): void {
  const normBranch = normalizeSamplingBranchKey(branchKey);
  const metaBranch = normalizeSamplingBranchKey(bundle.meta?.branchKey || normBranch);
  const serialized = JSON.stringify(bundle);
  try {
    localStorage.setItem(getLocalStorageKey(normBranch), serialized);
    if (metaBranch !== normBranch) {
      localStorage.setItem(getLocalStorageKey(metaBranch), serialized);
    }
    localStorage.setItem(CANONICAL_CACHE_KEY, serialized);
  } catch {
    // ignore quota errors
  }
  if (typeof window !== 'undefined') {
    window.dispatchEvent(
      new CustomEvent(SHARED_NAIK_PAR_EVENT, {
        detail: {
          branchKey: normBranch,
          bundle,
        },
      })
    );
  }
}

function readPendingPublishBundle(): SharedNaikParBundle | null {
  try {
    return parseLocalBundleJson(localStorage.getItem(PENDING_PUBLISH_KEY));
  } catch {
    return null;
  }
}

function writePendingPublishBundle(bundle: SharedNaikParBundle | null): void {
  try {
    if (!bundle) {
      localStorage.removeItem(PENDING_PUBLISH_KEY);
    } else {
      localStorage.setItem(PENDING_PUBLISH_KEY, JSON.stringify(bundle));
    }
  } catch {
    // ignore quota errors
  }
}

export function clearPendingSharedNaikParPublish(): void {
  writePendingPublishBundle(null);
}

export function mergeSharedNaikParBundles(
  current: SharedNaikParBundle,
  incoming: SharedNaikParBundle
): SharedNaikParBundle {
  const currentHasData = Boolean(current.meta || current.items.length > 0);
  const incomingHasData = Boolean(incoming.meta || incoming.items.length > 0);
  if (!incomingHasData) return current;
  if (!currentHasData) return incoming;

  // Prefer cloud bundle over stale local cache unless local is strictly newer pending publish
  const curTs = current.meta?.publishedAtMs || 0;
  const incTs = incoming.meta?.publishedAtMs || 0;
  if (incoming.meta?.syncSource === 'cloud') {
    if (current.meta?.syncSource === 'local' && curTs > incTs) {
      return current;
    }
    return incoming;
  }
  if (current.meta?.syncSource === 'cloud' && curTs >= incTs) {
    return current;
  }
  return incTs >= curTs ? incoming : current;
}

function parseBundleFromFirestoreItemsMap(
  rawItemsMap: unknown,
  fallbackBranchKey: string
): SharedNaikParBundle {
  if (!rawItemsMap || typeof rawItemsMap !== 'object') {
    return { meta: null, items: [] };
  }
  const mapObj = rawItemsMap as Record<string, unknown>;
  let meta: SharedNaikParMeta | null = null;
  const items: SharedNaikParItem[] = [];

  for (const [key, val] of Object.entries(mapObj)) {
    if (!val || typeof val !== 'object') continue;
    if (key === META_KEY || key === 'meta' || key === '__meta__') {
      const m = val as Partial<SharedNaikParMeta>;
      meta = {
        branchKey: normalizeSamplingBranchKey(m.branchKey || fallbackBranchKey),
        publishedAtMs: Number(m.publishedAtMs) || 0,
        publishedAtLabel: String(m.publishedAtLabel || ''),
        publishedByName: String(m.publishedByName || ''),
        publishedByRole: String(m.publishedByRole || ''),
        transactionDateLabel: String(m.transactionDateLabel || ''),
        payloadHash: String(m.payloadHash || ''),
        totalItems: Number(m.totalItems) || 0,
        staffCount: Number(m.staffCount) || 0,
        revision: Number(m.revision) || 1,
        syncSource: 'cloud',
      };
      continue;
    }

    const row = val as Partial<SharedNaikParItem>;
    if (!row.namaNasabah) continue;
    const rawStaff = String(row.namaStaf || '-');
    const normStaff =
      typeof row.normalizedStaffName === 'string' && row.normalizedStaffName.trim()
        ? normalizeSharedStaffName(row.normalizedStaffName)
        : normalizeSharedStaffName(rawStaff);

    items.push({
      id: String(row.id || key),
      safeKey: String(row.safeKey || key),
      namaNasabah: String(row.namaNasabah || ''),
      noCenter: String(row.noCenter || '-'),
      namaStaf: rawStaff,
      normalizedStaffName: normStaff,
      staffNik: row.staffNik ? normalizeSharedStaffNik(row.staffNik) : '',
      branchKey: normalizeSamplingBranchKey(row.branchKey || meta?.branchKey || fallbackBranchKey),
      status: 'Naik PAR',
      jumlahOs: Math.max(0, Math.round(Number(row.jumlahOs) || 0)),
      hariTanggal: String(row.hariTanggal || '-'),
      noId: String(row.noId || ''),
      kelompok: String(row.kelompok || ''),
      jenis: String(row.jenis || ''),
      keterangan: String(row.keterangan || ''),
      rtl: String(row.rtl || ''),
      publishedAtMs: Number(row.publishedAtMs) || 0,
      publishedAtLabel: String(row.publishedAtLabel || ''),
      updatedByName: row.updatedByName ? String(row.updatedByName) : undefined,
      updatedAtMs: row.updatedAtMs ? Number(row.updatedAtMs) : undefined,
      updatedAtLabel: row.updatedAtLabel ? String(row.updatedAtLabel) : undefined,
    });
  }

  items.sort((a, b) => {
    const centerCmp = a.noCenter.localeCompare(b.noCenter, 'id', { numeric: true });
    if (centerCmp !== 0) return centerCmp;
    return a.namaNasabah.localeCompare(b.namaNasabah, 'id');
  });

  if (meta) {
    meta.totalItems = items.length;
  }

  return { meta, items };
}

function serializeBundleToFirestoreItemsMap(
  bundle: SharedNaikParBundle
): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  const metaBranch = normalizeSamplingBranchKey(bundle.meta?.branchKey);
  if (bundle.meta) {
    out[META_KEY] = {
      branchKey: metaBranch,
      publishedAtMs: Number(bundle.meta.publishedAtMs) || 0,
      publishedAtLabel: String(bundle.meta.publishedAtLabel || ''),
      publishedByName: String(bundle.meta.publishedByName || ''),
      publishedByRole: String(bundle.meta.publishedByRole || ''),
      transactionDateLabel: String(bundle.meta.transactionDateLabel || ''),
      payloadHash: String(bundle.meta.payloadHash || ''),
      totalItems: bundle.items.length,
      staffCount: Number(bundle.meta.staffCount) || 0,
      revision: Number(bundle.meta.revision) || 1,
    };
  }
  for (let i = 0; i < bundle.items.length; i++) {
    const item = bundle.items[i];
    const rawKey = String(item.safeKey || '').trim();
    const key =
      rawKey &&
      rawKey !== META_KEY &&
      rawKey !== 'meta' &&
      !RESERVED_FIRESTORE_FIELD_RE.test(rawKey) &&
      /^[a-zA-Z0-9_-]+$/.test(rawKey)
        ? rawKey
        : toSafeFirestoreMapKey(item.id, i);
    out[key] = {
      id: String(item.id || key),
      safeKey: key,
      namaNasabah: String(item.namaNasabah || ''),
      noCenter: String(item.noCenter || '-'),
      namaStaf: String(item.namaStaf || '-'),
      normalizedStaffName:
        item.normalizedStaffName || normalizeSharedStaffName(item.namaStaf),
      staffNik: item.staffNik ? normalizeSharedStaffNik(item.staffNik) : '',
      branchKey: normalizeSamplingBranchKey(item.branchKey || metaBranch),
      status: 'Naik PAR',
      jumlahOs: Math.max(0, Math.round(Number(item.jumlahOs) || 0)),
      hariTanggal: String(item.hariTanggal || '-'),
      noId: String(item.noId || ''),
      kelompok: String(item.kelompok || ''),
      jenis: String(item.jenis || ''),
      keterangan: String(item.keterangan || ''),
      rtl: String(item.rtl || ''),
      publishedAtMs: Number(item.publishedAtMs) || 0,
      publishedAtLabel: String(item.publishedAtLabel || ''),
      updatedByName: item.updatedByName ? String(item.updatedByName) : '',
      updatedAtMs: Number(item.updatedAtMs) || 0,
      updatedAtLabel: item.updatedAtLabel ? String(item.updatedAtLabel) : '',
    };
  }
  return sanitizeFirestoreDataDeep(out);
}

async function ensureActiveCloudUser(forceRefreshToken = false) {
  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!isOnline) return null;
  try {
    const user = await ensureFirebaseAuth({
      allowAnonymous: true,
      forceRefreshToken,
    });
    return user || auth.currentUser || null;
  } catch {
    return auth.currentUser || null;
  }
}

async function writeBundleToFirestoreWithRetry(
  bundle: SharedNaikParBundle
): Promise<boolean> {
  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!isOnline) return false;

  const docRef = doc(db, FIRESTORE_COLLECTION, FIRESTORE_DOC_ID);
  const itemsMap = sanitizeFirestoreDataDeep(
    serializeBundleToFirestoreItemsMap(bundle)
  );

  const attemptWrite = async (forceRefresh: boolean) => {
    const user = await ensureActiveCloudUser(forceRefresh);
    if (!user?.uid) {
      throw new Error('Firebase Auth belum aktif');
    }
    await setDoc(docRef, {
      items: itemsMap,
      updatedByUid: user.uid,
      updatedAt: serverTimestamp(),
    });
  };

  try {
    await attemptWrite(false);
    return true;
  } catch (firstErr) {
    console.warn(
      '[Sampling] Percobaan pertama sinkron Naik PAR ke Firestore gagal, mencoba refresh sesi:',
      firstErr
    );
    try {
      await attemptWrite(true);
      return true;
    } catch (secondErr) {
      console.warn(
        '[Sampling] Sinkron Naik PAR ke Firestore gagal setelah retry, fallback lokal disimpan:',
        secondErr
      );
      return false;
    }
  }
}

export interface PublishSharedNaikParResult {
  ok: boolean;
  syncedToCloud: boolean;
  bundle: SharedNaikParBundle;
  staffGroupsCount: number;
  message: string;
}

export async function publishSharedNaikParToBranch(params: {
  branchKey: string;
  findings: FindingItem[];
  checkedTransfers: Record<string, boolean>;
  publishedByName: string;
  publishedByRole: string;
  transactionDateLabel: string;
  previousRevision?: number;
  staffDirectory?: StaffDirectoryLookupItem[];
}): Promise<PublishSharedNaikParResult> {
  const normBranch = normalizeSamplingBranchKey(params.branchKey);
  const nowMs = Date.now();
  const nowLabel = formatSamplingTimestamp(nowMs);
  const items = buildSharedNaikParItems(
    params.findings,
    params.checkedTransfers,
    nowMs,
    nowLabel,
    {
      branchKey: normBranch,
      staffDirectory: params.staffDirectory,
    }
  );
  const grouped = groupNaikParItemsByStaff(items);
  const staffGroupsCount = Object.keys(grouped).length;
  const payloadHash = buildNaikParPayloadHash(items);

  const bundle: SharedNaikParBundle = {
    meta: {
      branchKey: normBranch,
      publishedAtMs: nowMs,
      publishedAtLabel: nowLabel,
      publishedByName: String(params.publishedByName || 'Admin Cabang').trim().slice(0, 120),
      publishedByRole: String(params.publishedByRole || '').trim().slice(0, 64),
      transactionDateLabel: String(params.transactionDateLabel || '').trim().slice(0, 120),
      payloadHash,
      totalItems: items.length,
      staffCount: staffGroupsCount,
      revision: (params.previousRevision || 0) + 1,
      syncSource: 'local',
    },
    items,
  };

  // Always persist locally first so offline & same-device flows work immediately
  writeSharedNaikParLocal(normBranch, bundle);

  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!isOnline) {
    writePendingPublishBundle(bundle);
    return {
      ok: true,
      syncedToCloud: false,
      bundle,
      staffGroupsCount,
      message: `Tersimpan lokal (${items.length} Naik PAR untuk ${staffGroupsCount} staf). Akan otomatis tersinkron ke cloud saat online.`,
    };
  }

  const synced = await writeBundleToFirestoreWithRetry(bundle);
  if (synced) {
    writePendingPublishBundle(null);
    const cloudBundle: SharedNaikParBundle = {
      ...bundle,
      meta: bundle.meta ? { ...bundle.meta, syncSource: 'cloud' } : null,
    };
    writeSharedNaikParLocal(normBranch, cloudBundle);

    return {
      ok: true,
      syncedToCloud: true,
      bundle: cloudBundle,
      staffGroupsCount,
      message: `${items.length} data Naik PAR berhasil dibagikan ke ${staffGroupsCount} staf cabang (sinkron PC & HP).`,
    };
  }

  writePendingPublishBundle(bundle);
  return {
    ok: true,
    syncedToCloud: false,
    bundle,
    staffGroupsCount,
    message: `Tersimpan lokal (${items.length} Naik PAR untuk ${staffGroupsCount} staf). Sinkronisasi cloud tertunda — akan dikirim ulang otomatis.`,
  };
}

export async function flushPendingSharedNaikPar(
  branchKey: string
): Promise<SharedNaikParBundle | null> {
  const pending = readPendingPublishBundle();
  if (!pending || !pending.meta) return null;

  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!isOnline) return null;

  const synced = await writeBundleToFirestoreWithRetry(pending);
  if (!synced) return null;

  writePendingPublishBundle(null);
  const normBranch = normalizeSamplingBranchKey(
    pending.meta.branchKey || branchKey
  );
  const cloudBundle: SharedNaikParBundle = {
    ...pending,
    meta: { ...pending.meta, syncSource: 'cloud' },
  };
  writeSharedNaikParLocal(normBranch, cloudBundle);
  return cloudBundle;
}

export interface ClearSharedNaikParResult {
  ok: boolean;
  syncedToCloud: boolean;
  bundle: SharedNaikParBundle | null;
  errorCode?: 'offline' | 'auth' | 'permission-denied' | 'unknown';
  message: string;
}

function classifyCloudClearError(err: unknown): {
  errorCode: 'offline' | 'auth' | 'permission-denied' | 'unknown';
  message: string;
} {
  const code = String((err as { code?: unknown } | null)?.code || '').toLowerCase();
  const rawMsg = String(
    err instanceof Error ? err.message : err || ''
  ).trim();
  const lowerMsg = rawMsg.toLowerCase();

  if (
    code.includes('permission-denied') ||
    lowerMsg.includes('permission-denied') ||
    lowerMsg.includes('insufficient permissions')
  ) {
    return {
      errorCode: 'permission-denied',
      message:
        'Akses Firestore ditolak (permission-denied). Data lokal Sampling sudah direset, tetapi pembagian Kenaikan PAR di cloud belum dapat dicabut. Pastikan akun memiliki izin aktif lalu coba lagi.',
    };
  }
  if (
    code.includes('unauthenticated') ||
    lowerMsg.includes('firebase auth belum aktif') ||
    lowerMsg.includes('unauthenticated')
  ) {
    return {
      errorCode: 'auth',
      message:
        'Sesi autentikasi cloud belum aktif. Data lokal Sampling sudah direset, tetapi pembagian Kenaikan PAR di cloud belum dapat dicabut. Silakan muat ulang atau sinkronkan sesi lalu coba lagi.',
    };
  }
  if (
    code.includes('unavailable') ||
    lowerMsg.includes('offline') ||
    lowerMsg.includes('network') ||
    lowerMsg.includes('failed to fetch')
  ) {
    return {
      errorCode: 'offline',
      message:
        'Koneksi ke Firestore sedang terputus/offline. Data lokal Sampling sudah direset, tetapi pembagian Kenaikan PAR di cloud belum dapat dicabut. Hubungkan internet lalu coba lagi.',
    };
  }
  return {
    errorCode: 'unknown',
    message: rawMsg
      ? `Gagal mencabut pembagian Kenaikan PAR di cloud (${rawMsg}). Data lokal Sampling sudah direset, namun data cloud untuk staf masih dipertahankan.`
      : 'Gagal mencabut pembagian Kenaikan PAR di cloud. Data lokal Sampling sudah direset, namun data cloud untuk staf masih dipertahankan.',
  };
}

export async function clearSharedNaikParFromBranch(params: {
  branchKey: string;
  clearedByName?: string;
  clearedByRole?: string;
  previousRevision?: number;
}): Promise<ClearSharedNaikParResult> {
  const normBranch = normalizeSamplingBranchKey(params.branchKey);

  // Selalu bersihkan antrean publish lokal agar data lama tidak terkirim ulang secara otomatis
  writePendingPublishBundle(null);

  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!isOnline) {
    return {
      ok: false,
      syncedToCloud: false,
      bundle: null,
      errorCode: 'offline',
      message:
        'Perangkat sedang offline. Data lokal Sampling sudah direset, tetapi pembagian Kenaikan PAR di cloud belum dapat dicabut. Hubungkan internet lalu coba cabut lagi.',
    };
  }

  const docRef = doc(db, FIRESTORE_COLLECTION, FIRESTORE_DOC_ID);
  const nowMs = Date.now();
  const nowLabel = formatSamplingTimestamp(nowMs);

  const attemptClear = async (
    forceRefresh: boolean
  ): Promise<SharedNaikParBundle> => {
    const user = await ensureActiveCloudUser(forceRefresh);
    if (!user?.uid) {
      throw new Error('Firebase Auth belum aktif');
    }

    // Periksa dokumen eksisting agar hanya mencabut scope cabang aktif (jika multi-cabang)
    let remainingOtherBranchItems: SharedNaikParItem[] = [];
    let existingRevision = 0;
    try {
      const existingSnap = await getDoc(docRef);
      if (existingSnap.exists()) {
        const existingData = existingSnap.data() as { items?: unknown } | undefined;
        const parsedExisting = parseBundleFromFirestoreItemsMap(
          existingData?.items,
          normBranch
        );
        existingRevision = parsedExisting.meta?.revision || 0;
        if (normBranch !== 'default_branch') {
          remainingOtherBranchItems = parsedExisting.items.filter((item) => {
            const itemBranch = normalizeSamplingBranchKey(
              item.branchKey || parsedExisting.meta?.branchKey || normBranch
            );
            return (
              itemBranch !== normBranch && itemBranch !== 'default_branch'
            );
          });
        }
      }
    } catch {
      // Jika getDoc gagal sementara, tetap lanjutkan setDoc untuk membersihkan cabang aktif
    }

    const nextRevision =
      Math.max(params.previousRevision || 0, existingRevision) + 1;
    const groupedRemaining = groupNaikParItemsByStaff(remainingOtherBranchItems);
    const cloudBundleToWrite: SharedNaikParBundle = {
      meta: {
        branchKey: normBranch,
        publishedAtMs: nowMs,
        publishedAtLabel: nowLabel,
        publishedByName: String(params.clearedByName || 'Admin Cabang')
          .trim()
          .slice(0, 120),
        publishedByRole: String(params.clearedByRole || '')
          .trim()
          .slice(0, 64),
        transactionDateLabel: '',
        payloadHash: buildNaikParPayloadHash(remainingOtherBranchItems),
        totalItems: remainingOtherBranchItems.length,
        staffCount: Object.keys(groupedRemaining).length,
        revision: nextRevision,
        syncSource: 'cloud',
      },
      items: remainingOtherBranchItems,
    };

    const sanitizedItemsMap = sanitizeFirestoreDataDeep(
      serializeBundleToFirestoreItemsMap(cloudBundleToWrite)
    );

    await setDoc(docRef, {
      items: sanitizedItemsMap,
      updatedByUid: user.uid,
      updatedAt: serverTimestamp(),
    });

    const clearedActiveBranchBundle: SharedNaikParBundle = {
      meta: {
        branchKey: normBranch,
        publishedAtMs: nowMs,
        publishedAtLabel: nowLabel,
        publishedByName: String(params.clearedByName || 'Admin Cabang')
          .trim()
          .slice(0, 120),
        publishedByRole: String(params.clearedByRole || '')
          .trim()
          .slice(0, 64),
        transactionDateLabel: '',
        payloadHash: buildNaikParPayloadHash([]),
        totalItems: 0,
        staffCount: 0,
        revision: nextRevision,
        syncSource: 'cloud',
      },
      items: [],
    };

    return clearedActiveBranchBundle;
  };

  try {
    const clearedBundle = await attemptClear(false);
    writePendingPublishBundle(null);
    writeSharedNaikParLocal(normBranch, clearedBundle);
    return {
      ok: true,
      syncedToCloud: true,
      bundle: clearedBundle,
      message:
        'Seluruh data Sampling lokal dan pembagian Kenaikan PAR yang terkirim ke staf telah dihapus/dicabut.',
    };
  } catch (firstErr) {
    console.warn(
      '[Sampling] Percobaan pertama cabut Naik PAR di Firestore gagal, mencoba refresh sesi:',
      firstErr
    );
    try {
      const clearedBundle = await attemptClear(true);
      writePendingPublishBundle(null);
      writeSharedNaikParLocal(normBranch, clearedBundle);
      return {
        ok: true,
        syncedToCloud: true,
        bundle: clearedBundle,
        message:
          'Seluruh data Sampling lokal dan pembagian Kenaikan PAR yang terkirim ke staf telah dihapus/dicabut.',
      };
    } catch (secondErr) {
      console.warn(
        '[Sampling] Gagal mencabut Naik PAR di Firestore setelah retry:',
        secondErr
      );
      const classified = classifyCloudClearError(secondErr);
      return {
        ok: false,
        syncedToCloud: false,
        bundle: null,
        errorCode: classified.errorCode,
        message: classified.message,
      };
    }
  }
}

export async function fetchSharedNaikParFromCloud(
  branchKey: string
): Promise<SharedNaikParBundle | null> {
  const normBranch = normalizeSamplingBranchKey(branchKey);
  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!isOnline) return null;

  const user = await ensureActiveCloudUser(false);
  if (!user?.uid) return null;

  try {
    const docRef = doc(db, FIRESTORE_COLLECTION, FIRESTORE_DOC_ID);
    const snap = await getDoc(docRef);
    if (!snap.exists()) return null;

    const data = snap.data() as { items?: unknown } | undefined;
    const parsed = parseBundleFromFirestoreItemsMap(data?.items, normBranch);
    if (parsed.meta || parsed.items.length > 0) {
      writeSharedNaikParLocal(normBranch, parsed);
      return parsed;
    }
    const emptyCloudBundle: SharedNaikParBundle = {
      meta: {
        branchKey: normBranch,
        publishedAtMs: Date.now(),
        publishedAtLabel: '',
        publishedByName: '',
        publishedByRole: '',
        transactionDateLabel: '',
        payloadHash: buildNaikParPayloadHash([]),
        totalItems: 0,
        staffCount: 0,
        revision: 0,
        syncSource: 'cloud',
      },
      items: [],
    };
    writeSharedNaikParLocal(normBranch, emptyCloudBundle);
    return emptyCloudBundle;
  } catch (err) {
    console.warn('[Sampling] Gagal mengambil data Naik PAR dari cloud:', err);
    return null;
  }
}

export async function updateSharedNaikParItemNotes(params: {
  branchKey: string;
  itemId: string;
  safeKey?: string;
  keterangan: string;
  rtl: string;
  updatedByName: string;
  sourceBundle?: SharedNaikParBundle;
}): Promise<{
  ok: boolean;
  syncedToCloud: boolean;
  updatedItem: SharedNaikParItem | null;
  bundle: SharedNaikParBundle | null;
}> {
  const normBranch = normalizeSamplingBranchKey(params.branchKey);
  const localBundle = readSharedNaikParLocal(normBranch);
  const currentBundle =
    params.sourceBundle && params.sourceBundle.items.length > 0
      ? mergeSharedNaikParBundles(localBundle, params.sourceBundle)
      : localBundle;

  const nowMs = Date.now();
  const nowLabel = formatSamplingTimestamp(nowMs);
  const cleanKet = String(params.keterangan || '').trim().slice(0, 400);
  const cleanRtl = String(params.rtl || '').trim().slice(0, 400);
  const cleanUpdater = String(params.updatedByName || 'Staf').trim().slice(0, 120);

  let updatedItem: SharedNaikParItem | null = null;
  const nextItems = currentBundle.items.map((it) => {
    if (it.id === params.itemId || (params.safeKey && it.safeKey === params.safeKey)) {
      updatedItem = {
        ...it,
        keterangan: cleanKet,
        rtl: cleanRtl,
        updatedByName: cleanUpdater,
        updatedAtMs: nowMs,
        updatedAtLabel: nowLabel,
      };
      return updatedItem;
    }
    return it;
  });

  if (!updatedItem) {
    return { ok: false, syncedToCloud: false, updatedItem: null, bundle: null };
  }

  const nextMeta: SharedNaikParMeta | null = currentBundle.meta
    ? {
        ...currentBundle.meta,
        payloadHash: buildNaikParPayloadHash(nextItems),
      }
    : null;
  const nextBundle: SharedNaikParBundle = {
    meta: nextMeta,
    items: nextItems,
  };
  writeSharedNaikParLocal(normBranch, nextBundle);

  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!isOnline) {
    return { ok: true, syncedToCloud: false, updatedItem, bundle: nextBundle };
  }

  const targetItem = updatedItem as SharedNaikParItem;
  const rawItemKey = String(targetItem.safeKey || '').trim();
  const itemKey =
    rawItemKey &&
    rawItemKey !== META_KEY &&
    rawItemKey !== 'meta' &&
    !RESERVED_FIRESTORE_FIELD_RE.test(rawItemKey) &&
    /^[a-zA-Z0-9_-]+$/.test(rawItemKey)
      ? rawItemKey
      : toSafeFirestoreMapKey(targetItem.id, 0);
  const serializedEntry = sanitizeFirestoreDataDeep({
    id: targetItem.id,
    safeKey: itemKey,
    namaNasabah: targetItem.namaNasabah,
    noCenter: targetItem.noCenter,
    namaStaf: targetItem.namaStaf,
    normalizedStaffName:
      targetItem.normalizedStaffName || normalizeSharedStaffName(targetItem.namaStaf),
    staffNik: targetItem.staffNik ? normalizeSharedStaffNik(targetItem.staffNik) : '',
    branchKey: normalizeSamplingBranchKey(targetItem.branchKey || normBranch),
    status: 'Naik PAR',
    jumlahOs: targetItem.jumlahOs,
    hariTanggal: targetItem.hariTanggal,
    noId: targetItem.noId,
    kelompok: targetItem.kelompok,
    jenis: targetItem.jenis,
    keterangan: targetItem.keterangan,
    rtl: targetItem.rtl,
    publishedAtMs: targetItem.publishedAtMs,
    publishedAtLabel: targetItem.publishedAtLabel,
    updatedByName: cleanUpdater,
    updatedAtMs: nowMs,
    updatedAtLabel: nowLabel,
  });

  const attemptUpdate = async (forceRefresh: boolean) => {
    const user = await ensureActiveCloudUser(forceRefresh);
    if (!user?.uid) {
      throw new Error('Firebase Auth belum aktif');
    }
    const docRef = doc(db, FIRESTORE_COLLECTION, FIRESTORE_DOC_ID);
    const snap = await getDoc(docRef);
    if (snap.exists()) {
      await updateDoc(docRef, {
        [`items.${itemKey}`]: serializedEntry,
        updatedByUid: user.uid,
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(docRef, {
        items: sanitizeFirestoreDataDeep(
          serializeBundleToFirestoreItemsMap(nextBundle)
        ),
        updatedByUid: user.uid,
        updatedAt: serverTimestamp(),
      });
    }
  };

  try {
    await attemptUpdate(false);
    return { ok: true, syncedToCloud: true, updatedItem, bundle: nextBundle };
  } catch {
    try {
      await attemptUpdate(true);
      return { ok: true, syncedToCloud: true, updatedItem, bundle: nextBundle };
    } catch (err) {
      console.warn(
        '[Sampling] Gagal menyimpan update catatan Naik PAR ke cloud, tersimpan lokal:',
        err
      );
      return { ok: true, syncedToCloud: false, updatedItem, bundle: nextBundle };
    }
  }
}

export function subscribeSharedNaikParCloud(
  branchKey: string,
  onUpdate: (bundle: SharedNaikParBundle) => void
): Unsubscribe {
  const normBranch = normalizeSamplingBranchKey(branchKey);
  const docRef = doc(db, FIRESTORE_COLLECTION, FIRESTORE_DOC_ID);

  return onSnapshot(
    docRef,
    (snap) => {
      if (!snap.exists()) {
        return;
      }
      const data = snap.data() as { items?: unknown } | undefined;
      const parsed = parseBundleFromFirestoreItemsMap(data?.items, normBranch);
      const pending = readPendingPublishBundle();
      if (parsed.meta || parsed.items.length > 0) {
        if (
          pending?.meta &&
          parsed.meta &&
          pending.meta.publishedAtMs > parsed.meta.publishedAtMs
        ) {
          // Local device has a newer queued publish waiting to flush
          return;
        }
        writeSharedNaikParLocal(normBranch, parsed);
        onUpdate(parsed);
        return;
      }

      if (!pending) {
        const clearedBundle: SharedNaikParBundle = { meta: null, items: [] };
        writeSharedNaikParLocal(normBranch, clearedBundle);
        onUpdate(clearedBundle);
      }
    },
    (err) => {
      console.warn('[Sampling] Listener Naik PAR cloud dilewati:', err);
    }
  );
}

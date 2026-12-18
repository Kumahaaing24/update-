import {
  doc,
  getDoc,
  onSnapshot,
  serverTimestamp,
  setDoc,
  updateDoc,
  type Unsubscribe,
} from 'firebase/firestore';
import { auth, db } from '../../../firebase';
import type { FindingItem } from '../types/report';
import { normalizeSamplingBranchKey } from './samplingPersistence';

export interface SharedNaikParItem {
  id: string;
  safeKey: string;
  namaNasabah: string;
  noCenter: string;
  namaStaf: string;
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

export const SHARED_NAIK_PAR_EVENT = 'mybranch:shared-naik-par-updated';
const SHARED_NAIK_PAR_LS_PREFIX = 'mybranch_shared_sampling_naik_par_v1:';
const FIRESTORE_COLLECTION = 'admState';
const FIRESTORE_DOC_ID = 'sampling_par_naik';
const META_KEY = '__meta__';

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

export function toSafeFirestoreMapKey(rawId: string, indexFallback: number): string {
  const cleaned = String(rawId || '')
    .replace(/[^a-zA-Z0-9_-]/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 110);
  if (!cleaned || cleaned === META_KEY) {
    return `item_${indexFallback}`;
  }
  return `p_${cleaned}`;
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
        item.namaStaf.trim().toUpperCase(),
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
  publishedAtLabel: string
): SharedNaikParItem[] {
  const usedKeys = new Set<string>();
  const result: SharedNaikParItem[] = [];

  for (let i = 0; i < findings.length; i++) {
    const item = findings[i];
    if (item.status !== 'Naik PAR') continue;
    if (checkedTransfers[item.id]) continue;

    let safeKey = toSafeFirestoreMapKey(item.id, i);
    if (usedKeys.has(safeKey)) {
      safeKey = `${safeKey}_${i}`;
    }
    usedKeys.add(safeKey);

    result.push({
      id: item.id,
      safeKey,
      namaNasabah: String(item.namaNasabah || '').trim().slice(0, 160),
      noCenter: String(item.noCenter || '-').trim().slice(0, 40),
      namaStaf: String(item.namaStaf || '-').trim().slice(0, 120),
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
    const staffKey = String(item.namaStaf || 'Tanpa Staf').trim() || 'Tanpa Staf';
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

export function readSharedNaikParLocal(branchKey: string): SharedNaikParBundle {
  try {
    const raw = localStorage.getItem(getLocalStorageKey(branchKey));
    if (!raw) return { meta: null, items: [] };
    const parsed = JSON.parse(raw) as Partial<SharedNaikParBundle> | null;
    if (!parsed || typeof parsed !== 'object') return { meta: null, items: [] };
    const items = Array.isArray(parsed.items)
      ? parsed.items.filter(
          (it): it is SharedNaikParItem =>
            Boolean(it && typeof it === 'object' && it.id && it.namaNasabah)
        )
      : [];
    return {
      meta: parsed.meta && typeof parsed.meta === 'object' ? parsed.meta : null,
      items,
    };
  } catch {
    return { meta: null, items: [] };
  }
}

export function writeSharedNaikParLocal(
  branchKey: string,
  bundle: SharedNaikParBundle
): void {
  try {
    localStorage.setItem(getLocalStorageKey(branchKey), JSON.stringify(bundle));
  } catch {
    // ignore quota errors
  }
  if (typeof window !== 'undefined') {
    window.dispatchEvent(
      new CustomEvent(SHARED_NAIK_PAR_EVENT, {
        detail: {
          branchKey: normalizeSamplingBranchKey(branchKey),
          bundle,
        },
      })
    );
  }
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
    if (key === META_KEY) {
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
    items.push({
      id: String(row.id || key),
      safeKey: String(row.safeKey || key),
      namaNasabah: String(row.namaNasabah || ''),
      noCenter: String(row.noCenter || '-'),
      namaStaf: String(row.namaStaf || '-'),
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
  if (bundle.meta) {
    out[META_KEY] = {
      branchKey: bundle.meta.branchKey,
      publishedAtMs: bundle.meta.publishedAtMs,
      publishedAtLabel: bundle.meta.publishedAtLabel,
      publishedByName: bundle.meta.publishedByName,
      publishedByRole: bundle.meta.publishedByRole,
      transactionDateLabel: bundle.meta.transactionDateLabel,
      payloadHash: bundle.meta.payloadHash,
      totalItems: bundle.items.length,
      staffCount: bundle.meta.staffCount,
      revision: bundle.meta.revision,
    };
  }
  for (let i = 0; i < bundle.items.length; i++) {
    const item = bundle.items[i];
    const key = item.safeKey || toSafeFirestoreMapKey(item.id, i);
    out[key] = {
      id: item.id,
      safeKey: key,
      namaNasabah: item.namaNasabah,
      noCenter: item.noCenter,
      namaStaf: item.namaStaf,
      status: 'Naik PAR',
      jumlahOs: item.jumlahOs,
      hariTanggal: item.hariTanggal,
      noId: item.noId,
      kelompok: item.kelompok,
      jenis: item.jenis,
      keterangan: item.keterangan,
      rtl: item.rtl,
      publishedAtMs: item.publishedAtMs,
      publishedAtLabel: item.publishedAtLabel,
      updatedByName: item.updatedByName || '',
      updatedAtMs: item.updatedAtMs || 0,
      updatedAtLabel: item.updatedAtLabel || '',
    };
  }
  return out;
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
}): Promise<PublishSharedNaikParResult> {
  const normBranch = normalizeSamplingBranchKey(params.branchKey);
  const nowMs = Date.now();
  const nowLabel = formatSamplingTimestamp(nowMs);
  const items = buildSharedNaikParItems(
    params.findings,
    params.checkedTransfers,
    nowMs,
    nowLabel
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

  const currentUser = auth.currentUser;
  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!currentUser || !isOnline) {
    return {
      ok: true,
      syncedToCloud: false,
      bundle,
      staffGroupsCount,
      message: !isOnline
        ? `Tersimpan lokal (${items.length} Naik PAR untuk ${staffGroupsCount} staf). Akan siap dibagikan saat koneksi online.`
        : `Tersimpan lokal (${items.length} Naik PAR untuk ${staffGroupsCount} staf). Sesi cloud belum aktif.`,
    };
  }

  try {
    const docRef = doc(db, FIRESTORE_COLLECTION, FIRESTORE_DOC_ID);
    const itemsMap = serializeBundleToFirestoreItemsMap(bundle);
    await setDoc(docRef, {
      items: itemsMap,
      updatedByUid: currentUser.uid,
      updatedAt: serverTimestamp(),
    });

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
      message: `${items.length} data Naik PAR berhasil dibagikan ke ${staffGroupsCount} staf cabang.`,
    };
  } catch (err) {
    console.warn('[Sampling] Gagal sinkronisasi Naik PAR ke cloud, fallback lokal digunakan:', err);
    return {
      ok: true,
      syncedToCloud: false,
      bundle,
      staffGroupsCount,
      message: `Tersimpan lokal (${items.length} Naik PAR untuk ${staffGroupsCount} staf). Sinkronisasi cloud tertunda.`,
    };
  }
}

export async function updateSharedNaikParItemNotes(params: {
  branchKey: string;
  itemId: string;
  safeKey?: string;
  keterangan: string;
  rtl: string;
  updatedByName: string;
}): Promise<{ ok: boolean; syncedToCloud: boolean; updatedItem: SharedNaikParItem | null }> {
  const normBranch = normalizeSamplingBranchKey(params.branchKey);
  const currentBundle = readSharedNaikParLocal(normBranch);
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
    return { ok: false, syncedToCloud: false, updatedItem: null };
  }

  const nextMeta = currentBundle.meta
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

  const currentUser = auth.currentUser;
  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!currentUser || !isOnline) {
    return { ok: true, syncedToCloud: false, updatedItem };
  }

  try {
    const docRef = doc(db, FIRESTORE_COLLECTION, FIRESTORE_DOC_ID);
    const snap = await getDoc(docRef);
    const targetItem = updatedItem as SharedNaikParItem;
    const itemKey = targetItem.safeKey || toSafeFirestoreMapKey(targetItem.id, 0);
    const serializedEntry = {
      id: targetItem.id,
      safeKey: itemKey,
      namaNasabah: targetItem.namaNasabah,
      noCenter: targetItem.noCenter,
      namaStaf: targetItem.namaStaf,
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
    };

    if (snap.exists()) {
      await updateDoc(docRef, {
        [`items.${itemKey}`]: serializedEntry,
        updatedByUid: currentUser.uid,
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(docRef, {
        items: serializeBundleToFirestoreItemsMap(nextBundle),
        updatedByUid: currentUser.uid,
        updatedAt: serverTimestamp(),
      });
    }

    return { ok: true, syncedToCloud: true, updatedItem };
  } catch (err) {
    console.warn('[Sampling] Gagal menyimpan update catatan Naik PAR ke cloud, tersimpan lokal:', err);
    return { ok: true, syncedToCloud: false, updatedItem };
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
      if (!snap.exists()) return;
      const data = snap.data() as { items?: unknown } | undefined;
      const parsed = parseBundleFromFirestoreItemsMap(data?.items, normBranch);
      if (parsed.meta || parsed.items.length > 0) {
        writeSharedNaikParLocal(normBranch, parsed);
        onUpdate(parsed);
      }
    },
    (err) => {
      console.warn('[Sampling] Listener Naik PAR cloud dilewati:', err);
    }
  );
}

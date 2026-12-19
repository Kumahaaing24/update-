import {
  deleteDoc,
  doc,
  getDoc,
  onSnapshot,
  serverTimestamp,
  setDoc,
  updateDoc,
  type Unsubscribe,
} from 'firebase/firestore';
import { auth, db, ensureFirebaseAuth } from '../../../firebase';
import type {
  DataTransferRow,
  DetilTransaksiRow,
  ManualParResolution,
  PendapatanMemberRow,
  PendapatanSavingsRow,
  ReportKind,
  UploadedFileRecord,
} from '../types/report';
import { normalizeSamplingBranchKey } from './samplingPersistence';
import {
  formatSamplingTimestamp,
  sanitizeFirestoreDataDeep,
} from './sharedNaikParSync';

export const SAMPLING_SESSIONS_COLLECTION = 'samplingSessions';
export const SAMPLING_SESSION_DOC_ID = 'main';
export const SAMPLING_CHUNKS_SUBCOLLECTION = 'chunks';

const MAX_CHUNK_ROWS = 900;
const MAX_CHUNK_BYTES = 420_000;
const MAX_CHUNKS = 40;
const MAX_FILES = 500;
const MAX_MANUAL_RESOLUTIONS = 500;
const MAX_NOTE_ENTRIES = 2000;
const MAX_ID_LIST = 2000;

export type SamplingChunkKind =
  | 'pendapatanMembers'
  | 'pendapatanSavings'
  | 'detilRows'
  | 'transferRows';

export interface SamplingNoteEntry {
  k: string;
  v: string;
}

export interface SharedSamplingSessionMeta {
  branchKey: string;
  uploadedByName: string;
  uploadedAt: string;
  uploadedAtMs: number;
  revision: number;
  dataRevision: number;
  chunkCount: number;
  hasAnalyzed: boolean;
  isCleared: boolean;
  updatedByUid: string;
}

export interface SharedSamplingDatasets {
  pendapatanMembers: PendapatanMemberRow[];
  pendapatanSavings: PendapatanSavingsRow[];
  detilRows: DetilTransaksiRow[];
  transferRows: DataTransferRow[];
}

export interface SharedSamplingCloudSnapshot {
  meta: SharedSamplingSessionMeta;
  uploadedFiles: UploadedFileRecord[];
  manualNotes: Record<string, string>;
  rtlNotes: Record<string, string>;
  sukarelaNotes: Record<string, string>;
  hariRayaNotes: Record<string, string>;
  checkedTransfers: Record<string, boolean>;
  checkedDobelAngsuran: Record<string, boolean>;
  manualResolutions: ManualParResolution[];
}

export interface SharedSamplingFullPayload {
  branchKey: string;
  uploadedByName: string;
  uploadedAt: string;
  uploadedAtMs: number;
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
  hasAnalyzed: boolean;
}

export interface SharedSamplingAnnotationsPayload {
  manualNotes: Record<string, string>;
  rtlNotes: Record<string, string>;
  sukarelaNotes: Record<string, string>;
  hariRayaNotes: Record<string, string>;
  checkedTransfers: Record<string, boolean>;
  checkedDobelAngsuran: Record<string, boolean>;
  manualResolutions: ManualParResolution[];
  hasAnalyzed: boolean;
}

export interface SharedSamplingSyncResult {
  ok: boolean;
  revision: number;
  dataRevision: number;
  errorCode?: 'offline' | 'auth' | 'permission-denied' | 'unknown';
  message?: string;
}

function safeStr(val: unknown, maxLen: number): string {
  return String(val ?? '').slice(0, maxLen);
}

function safeNum(val: unknown): number {
  const n = Number(val);
  return Number.isFinite(n) ? n : 0;
}

function safeNonNegInt(val: unknown): number {
  const n = Math.round(Number(val));
  return Number.isFinite(n) && n >= 0 ? n : 0;
}

function serializeNoteEntries(
  map: Record<string, string>
): SamplingNoteEntry[] {
  const out: SamplingNoteEntry[] = [];
  for (const [rawKey, rawVal] of Object.entries(map || {})) {
    const k = String(rawKey || '').slice(0, 240);
    const v = String(rawVal ?? '').slice(0, 500);
    if (!k || !v.trim()) continue;
    out.push({ k, v });
    if (out.length >= MAX_NOTE_ENTRIES) break;
  }
  return out;
}

function parseNoteEntries(raw: unknown): Record<string, string> {
  const out: Record<string, string> = {};
  if (!Array.isArray(raw)) return out;
  for (const entry of raw) {
    if (!entry || typeof entry !== 'object') continue;
    const item = entry as Partial<SamplingNoteEntry>;
    if (typeof item.k === 'string' && item.k && typeof item.v === 'string') {
      out[item.k] = item.v;
    }
  }
  return out;
}

function serializeCheckedIds(map: Record<string, boolean>): string[] {
  const out: string[] = [];
  for (const [rawKey, checked] of Object.entries(map || {})) {
    if (!checked) continue;
    const k = String(rawKey || '').slice(0, 240);
    if (!k) continue;
    out.push(k);
    if (out.length >= MAX_ID_LIST) break;
  }
  return out;
}

function parseCheckedIds(raw: unknown): Record<string, boolean> {
  const out: Record<string, boolean> = {};
  if (!Array.isArray(raw)) return out;
  for (const entry of raw) {
    if (typeof entry === 'string' && entry) {
      out[entry] = true;
    }
  }
  return out;
}

function sanitizeUploadedFiles(
  files: UploadedFileRecord[]
): UploadedFileRecord[] {
  const out: UploadedFileRecord[] = [];
  for (const f of files || []) {
    if (!f || !f.fileId) continue;
    const kind: ReportKind =
      f.kind === 'detil_transaksi' || f.kind === 'data_transfer'
        ? f.kind
        : 'pendapatan';
    out.push({
      fileId: safeStr(f.fileId, 160),
      fileName: safeStr(f.fileName, 240),
      kind,
      noCenter: safeStr(f.noCenter, 64),
      namaCenter: safeStr(f.namaCenter, 160),
      hariTanggal: safeStr(f.hariTanggal, 120),
      namaStaf: safeStr(f.namaStaf, 120),
      totalRowsEvaluated: safeNonNegInt(f.totalRowsEvaluated),
    });
    if (out.length >= MAX_FILES) break;
  }
  return sanitizeFirestoreDataDeep(out);
}

function parseUploadedFiles(raw: unknown): UploadedFileRecord[] {
  if (!Array.isArray(raw)) return [];
  const out: UploadedFileRecord[] = [];
  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const f = item as Partial<UploadedFileRecord>;
    if (!f.fileId) continue;
    const kind: ReportKind =
      f.kind === 'detil_transaksi' || f.kind === 'data_transfer'
        ? f.kind
        : 'pendapatan';
    out.push({
      fileId: String(f.fileId),
      fileName: String(f.fileName || ''),
      kind,
      noCenter: String(f.noCenter || '-'),
      namaCenter: String(f.namaCenter || '-'),
      hariTanggal: String(f.hariTanggal || '-'),
      namaStaf: String(f.namaStaf || '-'),
      totalRowsEvaluated: safeNonNegInt(f.totalRowsEvaluated),
    });
  }
  return out;
}

function sanitizeManualResolutions(
  items: ManualParResolution[]
): ManualParResolution[] {
  const out: ManualParResolution[] = [];
  for (const mr of items || []) {
    if (!mr || !mr.id) continue;
    out.push({
      id: safeStr(mr.id, 160),
      namaAnggota: safeStr(mr.namaAnggota, 200),
      namaStaf: safeStr(mr.namaStaf, 120),
      jumlahOs: safeNum(mr.jumlahOs),
      keterangan: safeStr(mr.keterangan, 500),
      hariTanggal: safeStr(mr.hariTanggal, 120),
      createdAt: safeNonNegInt(mr.createdAt),
    });
    if (out.length >= MAX_MANUAL_RESOLUTIONS) break;
  }
  return sanitizeFirestoreDataDeep(out);
}

function parseManualResolutions(raw: unknown): ManualParResolution[] {
  if (!Array.isArray(raw)) return [];
  const out: ManualParResolution[] = [];
  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const mr = item as Partial<ManualParResolution>;
    if (!mr.id) continue;
    out.push({
      id: String(mr.id),
      namaAnggota: String(mr.namaAnggota || ''),
      namaStaf: String(mr.namaStaf || ''),
      jumlahOs: safeNum(mr.jumlahOs),
      keterangan: String(mr.keterangan || ''),
      hariTanggal: String(mr.hariTanggal || ''),
      createdAt: safeNonNegInt(mr.createdAt),
    });
  }
  return out;
}

function sanitizePendapatanMemberRow(
  row: PendapatanMemberRow
): PendapatanMemberRow {
  return {
    rowKey: safeStr(row.rowKey, 240),
    fileId: safeStr(row.fileId, 160),
    fileName: safeStr(row.fileName, 240),
    noCenter: safeStr(row.noCenter, 64),
    normCenter: safeStr(row.normCenter, 64),
    namaCenter: safeStr(row.namaCenter, 160),
    hariTanggal: safeStr(row.hariTanggal, 120),
    namaStaf: safeStr(row.namaStaf, 120),
    kelompok: safeStr(row.kelompok, 64),
    noId: safeStr(row.noId, 64),
    normId: safeStr(row.normId, 64),
    namaNasabah: safeStr(row.namaNasabah, 200),
    normName: safeStr(row.normName, 200),
    jenis: safeStr(row.jenis, 64),
    mgKe: safeNum(row.mgKe),
    mgReal: safeNum(row.mgReal),
    balance: safeNum(row.balance),
    dept: safeNum(row.dept),
  };
}

function sanitizePendapatanSavingsRow(
  row: PendapatanSavingsRow
): PendapatanSavingsRow {
  return {
    rowKey: safeStr(row.rowKey, 240),
    fileId: safeStr(row.fileId, 160),
    fileName: safeStr(row.fileName, 240),
    noCenter: safeStr(row.noCenter, 64),
    normCenter: safeStr(row.normCenter, 64),
    namaCenter: safeStr(row.namaCenter, 160),
    hariTanggal: safeStr(row.hariTanggal, 120),
    namaStaf: safeStr(row.namaStaf, 120),
    kelompok: safeStr(row.kelompok, 64),
    noId: safeStr(row.noId, 64),
    normId: safeStr(row.normId, 64),
    namaNasabah: safeStr(row.namaNasabah, 200),
    normName: safeStr(row.normName, 200),
    loansDept: safeNum(row.loansDept),
    wajibDept: safeNum(row.wajibDept),
    sukarelaBalance: safeNum(row.sukarelaBalance),
    sukarelaDept: safeNum(row.sukarelaDept),
    sukarelaWithd: safeNum(row.sukarelaWithd),
    hariRayaBalance: safeNum(row.hariRayaBalance),
    hariRayaDept: safeNum(row.hariRayaDept),
    hariRayaWithd: safeNum(row.hariRayaWithd),
  };
}

function sanitizeDetilRow(row: DetilTransaksiRow): DetilTransaksiRow {
  const out: DetilTransaksiRow = {
    fileId: safeStr(row.fileId, 160),
    fileName: safeStr(row.fileName, 240),
    noCenter: safeStr(row.noCenter, 64),
    normCenter: safeStr(row.normCenter, 64),
    clientId: safeStr(row.clientId, 64),
    normId: safeStr(row.normId, 64),
    namaNasabah: safeStr(row.namaNasabah, 200),
    normName: safeStr(row.normName, 200),
    pencairan: safeNum(row.pencairan),
    dnr: safeNum(row.dnr),
    cicilan: safeNum(row.cicilan),
    pokok: safeNum(row.pokok),
  };
  if (row.wajib !== undefined) {
    out.wajib = safeNum(row.wajib);
  }
  if (row.sukarelaWithd !== undefined) {
    out.sukarelaWithd = safeNum(row.sukarelaWithd);
  }
  return out;
}

function sanitizeTransferRow(row: DataTransferRow): DataTransferRow {
  return {
    fileId: safeStr(row.fileId, 160),
    fileName: safeStr(row.fileName, 240),
    noCenter: safeStr(row.noCenter, 64),
    normCenter: safeStr(row.normCenter, 64),
    noId: safeStr(row.noId, 64),
    normId: safeStr(row.normId, 64),
    namaNasabah: safeStr(row.namaNasabah, 200),
    normName: safeStr(row.normName, 200),
    kelompok: safeStr(row.kelompok, 64),
    nominalCash: safeNum(row.nominalCash),
    nominalTf: safeNum(row.nominalTf),
    keterangan: safeStr(row.keterangan, 400),
    namaStaf: safeStr(row.namaStaf, 120),
  };
}

interface PreparedChunk {
  kind: SamplingChunkKind;
  rows: Record<string, unknown>[];
}

function packRowsIntoChunks<T extends object>(
  kind: SamplingChunkKind,
  rows: T[],
  out: PreparedChunk[]
): void {
  if (!rows || rows.length === 0) return;

  let currentBatch: Record<string, unknown>[] = [];
  let currentBytes = 0;

  for (let i = 0; i < rows.length; i++) {
    if (out.length >= MAX_CHUNKS) break;
    const cleanRow = sanitizeFirestoreDataDeep(
      rows[i] as unknown as Record<string, unknown>
    );
    const estBytes = JSON.stringify(cleanRow).length + 32;

    if (
      currentBatch.length > 0 &&
      (currentBatch.length >= MAX_CHUNK_ROWS ||
        currentBytes + estBytes > MAX_CHUNK_BYTES)
    ) {
      out.push({ kind, rows: currentBatch });
      currentBatch = [];
      currentBytes = 0;
      if (out.length >= MAX_CHUNKS) break;
    }

    currentBatch.push(cleanRow);
    currentBytes += estBytes;
  }

  if (currentBatch.length > 0 && out.length < MAX_CHUNKS) {
    out.push({ kind, rows: currentBatch });
  }
}

function buildPreparedChunks(payload: SharedSamplingDatasets): PreparedChunk[] {
  const chunks: PreparedChunk[] = [];
  packRowsIntoChunks(
    'pendapatanMembers',
    (payload.pendapatanMembers || []).map(sanitizePendapatanMemberRow),
    chunks
  );
  packRowsIntoChunks(
    'pendapatanSavings',
    (payload.pendapatanSavings || []).map(sanitizePendapatanSavingsRow),
    chunks
  );
  packRowsIntoChunks(
    'detilRows',
    (payload.detilRows || []).map(sanitizeDetilRow),
    chunks
  );
  packRowsIntoChunks(
    'transferRows',
    (payload.transferRows || []).map(sanitizeTransferRow),
    chunks
  );
  return chunks;
}

async function ensureSamplingAuthAndDelegate(params: {
  forceRefreshToken?: boolean;
  ensureDelegateSession?: () => Promise<void>;
}): Promise<string> {
  const isOnline = typeof navigator === 'undefined' || navigator.onLine;
  if (!isOnline) {
    throw Object.assign(new Error('Perangkat sedang offline'), {
      code: 'unavailable',
    });
  }
  const user = await ensureFirebaseAuth({
    allowAnonymous: true,
    forceRefreshToken: Boolean(params.forceRefreshToken),
  });
  const uid = String(user?.uid || auth.currentUser?.uid || '').trim();
  if (!uid) {
    throw Object.assign(new Error('Firebase Auth belum aktif'), {
      code: 'unauthenticated',
    });
  }
  if (params.ensureDelegateSession) {
    try {
      await params.ensureDelegateSession();
    } catch {
      // Non-fatal for Google-authenticated Manager/Delegate accounts
    }
  }
  return uid;
}

function classifyCloudError(err: unknown): {
  errorCode: 'offline' | 'auth' | 'permission-denied' | 'unknown';
  message: string;
} {
  const code = String((err as { code?: unknown } | null)?.code || '').toLowerCase();
  const rawMsg = String(err instanceof Error ? err.message : err || '').trim();
  const lower = rawMsg.toLowerCase();

  if (
    code.includes('permission-denied') ||
    lower.includes('permission-denied') ||
    lower.includes('insufficient permissions')
  ) {
    return {
      errorCode: 'permission-denied',
      message:
        'Akses Firestore ditolak (permission-denied) saat menyinkronkan Sampling.',
    };
  }
  if (
    code.includes('unauthenticated') ||
    lower.includes('firebase auth belum aktif')
  ) {
    return {
      errorCode: 'auth',
      message: 'Sesi autentikasi cloud belum aktif untuk menyinkronkan Sampling.',
    };
  }
  if (
    code.includes('unavailable') ||
    lower.includes('offline') ||
    lower.includes('network') ||
    lower.includes('failed to fetch')
  ) {
    return {
      errorCode: 'offline',
      message: 'Koneksi internet terputus. Sinkronisasi Sampling akan dicoba ulang saat online.',
    };
  }
  return {
    errorCode: 'unknown',
    message: rawMsg || 'Gagal menyinkronkan data Sampling ke cloud.',
  };
}

function parseSamplingSessionDoc(
  rawData: Record<string, unknown>,
  fallbackBranchKey: string
): SharedSamplingCloudSnapshot {
  const meta: SharedSamplingSessionMeta = {
    branchKey: normalizeSamplingBranchKey(
      typeof rawData.branchKey === 'string'
        ? rawData.branchKey
        : fallbackBranchKey
    ),
    uploadedByName:
      typeof rawData.uploadedByName === 'string'
        ? rawData.uploadedByName.trim()
        : '',
    uploadedAt:
      typeof rawData.uploadedAt === 'string' ? rawData.uploadedAt.trim() : '',
    uploadedAtMs: safeNonNegInt(rawData.uploadedAtMs),
    revision: safeNonNegInt(rawData.revision),
    dataRevision: safeNonNegInt(rawData.dataRevision),
    chunkCount: Math.min(MAX_CHUNKS, safeNonNegInt(rawData.chunkCount)),
    hasAnalyzed: Boolean(rawData.hasAnalyzed),
    isCleared: Boolean(rawData.isCleared),
    updatedByUid:
      typeof rawData.updatedByUid === 'string' ? rawData.updatedByUid : '',
  };

  return {
    meta,
    uploadedFiles: parseUploadedFiles(rawData.uploadedFiles),
    manualNotes: parseNoteEntries(rawData.manualNoteEntries),
    rtlNotes: parseNoteEntries(rawData.rtlNoteEntries),
    sukarelaNotes: parseNoteEntries(rawData.sukarelaNoteEntries),
    hariRayaNotes: parseNoteEntries(rawData.hariRayaNoteEntries),
    checkedTransfers: parseCheckedIds(rawData.checkedTransferIds),
    checkedDobelAngsuran: parseCheckedIds(rawData.checkedDobelAngsuranIds),
    manualResolutions: parseManualResolutions(rawData.manualResolutions),
  };
}

function buildEmptySessionPayload(params: {
  branchKey: string;
  revision: number;
  dataRevision: number;
  isCleared: boolean;
  uid: string;
}) {
  return {
    branchKey: normalizeSamplingBranchKey(params.branchKey),
    uploadedByName: '',
    uploadedAt: '',
    uploadedAtMs: 0,
    revision: safeNonNegInt(params.revision),
    dataRevision: safeNonNegInt(params.dataRevision),
    chunkCount: 0,
    hasAnalyzed: false,
    isCleared: params.isCleared,
    uploadedFiles: [],
    manualNoteEntries: [],
    rtlNoteEntries: [],
    sukarelaNoteEntries: [],
    hariRayaNoteEntries: [],
    checkedTransferIds: [],
    checkedDobelAngsuranIds: [],
    manualResolutions: [],
    updatedByUid: params.uid,
    updatedAt: serverTimestamp(),
  };
}

export async function saveSharedSamplingFullToCloud(
  payload: SharedSamplingFullPayload,
  options?: {
    previousRevision?: number;
    ensureDelegateSession?: () => Promise<void>;
  }
): Promise<SharedSamplingSyncResult> {
  const normBranch = normalizeSamplingBranchKey(payload.branchKey);
  const sessionRef = doc(
    db,
    SAMPLING_SESSIONS_COLLECTION,
    SAMPLING_SESSION_DOC_ID
  );

  const attemptWrite = async (
    forceRefreshToken: boolean
  ): Promise<{ revision: number; dataRevision: number }> => {
    const uid = await ensureSamplingAuthAndDelegate({
      forceRefreshToken,
      ensureDelegateSession: options?.ensureDelegateSession,
    });

    let docExists = false;
    let existingRevision = 0;
    let existingDataRevision = 0;
    let existingChunkCount = 0;

    try {
      const existingSnap = await getDoc(sessionRef);
      if (existingSnap.exists()) {
        docExists = true;
        const d = existingSnap.data() as Record<string, unknown>;
        existingRevision = safeNonNegInt(d.revision);
        existingDataRevision = safeNonNegInt(d.dataRevision);
        existingChunkCount = safeNonNegInt(d.chunkCount);
      }
    } catch {
      // Proceed even if pre-read fails transiently
    }

    const nextRev = Math.max(
      Date.now(),
      (options?.previousRevision || 0) + 1,
      existingRevision + 1,
      existingDataRevision + 1
    );

    const preparedChunks = buildPreparedChunks({
      pendapatanMembers: payload.pendapatanMembers,
      pendapatanSavings: payload.pendapatanSavings,
      detilRows: payload.detilRows,
      transferRows: payload.transferRows,
    });

    // Ensure parent SamplingSession doc exists before writing chunk subcollection (Master Gate)
    if (!docExists && preparedChunks.length > 0) {
      await setDoc(
        sessionRef,
        buildEmptySessionPayload({
          branchKey: normBranch,
          revision: 0,
          dataRevision: 0,
          isCleared: false,
          uid,
        })
      );
    }

    // Write chunks in controlled parallel batches of 4
    const BATCH_SIZE = 4;
    for (let start = 0; start < preparedChunks.length; start += BATCH_SIZE) {
      const slice = preparedChunks.slice(start, start + BATCH_SIZE);
      await Promise.all(
        slice.map((chunk, offset) => {
          const chunkIndex = start + offset;
          const chunkRef = doc(
            db,
            SAMPLING_SESSIONS_COLLECTION,
            SAMPLING_SESSION_DOC_ID,
            SAMPLING_CHUNKS_SUBCOLLECTION,
            `c${chunkIndex}`
          );
          return setDoc(chunkRef, {
            sessionId: SAMPLING_SESSION_DOC_ID,
            chunkIndex,
            dataRevision: nextRev,
            kind: chunk.kind,
            rows: sanitizeFirestoreDataDeep(chunk.rows),
            updatedByUid: uid,
            updatedAt: serverTimestamp(),
          });
        })
      );
    }

    const cleanUploadedFiles = sanitizeUploadedFiles(payload.uploadedFiles);
    const hasActiveFiles = cleanUploadedFiles.length > 0;
    const cleanUploader = hasActiveFiles
      ? safeStr(payload.uploadedByName.trim(), 120)
      : '';
    const cleanUploadedAt = hasActiveFiles
      ? safeStr(
          payload.uploadedAt.trim() || formatSamplingTimestamp(Date.now()),
          120
        )
      : '';
    const cleanUploadedAtMs = hasActiveFiles
      ? safeNonNegInt(payload.uploadedAtMs || Date.now())
      : 0;

    // Atomically publish new session metadata pointing to the freshly written chunks
    await setDoc(sessionRef, {
      branchKey: normBranch,
      uploadedByName: cleanUploader,
      uploadedAt: cleanUploadedAt,
      uploadedAtMs: cleanUploadedAtMs,
      revision: nextRev,
      dataRevision: nextRev,
      chunkCount: preparedChunks.length,
      hasAnalyzed: Boolean(payload.hasAnalyzed),
      isCleared: false,
      uploadedFiles: cleanUploadedFiles,
      manualNoteEntries: sanitizeFirestoreDataDeep(
        serializeNoteEntries(payload.manualNotes)
      ),
      rtlNoteEntries: sanitizeFirestoreDataDeep(
        serializeNoteEntries(payload.rtlNotes)
      ),
      sukarelaNoteEntries: sanitizeFirestoreDataDeep(
        serializeNoteEntries(payload.sukarelaNotes)
      ),
      hariRayaNoteEntries: sanitizeFirestoreDataDeep(
        serializeNoteEntries(payload.hariRayaNotes)
      ),
      checkedTransferIds: sanitizeFirestoreDataDeep(
        serializeCheckedIds(payload.checkedTransfers)
      ),
      checkedDobelAngsuranIds: sanitizeFirestoreDataDeep(
        serializeCheckedIds(payload.checkedDobelAngsuran)
      ),
      manualResolutions: sanitizeManualResolutions(payload.manualResolutions),
      updatedByUid: uid,
      updatedAt: serverTimestamp(),
    });

    // Best-effort cleanup of excess old chunks if previous upload had more chunks
    if (existingChunkCount > preparedChunks.length) {
      const cleanupPromises: Promise<void>[] = [];
      for (
        let idx = preparedChunks.length;
        idx < Math.min(existingChunkCount, MAX_CHUNKS);
        idx++
      ) {
        const oldChunkRef = doc(
          db,
          SAMPLING_SESSIONS_COLLECTION,
          SAMPLING_SESSION_DOC_ID,
          SAMPLING_CHUNKS_SUBCOLLECTION,
          `c${idx}`
        );
        cleanupPromises.push(
          deleteDoc(oldChunkRef).catch(() => {
            // ignore non-critical cleanup errors
          })
        );
      }
      void Promise.all(cleanupPromises);
    }

    return { revision: nextRev, dataRevision: nextRev };
  };

  try {
    const res = await attemptWrite(false);
    return { ok: true, revision: res.revision, dataRevision: res.dataRevision };
  } catch (firstErr) {
    console.warn(
      '[Sampling] Percobaan pertama sinkronisasi data Sampling ke Firestore gagal, mencoba refresh sesi:',
      firstErr
    );
    try {
      const res = await attemptWrite(true);
      return {
        ok: true,
        revision: res.revision,
        dataRevision: res.dataRevision,
      };
    } catch (secondErr) {
      console.warn(
        '[Sampling] Sinkronisasi data Sampling ke Firestore gagal:',
        secondErr
      );
      const classified = classifyCloudError(secondErr);
      return {
        ok: false,
        revision: options?.previousRevision || 0,
        dataRevision: options?.previousRevision || 0,
        errorCode: classified.errorCode,
        message: classified.message,
      };
    }
  }
}

export async function saveSharedSamplingAnnotationsToCloud(
  annotations: SharedSamplingAnnotationsPayload,
  options: {
    branchKey: string;
    previousRevision?: number;
    previousDataRevision?: number;
    ensureDelegateSession?: () => Promise<void>;
  }
): Promise<SharedSamplingSyncResult> {
  const normBranch = normalizeSamplingBranchKey(options.branchKey);
  const sessionRef = doc(
    db,
    SAMPLING_SESSIONS_COLLECTION,
    SAMPLING_SESSION_DOC_ID
  );

  const attemptUpdate = async (
    forceRefreshToken: boolean
  ): Promise<{ revision: number; dataRevision: number }> => {
    const uid = await ensureSamplingAuthAndDelegate({
      forceRefreshToken,
      ensureDelegateSession: options.ensureDelegateSession,
    });

    const existingSnap = await getDoc(sessionRef);
    const existingData = existingSnap.exists()
      ? (existingSnap.data() as Record<string, unknown>)
      : null;
    const existingRevision = existingData
      ? safeNonNegInt(existingData.revision)
      : 0;
    const existingDataRevision = existingData
      ? safeNonNegInt(existingData.dataRevision)
      : 0;

    const nextRev = Math.max(
      Date.now(),
      (options.previousRevision || 0) + 1,
      existingRevision + 1
    );

    const commonFields = {
      revision: nextRev,
      hasAnalyzed: Boolean(annotations.hasAnalyzed),
      manualNoteEntries: sanitizeFirestoreDataDeep(
        serializeNoteEntries(annotations.manualNotes)
      ),
      rtlNoteEntries: sanitizeFirestoreDataDeep(
        serializeNoteEntries(annotations.rtlNotes)
      ),
      sukarelaNoteEntries: sanitizeFirestoreDataDeep(
        serializeNoteEntries(annotations.sukarelaNotes)
      ),
      hariRayaNoteEntries: sanitizeFirestoreDataDeep(
        serializeNoteEntries(annotations.hariRayaNotes)
      ),
      checkedTransferIds: sanitizeFirestoreDataDeep(
        serializeCheckedIds(annotations.checkedTransfers)
      ),
      checkedDobelAngsuranIds: sanitizeFirestoreDataDeep(
        serializeCheckedIds(annotations.checkedDobelAngsuran)
      ),
      manualResolutions: sanitizeManualResolutions(
        annotations.manualResolutions
      ),
      updatedByUid: uid,
      updatedAt: serverTimestamp(),
    };

    if (existingSnap.exists() && existingData && !existingData.isCleared) {
      await updateDoc(sessionRef, commonFields);
      return { revision: nextRev, dataRevision: existingDataRevision };
    }

    // If session doc doesn't exist yet (or was cleared, e.g., user added a manual resolution before uploading files)
    await setDoc(sessionRef, {
      ...buildEmptySessionPayload({
        branchKey: normBranch,
        revision: nextRev,
        dataRevision: existingDataRevision,
        isCleared: false,
        uid,
      }),
      ...commonFields,
    });
    return { revision: nextRev, dataRevision: existingDataRevision };
  };

  try {
    const res = await attemptUpdate(false);
    return { ok: true, revision: res.revision, dataRevision: res.dataRevision };
  } catch {
    try {
      const res = await attemptUpdate(true);
      return {
        ok: true,
        revision: res.revision,
        dataRevision: res.dataRevision,
      };
    } catch (err) {
      console.warn(
        '[Sampling] Gagal menyinkronkan catatan/centang Sampling ke cloud:',
        err
      );
      const classified = classifyCloudError(err);
      return {
        ok: false,
        revision: options.previousRevision || 0,
        dataRevision: options.previousDataRevision || 0,
        errorCode: classified.errorCode,
        message: classified.message,
      };
    }
  }
}

export async function clearSharedSamplingSessionInCloud(params: {
  branchKey: string;
  previousRevision?: number;
  ensureDelegateSession?: () => Promise<void>;
}): Promise<SharedSamplingSyncResult> {
  const normBranch = normalizeSamplingBranchKey(params.branchKey);
  const sessionRef = doc(
    db,
    SAMPLING_SESSIONS_COLLECTION,
    SAMPLING_SESSION_DOC_ID
  );

  const attemptClear = async (
    forceRefreshToken: boolean
  ): Promise<{ revision: number; dataRevision: number }> => {
    const uid = await ensureSamplingAuthAndDelegate({
      forceRefreshToken,
      ensureDelegateSession: params.ensureDelegateSession,
    });

    let existingRevision = 0;
    let existingChunkCount = 0;
    try {
      const existingSnap = await getDoc(sessionRef);
      if (existingSnap.exists()) {
        const d = existingSnap.data() as Record<string, unknown>;
        existingRevision = safeNonNegInt(d.revision);
        existingChunkCount = safeNonNegInt(d.chunkCount);
      }
    } catch {
      // continue to clear session doc
    }

    const nextRev = Math.max(
      Date.now(),
      (params.previousRevision || 0) + 1,
      existingRevision + 1
    );

    await setDoc(
      sessionRef,
      buildEmptySessionPayload({
        branchKey: normBranch,
        revision: nextRev,
        dataRevision: nextRev,
        isCleared: true,
        uid,
      })
    );

    if (existingChunkCount > 0) {
      const cleanup: Promise<void>[] = [];
      for (let idx = 0; idx < Math.min(existingChunkCount, MAX_CHUNKS); idx++) {
        const chunkRef = doc(
          db,
          SAMPLING_SESSIONS_COLLECTION,
          SAMPLING_SESSION_DOC_ID,
          SAMPLING_CHUNKS_SUBCOLLECTION,
          `c${idx}`
        );
        cleanup.push(
          deleteDoc(chunkRef).catch(() => {
            // non-fatal cleanup
          })
        );
      }
      void Promise.all(cleanup);
    }

    return { revision: nextRev, dataRevision: nextRev };
  };

  try {
    const res = await attemptClear(false);
    return { ok: true, revision: res.revision, dataRevision: res.dataRevision };
  } catch (firstErr) {
    console.warn(
      '[Sampling] Percobaan pertama reset sesi Sampling di Firestore gagal, mencoba refresh sesi:',
      firstErr
    );
    try {
      const res = await attemptClear(true);
      return {
        ok: true,
        revision: res.revision,
        dataRevision: res.dataRevision,
      };
    } catch (secondErr) {
      console.warn(
        '[Sampling] Gagal mereset sesi Sampling di Firestore:',
        secondErr
      );
      const classified = classifyCloudError(secondErr);
      return {
        ok: false,
        revision: params.previousRevision || 0,
        dataRevision: params.previousRevision || 0,
        errorCode: classified.errorCode,
        message: classified.message,
      };
    }
  }
}

export async function fetchSharedSamplingDatasetsFromCloud(
  chunkCount: number,
  expectedDataRevision: number
): Promise<SharedSamplingDatasets | null> {
  const safeCount = Math.min(MAX_CHUNKS, Math.max(0, Math.round(chunkCount)));
  if (safeCount === 0) {
    return {
      pendapatanMembers: [],
      pendapatanSavings: [],
      detilRows: [],
      transferRows: [],
    };
  }

  const chunkRefs = Array.from({ length: safeCount }, (_, idx) =>
    doc(
      db,
      SAMPLING_SESSIONS_COLLECTION,
      SAMPLING_SESSION_DOC_ID,
      SAMPLING_CHUNKS_SUBCOLLECTION,
      `c${idx}`
    )
  );

  const snaps = await Promise.all(chunkRefs.map((ref) => getDoc(ref)));
  const pendapatanMembers: PendapatanMemberRow[] = [];
  const pendapatanSavings: PendapatanSavingsRow[] = [];
  const detilRows: DetilTransaksiRow[] = [];
  const transferRows: DataTransferRow[] = [];

  for (const snap of snaps) {
    if (!snap.exists()) return null;
    const data = snap.data() as Record<string, unknown>;
    const chunkDataRev = safeNonNegInt(data.dataRevision);
    if (expectedDataRevision > 0 && chunkDataRev !== expectedDataRevision) {
      // Another upload is currently overwriting chunks; wait for its completion snapshot
      return null;
    }
    const kind = String(data.kind || '') as SamplingChunkKind;
    const rows = Array.isArray(data.rows) ? data.rows : [];
    if (kind === 'pendapatanMembers') {
      pendapatanMembers.push(...(rows as PendapatanMemberRow[]));
    } else if (kind === 'pendapatanSavings') {
      pendapatanSavings.push(...(rows as PendapatanSavingsRow[]));
    } else if (kind === 'detilRows') {
      detilRows.push(...(rows as DetilTransaksiRow[]));
    } else if (kind === 'transferRows') {
      transferRows.push(...(rows as DataTransferRow[]));
    }
  }

  return {
    pendapatanMembers,
    pendapatanSavings,
    detilRows,
    transferRows,
  };
}

export function subscribeSharedSamplingSessionCloud(
  branchKey: string,
  onUpdate: (snapshot: SharedSamplingCloudSnapshot) => void,
  onError?: (err: unknown) => void
): Unsubscribe {
  const normBranch = normalizeSamplingBranchKey(branchKey);
  const sessionRef = doc(
    db,
    SAMPLING_SESSIONS_COLLECTION,
    SAMPLING_SESSION_DOC_ID
  );

  return onSnapshot(
    sessionRef,
    (snap) => {
      if (!snap.exists()) return;
      const rawData = snap.data() as Record<string, unknown> | undefined;
      if (!rawData) return;

      const parsed = parseSamplingSessionDoc(rawData, normBranch);
      // Ignore empty bootstrap document created transiently right before chunk writes finish
      if (
        parsed.meta.revision === 0 &&
        !parsed.meta.isCleared &&
        parsed.meta.chunkCount === 0 &&
        parsed.uploadedFiles.length === 0 &&
        parsed.manualResolutions.length === 0
      ) {
        return;
      }
      onUpdate(parsed);
    },
    (err) => {
      console.warn('[Sampling] Listener sesi Sampling cloud dilewati:', err);
      onError?.(err);
    }
  );
}

import {
  collection,
  deleteDoc,
  deleteField,
  doc,
  getDoc,
  getDocFromServer,
  getDocs,
  getDocsFromServer,
  limit,
  query,
  serverTimestamp,
  setDoc,
  Timestamp,
  updateDoc,
  where,
  writeBatch,
} from 'firebase/firestore';
import {
  auth,
  BOOTSTRAP_ADMIN_EMAIL,
  db,
  ensureFirebaseAuth,
  extractFirebaseErrorDetails,
  handleFirestoreError,
  isFirebaseConfigured,
  OperationType,
} from '../firebase';
import { DEFAULT_ACCESS_CODE } from '../constants/loanMargins';
import {
  normalizeAccessCode,
  normalizeIdentityText,
  normalizeNikText,
  sha256Hex,
} from '../utils/authCrypto';
import {
  buildStableAdmChecklistKey,
  buildStableAdmKekuranganKey,
  isAdmKekuranganChecklistKey,
  isAsmenPosition,
  isMsaOrFsaPosition,
  isTamuPosition,
  sanitizeLainLainRange,
  sanitizeMonitoringColumns,
  sanitizeParColumns,
  sanitizeParThresholds,
  sanitizePencairanColumns,
  sanitizeRekapSheetConfig,
  sanitizeTableCustomizations,
} from '../utils/excelParser';
import { serializeAnnualProgressToCloudRows } from '../utils/annualProgressParser';
import { normalizeNotificationSound } from '../utils/notificationSound';
import type {
  AdmChecklistItem,
  AdmChecklistMap,
  AdmLocalDraftItem,
  AdminNotification,
  AnnualProgressData,
  CustomObrolanScriptsMap,
  ExcelDataState,
  ExcelSheetsMap,
  LainLainRangeConfig,
  ManagerAssignedTarget,
  MarginTables,
  MonitoringColumnsConfig,
  MonitoringCompletedEntry,
  MonitoringCompletedMap,
  NotificationSoundId,
  ParColumnsConfig,
  ParEstimationEntry,
  ParThresholdsConfig,
  PencairanColumnsConfig,
  RekapSheetConfig,
  StaffAccessOverridesMap,
  StaffMissionItem,
  StaffTargetReport,
  StaffTargetSnapshot,
  TableCustomizationsMap,
  UserProfile,
} from '../types/branch';

export const MONITORING_COMPLETED_BRANCH_ID = 'main';
export const ANNUAL_PROGRESS_DOC_ID = 'PROGRES_TAHUNAN';

export const SHEET_DOC_ID_MAP: Record<keyof ExcelSheetsMap, string> = {
  BULANAN: 'BULANAN',
  TAHUNAN: 'TAHUNAN',
  'DETAIL PAR': 'DETAIL_PAR',
  'DETAIL MONITORING': 'DETAIL_MONITORING',
  'DETAIL PENCAIRAN DAN TPK': 'DETAIL_PENCAIRAN',
  ADM: 'ADM',
  'LAIN-LAIN': 'LAIN_LAIN',
  SPL: 'SPL',
  CTAP: 'CTAP',
  MASTER: 'MASTER',
};

export const DOC_ID_TO_SHEET_NAME: Record<string, keyof ExcelSheetsMap> = {
  BULANAN: 'BULANAN',
  TAHUNAN: 'TAHUNAN',
  DETAIL_PAR: 'DETAIL PAR',
  DETAIL_MONITORING: 'DETAIL MONITORING',
  DETAIL_PENCAIRAN: 'DETAIL PENCAIRAN DAN TPK',
  ADM: 'ADM',
  LAIN_LAIN: 'LAIN-LAIN',
  SPL: 'SPL',
  CTAP: 'CTAP',
  MASTER: 'MASTER',
};

function sanitizePrimitive(val: unknown): string | number | boolean {
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : 0;
  }
  if (typeof val === 'boolean') return val;
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    return Number.isNaN(val.getTime()) ? '' : val.toISOString();
  }
  return String(val).slice(0, 500);
}

function sanitizeFirestoreKey(rawKey: string, maxLen = 80): string {
  const trimmed = String(rawKey || '').slice(0, maxLen);
  if (!trimmed) return '';
  if (/^__.*__$/.test(trimmed)) {
    const inner = trimmed.replace(/^_+|_+$/g, '') || 'empty';
    return `col_${inner}`.slice(0, maxLen);
  }
  return trimmed;
}

function deepNormalizeForFirestore(value: unknown): unknown {
  if (
    value === undefined ||
    typeof value === 'function' ||
    typeof value === 'symbol'
  ) {
    return undefined;
  }
  if (value === null) return null;
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : 0;
  }
  if (typeof value === 'boolean' || typeof value === 'string') {
    return value;
  }
  if (value instanceof Date) {
    return Number.isNaN(value.getTime()) ? '' : value.toISOString();
  }
  if (Array.isArray(value)) {
    const out: unknown[] = [];
    for (let i = 0; i < value.length; i += 1) {
      const normalizedItem = deepNormalizeForFirestore(value[i]);
      if (normalizedItem !== undefined) {
        out.push(normalizedItem);
      }
    }
    return out;
  }
  if (typeof value === 'object') {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
      const safeKey = sanitizeFirestoreKey(k, 120);
      if (!safeKey || v === undefined) continue;
      const normalizedVal = deepNormalizeForFirestore(v);
      if (normalizedVal === undefined) continue;
      out[safeKey] = normalizedVal;
    }
    return out;
  }
  return String(value);
}

export function sanitizeFirestorePayload<T>(payload: T): T {
  const normalized = deepNormalizeForFirestore(payload);
  return JSON.parse(JSON.stringify(normalized ?? {})) as T;
}

function sanitizeMarginTablesForFirestore(
  raw: unknown
): Record<string, unknown> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    return {};
  }
  const cleaned = deepNormalizeForFirestore(raw);
  if (!cleaned || typeof cleaned !== 'object' || Array.isArray(cleaned)) {
    return {};
  }
  return cleaned as Record<string, unknown>;
}

async function resolveActiveAuthUidForWrite(
  fallbackUid?: string,
  options?: { allowAnonymous?: boolean }
): Promise<string> {
  try {
    if (typeof auth.authStateReady === 'function') {
      await auth.authStateReady();
    }
  } catch {
    // ignore authStateReady errors and fall back to currentUser
  }
  const existingUid = String(auth.currentUser?.uid || '').trim();
  if (existingUid) return existingUid;
  if (options?.allowAnonymous) {
    try {
      const authUser = await ensureFirebaseAuth({ allowAnonymous: true });
      const ensuredUid = String(authUser?.uid || '').trim();
      if (ensuredUid) return ensuredUid;
    } catch {
      // fall through to fallbackUid
    }
  }
  return String(fallbackUid || '').trim();
}

export async function ensureDelegateSessionInCloud(params: {
  nik?: string;
  name?: string;
  fallbackNames?: string[];
}): Promise<{ ok: boolean; uid: string }> {
  if (!isFirebaseConfigured) return { ok: false, uid: '' };
  const authUser = await ensureFirebaseAuth({ allowAnonymous: true });
  const uid = String(authUser?.uid || '').trim();
  if (!uid) return { ok: false, uid: '' };

  const cleanNik = String(params.nik || '').trim();
  const candidateNames = Array.from(
    new Set(
      [params.name, ...(Array.isArray(params.fallbackNames) ? params.fallbackNames : [])]
        .map((n) => String(n || '').trim())
        .filter(Boolean)
    )
  );
  if (!cleanNik || cleanNik === '-' || candidateNames.length === 0) {
    return { ok: false, uid };
  }

  let lastErr: unknown = null;
  for (const candidateName of candidateNames) {
    try {
      const loginHash = await getStaffLoginIndexId(cleanNik, candidateName);
      if (!loginHash) continue;
      await setDoc(doc(db, 'delegateSessions', uid), {
        uid,
        loginHash,
        updatedAt: serverTimestamp(),
      });
      return { ok: true, uid };
    } catch (err) {
      lastErr = err;
    }
  }
  if (lastErr) {
    console.warn('[DelegateSession Sync Skipped]', lastErr);
  }
  return { ok: false, uid };
}

export async function clearDelegateSessionInCloud(): Promise<void> {
  if (!isFirebaseConfigured) return;
  const uid = String(auth.currentUser?.uid || '').trim();
  if (!uid) return;
  try {
    await deleteDoc(doc(db, 'delegateSessions', uid));
  } catch {
    // ignore cleanup errors on logout
  }
}

function trimTrailingEmptyPrimitives(
  arr: (string | number | boolean)[]
): (string | number | boolean)[] {
  let end = arr.length;
  while (end > 0 && arr[end - 1] === '') {
    end -= 1;
  }
  return arr.slice(0, end);
}

function sanitizeRowForFirestore(
  row: Record<string, unknown>,
  rowIndex: number,
  options?: { dropDuplicateNamedKeys?: boolean }
): Record<string, unknown> {
  const clean: Record<string, unknown> = {};
  const dropDuplicateNamedKeys = Boolean(options?.dropDuplicateNamedKeys);
  const hasColsArray = Array.isArray(row._cols);

  for (const [k, v] of Object.entries(row || {})) {
    const safeKey = sanitizeFirestoreKey(k, 80);
    if (!safeKey) continue;
    if (safeKey === '_colHeaders' && rowIndex > 0) {
      continue;
    }
    if (
      dropDuplicateNamedKeys &&
      hasColsArray &&
      safeKey !== '_cols' &&
      safeKey !== '_colHeaders' &&
      safeKey !== '_rowIndex' &&
      safeKey !== '_sheet'
    ) {
      continue;
    }

    if (Array.isArray(v)) {
      const maxLen = Math.min(v.length, 120);
      const safeArr: (string | number | boolean)[] = [];
      for (let i = 0; i < maxLen; i += 1) {
        safeArr.push(sanitizePrimitive(v[i]));
      }
      clean[safeKey] =
        safeKey === '_cols' ? trimTrailingEmptyPrimitives(safeArr) : safeArr;
    } else if (v && typeof v === 'object') {
      if (v instanceof Date) {
        clean[safeKey] = sanitizePrimitive(v);
      }
      continue;
    } else {
      const prim = sanitizePrimitive(v);
      if (prim === '' && hasColsArray && /^COL_\d+$/i.test(safeKey)) {
        continue;
      }
      if (prim === '' && dropDuplicateNamedKeys) {
        continue;
      }
      clean[safeKey] = prim;
    }
  }
  return clean;
}

export async function saveBranchConfigToCloud(params: {
  uid: string;
  profile: UserProfile;
  excelData: ExcelDataState;
  branchNotes: string[];
  marginTables: MarginTables;
  notificationSound?: NotificationSoundId;
  lainLainRange?: LainLainRangeConfig;
  monitoringColumns?: MonitoringColumnsConfig;
  parColumns?: ParColumnsConfig;
  pencairanColumns?: PencairanColumnsConfig;
  bulananConfig?: RekapSheetConfig;
  tahunanConfig?: RekapSheetConfig;
  parThresholds?: ParThresholdsConfig;
  tableCustomizations?: TableCustomizationsMap;
  customObrolanScripts?: CustomObrolanScriptsMap;
  staffAccessOverrides?: StaffAccessOverridesMap;
  ownerEmail?: string;
  ownerNik?: string;
  ownerName?: string;
  branchName?: string;
  shareRevision?: number;
  sharedAtLabel?: string;
  sharedByName?: string;
}): Promise<void> {
  if (!isFirebaseConfigured) {
    return;
  }
  const path = 'branchConfig/main';
  const resolvedUid = await resolveActiveAuthUidForWrite(params.uid, {
    allowAnonymous: true,
  });
  if (!auth.currentUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi autentikasi Firebase belum aktif untuk menulis ke cloud.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }

  const resolvedShareRevision =
    typeof params.shareRevision === 'number' && Number.isFinite(params.shareRevision)
      ? Math.max(0, Math.floor(params.shareRevision))
      : typeof params.excelData?.shareRevision === 'number' &&
        Number.isFinite(params.excelData.shareRevision)
      ? Math.max(0, Math.floor(params.excelData.shareRevision))
      : undefined;
  const resolvedSharedAtLabel = String(
    params.sharedAtLabel ?? params.excelData?.sharedAtLabel ?? ''
  )
    .trim()
    .slice(0, 120);
  const resolvedSharedByName = String(
    params.sharedByName ?? params.excelData?.sharedByName ?? ''
  )
    .trim()
    .slice(0, 120);
  const resolvedLainLainRange = sanitizeLainLainRange(params.lainLainRange);
  const resolvedMonitoringColumns = sanitizeMonitoringColumns(
    params.monitoringColumns
  );
  const resolvedParColumns = sanitizeParColumns(params.parColumns);
  const resolvedPencairanColumns = sanitizePencairanColumns(
    params.pencairanColumns
  );
  const resolvedBulananConfig = sanitizeRekapSheetConfig(params.bulananConfig);
  const resolvedTahunanConfig = sanitizeRekapSheetConfig(params.tahunanConfig);
  const resolvedParThresholds = sanitizeParThresholds(params.parThresholds);
  const resolvedTableCustomizations = sanitizeTableCustomizations(
    params.tableCustomizations
  );
  const resolvedNotificationSound = normalizeNotificationSound(
    params.notificationSound
  );

  const safeNotes = (Array.isArray(params.branchNotes) ? params.branchNotes : [])
    .filter((n) => n !== undefined && n !== null)
    .slice(0, 100)
    .map((n) => String(n).slice(0, 500));

  const safeMarginTables = sanitizeMarginTablesForFirestore(params.marginTables);
  const cleanOwnerEmail = String(params.ownerEmail ?? '')
    .trim()
    .toLowerCase()
    .slice(0, 200);
  const cleanOwnerNik = String(params.ownerNik ?? '').trim().slice(0, 64);
  const cleanOwnerName = String(params.ownerName ?? '')
    .trim()
    .toUpperCase()
    .slice(0, 120);
  const cleanBranchName =
    params.branchName !== undefined
      ? String(params.branchName ?? '').trim().slice(0, 120)
      : undefined;

  const cleanPayload = sanitizeFirestorePayload({
    name:
      String(params.profile?.name ?? '').trim().slice(0, 120) ||
      cleanOwnerName ||
      'MANAJER CABANG',
    idTitle: String(params.profile?.idTitle ?? '').slice(0, 160),
    ...(cleanOwnerEmail ? { ownerEmail: cleanOwnerEmail } : {}),
    ...(cleanOwnerNik ? { ownerNik: cleanOwnerNik } : {}),
    ...(cleanOwnerName ? { ownerName: cleanOwnerName } : {}),
    ...(cleanBranchName !== undefined ? { branchName: cleanBranchName } : {}),
    motivation: String(params.profile?.motivation ?? '').slice(0, 1000),
    lastUpdate: String(params.profile?.lastUpdate ?? '').slice(0, 120),
    fileName: String(params.excelData?.fileName ?? '').slice(0, 200),
    uploadedAt: String(params.excelData?.uploadedAt ?? '').slice(0, 120),
    branchNotes: safeNotes,
    marginTables: safeMarginTables,
    notificationSound: resolvedNotificationSound,
    lainLainRange: resolvedLainLainRange,
    monitoringColumns: resolvedMonitoringColumns,
    parColumns: resolvedParColumns,
    pencairanColumns: resolvedPencairanColumns,
    bulananConfig: resolvedBulananConfig,
    tahunanConfig: resolvedTahunanConfig,
    parThresholds: resolvedParThresholds,
    ...(params.tableCustomizations !== undefined
      ? { tableCustomizations: resolvedTableCustomizations }
      : {}),
    ...(params.customObrolanScripts !== undefined
      ? {
          customObrolanScripts: sanitizeCustomObrolanScripts(
            params.customObrolanScripts
          ),
        }
      : {}),
    ...(params.staffAccessOverrides !== undefined
      ? {
          staffAccessOverrides: sanitizeStaffAccessOverrides(
            params.staffAccessOverrides
          ),
        }
      : {}),
    ...(resolvedShareRevision !== undefined
      ? { shareRevision: resolvedShareRevision }
      : {}),
    ...(params.sharedAtLabel !== undefined || resolvedSharedAtLabel
      ? { sharedAtLabel: resolvedSharedAtLabel }
      : {}),
    ...(params.sharedByName !== undefined || resolvedSharedByName
      ? { sharedByName: resolvedSharedByName }
      : {}),
    updatedByUid: resolvedUid,
  });

  try {
    await setDoc(
      doc(db, 'branchConfig', 'main'),
      {
        ...cleanPayload,
        updatedAt: serverTimestamp(),
      },
      { merge: true }
    );
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export function sanitizeStaffAccessOverrides(
  raw?: Record<string, unknown> | null
): StaffAccessOverridesMap {
  const result: StaffAccessOverridesMap = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    return result;
  }
  const entries = Object.entries(raw);
  let count = 0;
  for (const [key, val] of entries) {
    if (count >= 200) break;
    const cleanKey = String(key ?? '').trim().slice(0, 120);
    if (!cleanKey || /^__.*__$/.test(cleanKey)) continue;
    if (val !== 'FULL' && val !== 'SELECTED') continue;
    result[cleanKey] = val;
    count += 1;
  }
  return result;
}

export function sanitizeCustomObrolanScripts(
  raw?: Record<string, unknown> | null
): CustomObrolanScriptsMap {
  const result: CustomObrolanScriptsMap = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    return result;
  }
  const entries = Object.entries(raw);
  let count = 0;
  for (const [key, val] of entries) {
    if (count >= 40) break;
    const cleanKey = String(key ?? '').trim();
    if (!/^[a-zA-Z0-9_-]{1,64}$/.test(cleanKey)) continue;
    if (!val || typeof val !== 'object' || Array.isArray(val)) continue;
    const rec = val as Record<string, unknown>;
    const label = String(rec.label ?? '').trim().slice(0, 120);
    const text = String(rec.text ?? '').trim().slice(0, 1500);
    if (!label && !text) continue;
    const updatedBy = String(rec.updatedBy ?? '').trim().slice(0, 120);
    const updatedAt = String(rec.updatedAt ?? '').trim().slice(0, 64);
    result[cleanKey] = {
      label,
      text,
      ...(updatedBy ? { updatedBy } : {}),
      ...(updatedAt ? { updatedAt } : {}),
    };
    count += 1;
  }
  return result;
}

export async function saveCustomObrolanScriptsToCloud(
  scripts: CustomObrolanScriptsMap
): Promise<void> {
  const path = 'branchConfig/main';
  const authUser = await ensureFirebaseAuth();
  if (!authUser || !authUser.uid) {
    const authErr = Object.assign(
      new Error('Sesi autentikasi Firebase belum aktif untuk menyimpan contoh obrolan.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }
  const cleanScripts = sanitizeCustomObrolanScripts(scripts);
  const cleanPayload = sanitizeFirestorePayload({
    customObrolanScripts: cleanScripts,
    updatedByUid: authUser.uid,
  });
  try {
    await setDoc(
      doc(db, 'branchConfig', 'main'),
      {
        ...cleanPayload,
        updatedAt: serverTimestamp(),
      },
      { merge: true }
    );
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function saveBranchShareMetadataToCloud(params: {
  uid: string;
  fileName: string;
  uploadedAt: string;
  lastUpdate: string;
  shareRevision: number;
  sharedAtLabel: string;
  sharedByName: string;
}): Promise<boolean> {
  if (!isFirebaseConfigured) return false;
  const path = 'branchConfig/main';
  const resolvedUid = await resolveActiveAuthUidForWrite(params.uid, {
    allowAnonymous: true,
  });
  if (!auth.currentUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi autentikasi Firebase belum aktif untuk memperbarui metadata unggahan.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }
  const cleanPayload = sanitizeFirestorePayload({
    fileName: String(params.fileName ?? '').slice(0, 200),
    uploadedAt: String(params.uploadedAt ?? '').slice(0, 120),
    lastUpdate: String(params.lastUpdate ?? '').slice(0, 120),
    shareRevision:
      typeof params.shareRevision === 'number' && Number.isFinite(params.shareRevision)
        ? Math.max(0, Math.floor(params.shareRevision))
        : 0,
    sharedAtLabel: String(params.sharedAtLabel ?? '').trim().slice(0, 120),
    sharedByName: String(params.sharedByName ?? '').trim().slice(0, 120),
    updatedByUid: resolvedUid,
  });
  try {
    await updateDoc(doc(db, 'branchConfig', 'main'), {
      ...cleanPayload,
      updatedAt: serverTimestamp(),
    });
    return true;
  } catch (error) {
    const code = (error as { code?: string } | null)?.code || '';
    if (code === 'not-found') {
      return false;
    }
    handleFirestoreError(error, OperationType.WRITE, path);
    return false;
  }
}

export async function clearExcelUploadMetadataInCloud(
  uid: string
): Promise<boolean> {
  const path = 'branchConfig/main';
  const resolvedUid = await resolveActiveAuthUidForWrite(uid, {
    allowAnonymous: true,
  });
  if (!auth.currentUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi autentikasi Firebase belum aktif untuk memperbarui cloud.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }
  const cleanPayload = sanitizeFirestorePayload({
    fileName: '',
    uploadedAt: '',
    lastUpdate: '',
    shareRevision: 0,
    sharedAtLabel: '',
    sharedByName: '',
    updatedByUid: resolvedUid,
  });
  try {
    await updateDoc(doc(db, 'branchConfig', 'main'), {
      ...cleanPayload,
      updatedAt: serverTimestamp(),
    });
    return true;
  } catch (error) {
    const code = (error as { code?: string } | null)?.code || '';
    if (code === 'not-found') {
      return false;
    }
    handleFirestoreError(error, OperationType.WRITE, path);
    return false;
  }
}

export async function saveAnnualShareMetadataToCloud(params: {
  uid: string;
  annualFileName: string;
  annualUploadedAt: string;
  annualShareRevision: number;
  annualSharedAtLabel: string;
  annualSharedByName: string;
}): Promise<boolean> {
  if (!isFirebaseConfigured) return false;
  const path = 'branchConfig/main';
  const resolvedUid = await resolveActiveAuthUidForWrite(params.uid, {
    allowAnonymous: true,
  });
  if (!auth.currentUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi autentikasi Firebase belum aktif untuk memperbarui metadata Progres Tahunan.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }
  const cleanPayload = sanitizeFirestorePayload({
    annualFileName: String(params.annualFileName ?? '').slice(0, 200),
    annualUploadedAt: String(params.annualUploadedAt ?? '').slice(0, 120),
    annualShareRevision:
      typeof params.annualShareRevision === 'number' &&
      Number.isFinite(params.annualShareRevision)
        ? Math.max(0, Math.floor(params.annualShareRevision))
        : 0,
    annualSharedAtLabel: String(params.annualSharedAtLabel ?? '')
      .trim()
      .slice(0, 120),
    annualSharedByName: String(params.annualSharedByName ?? '')
      .trim()
      .slice(0, 120),
    updatedByUid: resolvedUid,
  });
  try {
    await updateDoc(doc(db, 'branchConfig', 'main'), {
      ...cleanPayload,
      updatedAt: serverTimestamp(),
    });
    return true;
  } catch (error) {
    const code = (error as { code?: string } | null)?.code || '';
    if (code === 'not-found') {
      return false;
    }
    handleFirestoreError(error, OperationType.WRITE, path);
    return false;
  }
}

export async function clearAnnualUploadMetadataInCloud(
  uid: string
): Promise<boolean> {
  if (!isFirebaseConfigured) return false;
  const path = 'branchConfig/main';
  const resolvedUid = await resolveActiveAuthUidForWrite(uid, {
    allowAnonymous: true,
  });
  if (!auth.currentUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi autentikasi Firebase belum aktif untuk menghapus metadata Progres Tahunan.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }
  const cleanPayload = sanitizeFirestorePayload({
    annualFileName: '',
    annualUploadedAt: '',
    annualShareRevision: 0,
    annualSharedAtLabel: '',
    annualSharedByName: '',
    updatedByUid: resolvedUid,
  });
  try {
    await updateDoc(doc(db, 'branchConfig', 'main'), {
      ...cleanPayload,
      updatedAt: serverTimestamp(),
    });
    return true;
  } catch (error) {
    const code = (error as { code?: string } | null)?.code || '';
    if (code === 'not-found') {
      return false;
    }
    handleFirestoreError(error, OperationType.WRITE, path);
    return false;
  }
}

const MAX_SHEET_PAYLOAD_BYTES = 850_000;

export async function saveBranchSheetsToCloud(params: {
  uid: string;
  excelData: ExcelDataState;
}): Promise<void> {
  const resolvedUid = await resolveActiveAuthUidForWrite(params.uid, {
    allowAnonymous: true,
  });
  if (!auth.currentUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi autentikasi Firebase belum aktif untuk menyimpan sheet cabang.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, 'branchSheets');
  }

  const entries = Object.entries(SHEET_DOC_ID_MAP) as [
    keyof ExcelSheetsMap,
    string,
  ][];

  for (const [sheetKey, docId] of entries) {
    const rawRows = Array.isArray(params.excelData?.sheets?.[sheetKey])
      ? params.excelData.sheets[sheetKey].slice(0, 2000)
      : [];

    let safeRows = rawRows.map((r, idx) =>
      sanitizeRowForFirestore((r || {}) as Record<string, unknown>, idx)
    );

    const buildCleanDoc = (rowsToSave: Record<string, unknown>[]) =>
      sanitizeFirestorePayload({
        sheetKey,
        fileName: String(params.excelData?.fileName ?? '').slice(0, 200),
        uploadedAtLabel: String(params.excelData?.uploadedAt ?? '').slice(0, 120),
        rowCount: rowsToSave.length,
        rows: rowsToSave,
        updatedByUid: resolvedUid,
      });

    let cleanDoc = buildCleanDoc(safeRows);
    const estimatedBytes = new Blob([JSON.stringify(cleanDoc)]).size;
    if (estimatedBytes > MAX_SHEET_PAYLOAD_BYTES && rawRows.length > 0) {
      safeRows = rawRows.map((r, idx) =>
        sanitizeRowForFirestore((r || {}) as Record<string, unknown>, idx, {
          dropDuplicateNamedKeys: true,
        })
      );
      cleanDoc = buildCleanDoc(safeRows);
    }

    const path = `branchSheets/${docId}`;
    try {
      await setDoc(doc(db, 'branchSheets', docId), {
        ...cleanDoc,
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, path);
    }
  }
}

export async function saveAnnualProgressToCloud(params: {
  uid: string;
  annualData: AnnualProgressData;
}): Promise<void> {
  const path = `branchSheets/${ANNUAL_PROGRESS_DOC_ID}`;
  const resolvedUid = await resolveActiveAuthUidForWrite(params.uid, {
    allowAnonymous: true,
  });
  if (!auth.currentUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi autentikasi Firebase belum aktif untuk menyimpan progres tahunan.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }
  const rows = serializeAnnualProgressToCloudRows(params.annualData).slice(
    0,
    2000
  );
  const cleanDoc = sanitizeFirestorePayload({
    sheetKey: ANNUAL_PROGRESS_DOC_ID,
    fileName: String(params.annualData?.fileName ?? '').slice(0, 200),
    uploadedAtLabel: String(params.annualData?.uploadedAt ?? '').slice(0, 120),
    rowCount: rows.length,
    rows,
    updatedByUid: resolvedUid,
  });
  try {
    await setDoc(doc(db, 'branchSheets', ANNUAL_PROGRESS_DOC_ID), {
      ...cleanDoc,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function deleteAnnualProgressInCloud(): Promise<void> {
  const path = `branchSheets/${ANNUAL_PROGRESS_DOC_ID}`;
  await ensureFirebaseAuth({ allowAnonymous: true });
  try {
    await deleteDoc(doc(db, 'branchSheets', ANNUAL_PROGRESS_DOC_ID));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

function sanitizeAdmChecklistItemForCloud(
  item: Partial<AdmChecklistItem> | undefined | null
): Record<string, unknown> {
  const base: Record<string, unknown> = {
    done: Boolean(item?.done),
    note: String(item?.note ?? '').slice(0, 500),
    completedAt: String(item?.completedAt ?? '').slice(0, 80),
    returnedByAdmin: Boolean(item?.returnedByAdmin),
  };
  if (item?.adminNote !== undefined) {
    base.adminNote = String(item.adminNote ?? '').slice(0, 500);
  }
  if (
    typeof item?.returnedAtMs === 'number' &&
    Number.isFinite(item.returnedAtMs)
  ) {
    base.returnedAtMs = Math.floor(item.returnedAtMs);
  }
  if (item?.returnedByName !== undefined) {
    base.returnedByName = String(item.returnedByName ?? '').slice(0, 120);
  }
  if (item?.verifiedByAdmin !== undefined) {
    base.verifiedByAdmin = Boolean(item.verifiedByAdmin);
  }
  if (
    typeof item?.verifiedAtMs === 'number' &&
    Number.isFinite(item.verifiedAtMs)
  ) {
    base.verifiedAtMs = Math.floor(item.verifiedAtMs);
  }
  if (item?.verifiedByName !== undefined) {
    base.verifiedByName = String(item.verifiedByName ?? '').slice(0, 120);
  }
  if (item?.monitoringKey) {
    const cleanKey = sanitizeFirestoreKey(String(item.monitoringKey), 100);
    if (cleanKey) {
      base.monitoringKey = cleanKey;
    }
  }
  return sanitizeFirestorePayload(base);
}

function sanitizeMonitoringCompletedKey(rawKey: string): string {
  const cleaned = String(rawKey || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 100);
  return cleaned;
}

function sanitizeMonitoringCompletedEntryForCloud(
  entry: Partial<MonitoringCompletedEntry> | undefined | null,
  fallbackKey: string
): Record<string, unknown> | null {
  const safeKey = sanitizeMonitoringCompletedKey(entry?.key || fallbackKey);
  if (!safeKey) return null;

  const updatedAt =
    String(entry?.updatedAt || '').trim().slice(0, 80) ||
    new Date().toISOString();
  const cleanManualNote = String(entry?.manualNote || '').trim().slice(0, 300);
  const cleanAdminNote = String(entry?.adminNote || '').trim().slice(0, 300);

  const compact: Record<string, unknown> = {
    key: safeKey,
    status: 'OKE',
    updatedAt,
  };
  if (cleanManualNote) {
    compact.manualNote = cleanManualNote;
  }
  if (cleanAdminNote) {
    compact.adminNote = cleanAdminNote;
  }
  return sanitizeFirestorePayload(compact);
}

export function parseMonitoringCompletedRegistryDoc(
  rawData: Record<string, unknown> | undefined | null
): MonitoringCompletedMap {
  const out: MonitoringCompletedMap = {};
  const rawItems =
    rawData &&
    rawData.items &&
    typeof rawData.items === 'object' &&
    !Array.isArray(rawData.items)
      ? (rawData.items as Record<string, unknown>)
      : {};

  for (const [k, v] of Object.entries(rawItems)) {
    if (!v || typeof v !== 'object' || Array.isArray(v)) continue;
    const obj = v as Record<string, unknown>;
    if (String(obj.status || '').toUpperCase() !== 'OKE') continue;
    const safeKey = sanitizeMonitoringCompletedKey(String(obj.key || k));
    if (!safeKey) continue;
    const manualNote = String(obj.manualNote || '').trim().slice(0, 300);
    const adminNote = String(obj.adminNote || '').trim().slice(0, 300);
    out[safeKey] = {
      key: safeKey,
      status: 'OKE',
      updatedAt: String(obj.updatedAt || '').trim().slice(0, 80),
      ...(manualNote ? { manualNote } : {}),
      ...(adminNote ? { adminNote } : {}),
    };
  }
  return out;
}

export async function fetchMonitoringCompletedRegistryFromCloud(
  branchId: string = MONITORING_COMPLETED_BRANCH_ID
): Promise<MonitoringCompletedMap> {
  const safeBranchId = sanitizeFirestoreKey(branchId, 64) || 'main';
  const path = `monitoring_completed/${safeBranchId}`;
  try {
    const authUser = await ensureFirebaseAuth({ allowAnonymous: true });
    if (!authUser) return {};
    const snap = await getDoc(doc(db, 'monitoring_completed', safeBranchId));
    if (!snap.exists()) return {};
    return parseMonitoringCompletedRegistryDoc(
      snap.data() as Record<string, unknown>
    );
  } catch (error) {
    console.warn(`[Fetch ${path} Failed]`, error);
    return {};
  }
}

export async function saveMonitoringCompletedUpsertsToCloud(params: {
  uid?: string;
  upserts: MonitoringCompletedMap;
  branchId?: string;
}): Promise<void> {
  const safeBranchId =
    sanitizeFirestoreKey(params.branchId || MONITORING_COMPLETED_BRANCH_ID, 64) ||
    'main';
  const path = `monitoring_completed/${safeBranchId}`;
  const sanitizedItems: Record<string, Record<string, unknown>> = {};
  for (const [k, val] of Object.entries(params.upserts || {})) {
    const safeKey = sanitizeMonitoringCompletedKey(val?.key || k);
    if (!safeKey) continue;
    const compact = sanitizeMonitoringCompletedEntryForCloud(val, safeKey);
    if (compact) {
      sanitizedItems[safeKey] = compact;
    }
  }
  if (Object.keys(sanitizedItems).length === 0) return;

  const authUser = await ensureFirebaseAuth({ allowAnonymous: true });
  const resolvedUid = String(authUser?.uid || params.uid || '').trim();
  if (!authUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi Firebase Auth belum aktif untuk menyimpan riwayat monitoring.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }

  try {
    await setDoc(
      doc(db, 'monitoring_completed', safeBranchId),
      {
        ...sanitizeFirestorePayload({
          items: sanitizedItems,
          updatedByUid: resolvedUid,
        }),
        updatedAt: serverTimestamp(),
      },
      { merge: true }
    );
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function removeMonitoringCompletedKeyFromCloud(params: {
  uid?: string;
  monitoringKey: string;
  branchId?: string;
}): Promise<void> {
  const safeKey = sanitizeMonitoringCompletedKey(params.monitoringKey);
  if (!safeKey) return;
  const safeBranchId =
    sanitizeFirestoreKey(params.branchId || MONITORING_COMPLETED_BRANCH_ID, 64) ||
    'main';
  const path = `monitoring_completed/${safeBranchId}`;

  const authUser = await ensureFirebaseAuth({ allowAnonymous: true });
  const resolvedUid = String(authUser?.uid || params.uid || '').trim();
  if (!authUser || !resolvedUid) return;

  try {
    const ref = doc(db, 'monitoring_completed', safeBranchId);
    const snap = await getDoc(ref);
    if (!snap.exists()) return;
    const currentItems =
      snap.data()?.items && typeof snap.data()?.items === 'object'
        ? (snap.data()?.items as Record<string, unknown>)
        : {};
    if (!(safeKey in currentItems)) return;

    await updateDoc(ref, {
      [`items.${safeKey}`]: deleteField(),
      updatedByUid: resolvedUid,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    console.warn(`[Remove Key ${safeKey} from ${path} Failed]`, error);
  }
}

export async function replaceMonitoringCompletedRegistryInCloud(params: {
  uid?: string;
  items: MonitoringCompletedMap;
  branchId?: string;
}): Promise<void> {
  const safeBranchId =
    sanitizeFirestoreKey(params.branchId || MONITORING_COMPLETED_BRANCH_ID, 64) ||
    'main';
  const path = `monitoring_completed/${safeBranchId}`;

  const authUser = await ensureFirebaseAuth({ allowAnonymous: true });
  const resolvedUid = String(authUser?.uid || params.uid || '').trim();
  if (!authUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi Firebase Auth belum aktif untuk menyamakan data monitoring.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }

  const sanitizedItems: Record<string, Record<string, unknown>> = {};
  for (const [k, val] of Object.entries(params.items || {})) {
    const safeKey = sanitizeMonitoringCompletedKey(val?.key || k);
    if (!safeKey) continue;
    const compact = sanitizeMonitoringCompletedEntryForCloud(val, safeKey);
    if (compact) {
      sanitizedItems[safeKey] = compact;
    }
  }

  try {
    await setDoc(doc(db, 'monitoring_completed', safeBranchId), {
      ...sanitizeFirestorePayload({
        items: sanitizedItems,
        updatedByUid: resolvedUid,
      }),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function saveAdmChecklistToCloud(params: {
  uid?: string;
  items: AdmChecklistMap;
}): Promise<void> {
  const path = 'admState/checklist';
  const authUser = await ensureFirebaseAuth({ allowAnonymous: true });
  const resolvedUid = String(authUser?.uid || params.uid || '').trim();
  if (!authUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi Firebase Auth belum aktif untuk menulis data administrasi.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }

  const sanitizedItems: Record<string, Record<string, unknown>> = {};
  for (const [key, val] of Object.entries(params.items || {})) {
    const safeKey = sanitizeFirestoreKey(key, 120);
    if (!safeKey || !val) continue;
    sanitizedItems[safeKey] = sanitizeAdmChecklistItemForCloud(val);
  }

  const cleanPayload = sanitizeFirestorePayload({
    items: sanitizedItems,
    updatedByUid: resolvedUid,
  });
  try {
    await setDoc(
      doc(db, 'admState', 'checklist'),
      {
        ...cleanPayload,
        updatedAt: serverTimestamp(),
      },
      { merge: true }
    );
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function resetAdmKekuranganChecklistInCloud(params: {
  uid?: string;
}): Promise<{ clearedCount: number; remainingItems: AdmChecklistMap }> {
  const path = 'admState/checklist';
  const authUser = await ensureFirebaseAuth({ allowAnonymous: true });
  const resolvedUid = String(authUser?.uid || params.uid || '').trim();
  if (!authUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi Firebase Auth belum aktif untuk mereset data administrasi.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }

  let existingCloudItems: AdmChecklistMap = {};
  try {
    const snap = await getDoc(doc(db, 'admState', 'checklist'));
    if (
      snap.exists() &&
      snap.data().items &&
      typeof snap.data().items === 'object'
    ) {
      existingCloudItems = snap.data().items as AdmChecklistMap;
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }

  let clearedCount = 0;
  const preservedRaw: AdmChecklistMap = {};
  const sanitizedPreserved: Record<string, Record<string, unknown>> = {};

  for (const [key, val] of Object.entries(existingCloudItems)) {
    if (isAdmKekuranganChecklistKey(key)) {
      clearedCount += 1;
      continue;
    }
    const safeKey = sanitizeFirestoreKey(key, 120);
    if (!safeKey || !val) continue;
    preservedRaw[safeKey] = val;
    sanitizedPreserved[safeKey] = sanitizeAdmChecklistItemForCloud(val);
  }

  const cleanPayload = sanitizeFirestorePayload({
    items: sanitizedPreserved,
    updatedByUid: resolvedUid,
  });

  try {
    await setDoc(doc(db, 'admState', 'checklist'), {
      ...cleanPayload,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }

  return {
    clearedCount,
    remainingItems: preservedRaw,
  };
}

export async function saveAdmChecklistEntryToCloud(params: {
  uid?: string;
  rowKey: string;
  entry: AdmChecklistItem;
}): Promise<void> {
  const path = 'admState/checklist';
  const safeRowKey = sanitizeFirestoreKey(params.rowKey, 120);
  if (!safeRowKey) return;

  const authUser = await ensureFirebaseAuth();
  const resolvedUid = String(authUser?.uid || params.uid || '').trim();
  if (!authUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi Firebase Auth belum aktif untuk menyimpan status ke cloud.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, path);
  }

  const cleanPayload = sanitizeFirestorePayload({
    items: {
      [safeRowKey]: sanitizeAdmChecklistItemForCloud(params.entry),
    },
    updatedByUid: resolvedUid,
  });

  try {
    await setDoc(
      doc(db, 'admState', 'checklist'),
      {
        ...cleanPayload,
        updatedAt: serverTimestamp(),
      },
      { merge: true }
    );
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export function buildCompletionLogId(rowKey?: string): string {
  const safeSuffix = String(rowKey || '')
    .replace(/[^a-zA-Z0-9_-]/g, '')
    .slice(-16);
  return `log_${Date.now()}_${Math.random().toString(36).slice(2, 7)}${
    safeSuffix ? `_${safeSuffix}` : ''
  }`.slice(0, 100);
}

export async function createCompletionLogInCloud(params: {
  uid?: string;
  logId?: string;
  notification: AdminNotification;
}): Promise<void> {
  const logId =
    params.logId && /^[a-zA-Z0-9_-]{1,120}$/.test(params.logId)
      ? params.logId
      : buildCompletionLogId(params.notification.rowKey);
  const path = `completionLogs/${logId}`;

  const authUser = await ensureFirebaseAuth();
  const resolvedUid = String(authUser?.uid || params.uid || '').trim();
  if (!authUser || !resolvedUid) {
    const authErr = Object.assign(
      new Error('Sesi Firebase Auth belum aktif untuk mengirim notifikasi.'),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.CREATE, path);
  }

  const cleanPayload = sanitizeFirestorePayload({
    rowKey: String(params.notification.rowKey || 'ROW').slice(0, 180) || 'ROW',
    category:
      String(params.notification.category || 'Monitoring').slice(0, 64) ||
      'Monitoring',
    anggota: String(params.notification.anggota || '-').slice(0, 120) || '-',
    center: String(params.notification.center || '-').slice(0, 40) || '-',
    staffName: String(params.notification.staffName || '').slice(0, 120),
    checkedBy: String(params.notification.checkedBy || '').slice(0, 120),
    systemNote: String(params.notification.systemNote || '').slice(0, 300),
    manualNote: String(params.notification.manualNote || '').slice(0, 300),
    time: String(params.notification.time || '').slice(0, 64),
    readByAdmin: false,
    createdByUid: resolvedUid,
    adminEmail: BOOTSTRAP_ADMIN_EMAIL,
  });

  try {
    await setDoc(
      doc(db, 'completionLogs', logId),
      {
        ...cleanPayload,
        createdAt: serverTimestamp(),
      },
      { merge: true }
    );
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, path);
  }
}

export async function uploadAdmDraftBatchToCloud(params: {
  drafts: AdmLocalDraftItem[];
  fallbackCheckedBy?: string;
}): Promise<{
  uploadedEntries: AdmChecklistMap;
  monitoringCompletedUpserts: MonitoringCompletedMap;
  createdNotifications: AdminNotification[];
  count: number;
}> {
  const validDrafts = (params.drafts || []).filter(
    (d) => d && typeof d === 'object' && String(d.anggota || '').trim() !== ''
  );
  if (validDrafts.length === 0) {
    return {
      uploadedEntries: {},
      monitoringCompletedUpserts: {},
      createdNotifications: [],
      count: 0,
    };
  }

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    throw Object.assign(
      new Error(
        'Jaringan offline. Draf aman tersimpan di HP, tekan Upload lagi saat ada sinyal.'
      ),
      { code: 'unavailable' }
    );
  }

  let authUser = auth.currentUser;
  if (authUser) {
    try {
      await authUser.getIdToken(false);
    } catch {
      authUser = await ensureFirebaseAuth({
        forceRefreshToken: true,
        allowAnonymous: true,
      });
    }
  } else {
    authUser = await ensureFirebaseAuth({
      forceRefreshToken: true,
      allowAnonymous: true,
    });
  }
  if (!authUser || !authUser.uid) {
    const authErr = Object.assign(
      new Error(
        'Sesi autentikasi Firebase belum aktif atau telah kedaluwarsa. Hubungkan Akun Google atau login ulang untuk meng-upload draf.'
      ),
      { code: 'auth/unauthenticated' }
    );
    handleFirestoreError(authErr, OperationType.WRITE, 'admState/checklist');
  }

  const now = new Date();
  const nowIso = now.toISOString();
  const timeStr = `${String(now.getDate()).padStart(2, '0')}/${String(
    now.getMonth() + 1
  ).padStart(2, '0')}/${now.getFullYear()} ${String(now.getHours()).padStart(
    2,
    '0'
  )}:${String(now.getMinutes()).padStart(2, '0')}`;

  const uploadedEntries: AdmChecklistMap = {};
  const sanitizedItemsMap: Record<string, Record<string, unknown>> = {};
  const monitoringCompletedUpserts: MonitoringCompletedMap = {};
  const sanitizedCompletedRegistryMap: Record<string, Record<string, unknown>> =
    {};
  const createdNotifications: AdminNotification[] = [];
  const logDocs: { logId: string; payload: Record<string, unknown> }[] = [];

  validDrafts.forEach((draft, idx) => {
    const stableKey = sanitizeFirestoreKey(
      draft.category === 'Kekurangan Adm'
        ? draft.rowKey && draft.rowKey.startsWith('adm_k_')
          ? draft.rowKey
          : buildStableAdmKekuranganKey(
              draft.anggota,
              draft.center,
              draft.systemNote
            )
        : buildStableAdmChecklistKey(draft.category, draft.anggota, draft.center),
      120
    );
    if (!stableKey) return;

    const cleanManualNote = String(draft.manualNote || '').trim();
    const cleanAdminNote = String(draft.adminNote || '').trim();
    const completedAt = draft.completedAt || nowIso;
    const safeMonKey =
      draft.category === 'Monitoring' && draft.monitoringKey
        ? sanitizeMonitoringCompletedKey(draft.monitoringKey)
        : '';

    const entry: AdmChecklistItem = {
      done: true,
      note: cleanManualNote,
      completedAt,
      returnedByAdmin: false,
      ...(draft.category === 'Kekurangan Adm' ? { verifiedByAdmin: false } : {}),
      ...(cleanAdminNote ? { adminNote: cleanAdminNote.slice(0, 300) } : {}),
      ...(safeMonKey ? { monitoringKey: safeMonKey } : {}),
    };

    uploadedEntries[stableKey] = entry;
    sanitizedItemsMap[stableKey] = sanitizeAdmChecklistItemForCloud(entry);

    if (safeMonKey) {
      const regEntry: MonitoringCompletedEntry = {
        key: safeMonKey,
        status: 'OKE',
        updatedAt: completedAt,
        ...(cleanManualNote
          ? { manualNote: cleanManualNote.slice(0, 300) }
          : {}),
        ...(cleanAdminNote ? { adminNote: cleanAdminNote.slice(0, 300) } : {}),
      };
      monitoringCompletedUpserts[safeMonKey] = regEntry;
      const compactReg = sanitizeMonitoringCompletedEntryForCloud(
        regEntry,
        safeMonKey
      );
      if (compactReg) {
        sanitizedCompletedRegistryMap[safeMonKey] = compactReg;
      }
    }

    const logId = buildCompletionLogId(`${stableKey}_${idx}`);
    const checkedBy =
      String(draft.checkedBy || params.fallbackCheckedBy || '').trim() ||
      'STAF';
    const notif: AdminNotification = {
      id: Date.now() + idx,
      rowKey: stableKey,
      category: draft.category || 'Monitoring',
      anggota: String(draft.anggota || '-').slice(0, 120) || '-',
      center: String(draft.center || '-').slice(0, 40) || '-',
      staffName: String(draft.staffName || checkedBy).slice(0, 120),
      checkedBy: checkedBy.slice(0, 120),
      systemNote: String(draft.systemNote || '').slice(0, 300),
      manualNote: cleanManualNote.slice(0, 300),
      time: timeStr,
      readByAdmin: false,
    };
    createdNotifications.push(notif);

    const cleanLogPayload = sanitizeFirestorePayload({
      rowKey: notif.rowKey.slice(0, 180) || 'ROW',
      category: notif.category.slice(0, 64) || 'Monitoring',
      anggota: notif.anggota,
      center: notif.center,
      staffName: notif.staffName,
      checkedBy: notif.checkedBy,
      systemNote: notif.systemNote,
      manualNote: notif.manualNote,
      time: notif.time.slice(0, 64),
      readByAdmin: false,
      createdByUid: authUser.uid,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
    });

    logDocs.push({ logId, payload: cleanLogPayload });
  });

  const uploadedCount = Object.keys(sanitizedItemsMap).length;
  if (uploadedCount === 0) {
    return {
      uploadedEntries: {},
      monitoringCompletedUpserts: {},
      createdNotifications: [],
      count: 0,
    };
  }

  // Kirim seluruh item draf secara atomik (merge: true pada admState/checklist + monitoring_completed/main + seluruh log penyelesaian)
  const MAX_LOGS_PER_BATCH = 400;
  try {
    const firstChunk = logDocs.slice(0, MAX_LOGS_PER_BATCH);
    const primaryBatch = writeBatch(db);
    const cleanChecklistPayload = sanitizeFirestorePayload({
      items: sanitizedItemsMap,
      updatedByUid: authUser.uid,
    });
    primaryBatch.set(
      doc(db, 'admState', 'checklist'),
      {
        ...cleanChecklistPayload,
        updatedAt: serverTimestamp(),
      },
      { merge: true }
    );

    if (Object.keys(sanitizedCompletedRegistryMap).length > 0) {
      const cleanCompletedPayload = sanitizeFirestorePayload({
        items: sanitizedCompletedRegistryMap,
        updatedByUid: authUser.uid,
      });
      primaryBatch.set(
        doc(db, 'monitoring_completed', MONITORING_COMPLETED_BRANCH_ID),
        {
          ...cleanCompletedPayload,
          updatedAt: serverTimestamp(),
        },
        { merge: true }
      );
    }

    for (const logItem of firstChunk) {
      primaryBatch.set(doc(db, 'completionLogs', logItem.logId), {
        ...logItem.payload,
        createdAt: serverTimestamp(),
      });
    }
    await primaryBatch.commit();

    // Jika jumlah draf sangat besar (>400), kirim sisa log dalam batch berikutnya
    for (
      let offset = MAX_LOGS_PER_BATCH;
      offset < logDocs.length;
      offset += MAX_LOGS_PER_BATCH
    ) {
      const extraBatch = writeBatch(db);
      const chunk = logDocs.slice(offset, offset + MAX_LOGS_PER_BATCH);
      for (const logItem of chunk) {
        extraBatch.set(doc(db, 'completionLogs', logItem.logId), {
          ...logItem.payload,
          createdAt: serverTimestamp(),
        });
      }
      await extraBatch.commit();
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, 'admState/checklist');
  }

  return {
    uploadedEntries,
    monitoringCompletedUpserts,
    createdNotifications,
    count: uploadedCount,
  };
}

export type AdmSyncQueueTask =
  | {
      id: string;
      kind: 'adm_entry';
      rowKey: string;
      entry: AdmChecklistItem;
      createdAtMs: number;
    }
  | {
      id: string;
      kind: 'completion_log';
      logId: string;
      notification: AdminNotification;
      createdAtMs: number;
    }
  | {
      id: string;
      kind: 'custom_obrolan_scripts';
      scripts: CustomObrolanScriptsMap;
      createdAtMs: number;
    };

const ADM_SYNC_QUEUE_STORAGE_KEY = 'mybranch_adm_sync_retry_queue_v1';
const MAX_ADM_SYNC_QUEUE_SIZE = 150;

function readAdmSyncQueue(): AdmSyncQueueTask[] {
  if (typeof window === 'undefined') return [];
  try {
    const raw = window.localStorage.getItem(ADM_SYNC_QUEUE_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (item): item is AdmSyncQueueTask =>
        Boolean(item) &&
        typeof item === 'object' &&
        (item.kind === 'adm_entry' ||
          item.kind === 'completion_log' ||
          item.kind === 'custom_obrolan_scripts')
    );
  } catch {
    return [];
  }
}

function writeAdmSyncQueue(tasks: AdmSyncQueueTask[]): void {
  if (typeof window === 'undefined') return;
  try {
    const bounded = tasks.slice(-MAX_ADM_SYNC_QUEUE_SIZE);
    if (bounded.length === 0) {
      window.localStorage.removeItem(ADM_SYNC_QUEUE_STORAGE_KEY);
    } else {
      window.localStorage.setItem(
        ADM_SYNC_QUEUE_STORAGE_KEY,
        JSON.stringify(bounded)
      );
    }
  } catch {
    // ignore storage quota errors
  }
}

export function getPendingAdmSyncCount(): number {
  return readAdmSyncQueue().length;
}

export function hasPendingCustomObrolanScriptsSync(): boolean {
  return readAdmSyncQueue().some((t) => t.kind === 'custom_obrolan_scripts');
}

export function getPendingAdmEntriesMap(): AdmChecklistMap {
  const map: AdmChecklistMap = {};
  for (const task of readAdmSyncQueue()) {
    if (task.kind === 'adm_entry' && task.rowKey && task.entry) {
      map[task.rowKey] = task.entry;
    }
  }
  return map;
}

export function enqueueAdmSyncTasks(newTasks: AdmSyncQueueTask[]): number {
  const existing = readAdmSyncQueue();
  const next = [...existing];
  for (const task of newTasks) {
    if (task.kind === 'adm_entry') {
      const idx = next.findIndex(
        (t) => t.kind === 'adm_entry' && t.rowKey === task.rowKey
      );
      if (idx >= 0) {
        next[idx] = task;
      } else {
        next.push(task);
      }
    } else if (task.kind === 'custom_obrolan_scripts') {
      const idx = next.findIndex((t) => t.kind === 'custom_obrolan_scripts');
      if (idx >= 0) {
        next[idx] = task;
      } else {
        next.push(task);
      }
    } else {
      const idx = next.findIndex(
        (t) => t.kind === 'completion_log' && t.logId === task.logId
      );
      if (idx >= 0) {
        next[idx] = task;
      } else {
        next.push(task);
      }
    }
  }
  writeAdmSyncQueue(next);
  return next.length;
}

export function clearAdmKekuranganSyncQueue(): number {
  const current = readAdmSyncQueue();
  const remaining = current.filter((task) => {
    if (task.kind === 'adm_entry') {
      return !isAdmKekuranganChecklistKey(task.rowKey);
    }
    if (task.kind === 'completion_log') {
      return !isAdmKekuranganChecklistKey(task.notification?.rowKey || '');
    }
    return true;
  });
  if (remaining.length !== current.length) {
    writeAdmSyncQueue(remaining);
  }
  return remaining.length;
}

let activeAdmQueueFlushPromise: Promise<{
  flushedCount: number;
  remainingCount: number;
  lastErrorSummary?: string;
}> | null = null;

export async function flushAdmSyncQueue(): Promise<{
  flushedCount: number;
  remainingCount: number;
  lastErrorSummary?: string;
}> {
  if (activeAdmQueueFlushPromise) return activeAdmQueueFlushPromise;

  const run = async () => {
    const initialQueue = readAdmSyncQueue();
    if (initialQueue.length === 0) {
      return { flushedCount: 0, remainingCount: 0 };
    }
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      return { flushedCount: 0, remainingCount: initialQueue.length };
    }

    const authUser = await ensureFirebaseAuth();
    if (!authUser) {
      return {
        flushedCount: 0,
        remainingCount: initialQueue.length,
        lastErrorSummary: 'Sesi Firebase Auth belum aktif.',
      };
    }

    const remaining: AdmSyncQueueTask[] = [];
    let flushedCount = 0;
    let lastErrorSummary: string | undefined;

    for (const task of initialQueue) {
      try {
        if (task.kind === 'adm_entry') {
          await saveAdmChecklistEntryToCloud({
            uid: authUser.uid,
            rowKey: task.rowKey,
            entry: task.entry,
          });
        } else if (task.kind === 'custom_obrolan_scripts') {
          await saveCustomObrolanScriptsToCloud(task.scripts);
        } else {
          await createCompletionLogInCloud({
            uid: authUser.uid,
            logId: task.logId,
            notification: task.notification,
          });
        }
        flushedCount += 1;
      } catch (err) {
        lastErrorSummary = extractFirebaseErrorDetails(err).summary;
        remaining.push(task);
      }
    }

    // Preserve any newly enqueued tasks appended while flushing
    const currentAfter = readAdmSyncQueue();
    const processedIds = new Set(initialQueue.map((t) => t.id));
    const newlyAdded = currentAfter.filter((t) => !processedIds.has(t.id));
    const finalQueue = [...remaining, ...newlyAdded];
    writeAdmSyncQueue(finalQueue);

    return {
      flushedCount,
      remainingCount: finalQueue.length,
      lastErrorSummary,
    };
  };

  const promise = run().finally(() => {
    if (activeAdmQueueFlushPromise === promise) {
      activeAdmQueueFlushPromise = null;
    }
  });
  activeAdmQueueFlushPromise = promise;
  return promise;
}

export async function syncCustomObrolanScriptsWithRetry(
  scripts: CustomObrolanScriptsMap
): Promise<{
  ok: boolean;
  queuedCount: number;
  offlineQueued: boolean;
  errorSummary?: string;
}> {
  const cleanScripts = sanitizeCustomObrolanScripts(scripts);
  const nowMs = Date.now();
  const task: AdmSyncQueueTask = {
    id: `obrolan_${nowMs}`,
    kind: 'custom_obrolan_scripts',
    scripts: cleanScripts,
    createdAtMs: nowMs,
  };

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    const queuedCount = enqueueAdmSyncTasks([task]);
    return {
      ok: false,
      queuedCount,
      offlineQueued: true,
      errorSummary: 'Perangkat sedang offline. Masuk antrean sinkron otomatis.',
    };
  }

  try {
    await saveCustomObrolanScriptsToCloud(cleanScripts);
    // Bersihkan antrean custom_obrolan_scripts jika sudah sukses tersimpan langsung
    const currentQueue = readAdmSyncQueue();
    const cleanedQueue = currentQueue.filter(
      (t) => t.kind !== 'custom_obrolan_scripts'
    );
    if (cleanedQueue.length !== currentQueue.length) {
      writeAdmSyncQueue(cleanedQueue);
    }
    return {
      ok: true,
      queuedCount: cleanedQueue.length,
      offlineQueued: false,
    };
  } catch (err) {
    const summary = extractFirebaseErrorDetails(err).summary;
    const queuedCount = enqueueAdmSyncTasks([task]);
    return {
      ok: false,
      queuedCount,
      offlineQueued: false,
      errorSummary: summary,
    };
  }
}

export async function syncAdmCompletionAndNotifWithRetry(params: {
  rowKey: string;
  entry: AdmChecklistItem;
  notification?: AdminNotification;
}): Promise<{
  ok: boolean;
  queuedCount: number;
  errorSummary?: string;
}> {
  const nowMs = Date.now();
  const logId = params.notification
    ? buildCompletionLogId(params.rowKey)
    : undefined;

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    const tasks: AdmSyncQueueTask[] = [
      {
        id: `adm_${params.rowKey}_${nowMs}`,
        kind: 'adm_entry',
        rowKey: params.rowKey,
        entry: params.entry,
        createdAtMs: nowMs,
      },
    ];
    if (params.notification && logId) {
      tasks.push({
        id: `log_${logId}`,
        kind: 'completion_log',
        logId,
        notification: params.notification,
        createdAtMs: nowMs,
      });
    }
    const queuedCount = enqueueAdmSyncTasks(tasks);
    return {
      ok: false,
      queuedCount,
      errorSummary: 'Perangkat sedang offline. Masuk antrean sinkron otomatis.',
    };
  }

  const authUser = await ensureFirebaseAuth();
  if (!authUser) {
    const tasks: AdmSyncQueueTask[] = [
      {
        id: `adm_${params.rowKey}_${nowMs}`,
        kind: 'adm_entry',
        rowKey: params.rowKey,
        entry: params.entry,
        createdAtMs: nowMs,
      },
    ];
    if (params.notification && logId) {
      tasks.push({
        id: `log_${logId}`,
        kind: 'completion_log',
        logId,
        notification: params.notification,
        createdAtMs: nowMs,
      });
    }
    const queuedCount = enqueueAdmSyncTasks(tasks);
    return {
      ok: false,
      queuedCount,
      errorSummary:
        'Sesi autentikasi cloud belum aktif (aktifkan Anonymous Auth / login Google).',
    };
  }

  const failedTasks: AdmSyncQueueTask[] = [];
  let firstErrorSummary: string | undefined;

  const jobs: Promise<void>[] = [
    saveAdmChecklistEntryToCloud({
      uid: authUser.uid,
      rowKey: params.rowKey,
      entry: params.entry,
    }).catch((err) => {
      if (!firstErrorSummary) {
        firstErrorSummary = extractFirebaseErrorDetails(err).summary;
      }
      failedTasks.push({
        id: `adm_${params.rowKey}_${nowMs}`,
        kind: 'adm_entry',
        rowKey: params.rowKey,
        entry: params.entry,
        createdAtMs: nowMs,
      });
    }),
  ];

  if (params.notification && logId) {
    const notifCopy = params.notification;
    jobs.push(
      createCompletionLogInCloud({
        uid: authUser.uid,
        logId,
        notification: notifCopy,
      }).catch((err) => {
        if (!firstErrorSummary) {
          firstErrorSummary = extractFirebaseErrorDetails(err).summary;
        }
        failedTasks.push({
          id: `log_${logId}`,
          kind: 'completion_log',
          logId,
          notification: notifCopy,
          createdAtMs: nowMs,
        });
      })
    );
  }

  await Promise.all(jobs);

  if (failedTasks.length > 0) {
    const queuedCount = enqueueAdmSyncTasks(failedTasks);
    return {
      ok: false,
      queuedCount,
      errorSummary: firstErrorSummary,
    };
  }

  return { ok: true, queuedCount: getPendingAdmSyncCount() };
}

export async function fetchLatestAdmAndLogsFromCloud(params: {
  isManagerOrAdmin: boolean;
}): Promise<{
  admItems: AdmChecklistMap | null;
  branchConfigData: Record<string, unknown> | null;
  logs: {
    docId: string;
    createdAtMs: number;
    notification: AdminNotification;
  }[];
}> {
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    throw Object.assign(
      new Error('Perangkat sedang offline.'),
      { code: 'unavailable' }
    );
  }

  const authUser = await ensureFirebaseAuth({
    forceRefreshToken: true,
    allowAnonymous: true,
  });
  if (!authUser) {
    throw Object.assign(
      new Error('Sesi autentikasi Firebase belum aktif untuk menyegarkan data.'),
      { code: 'auth/unauthenticated' }
    );
  }

  const admRef = doc(db, 'admState', 'checklist');
  const branchConfigRef = doc(db, 'branchConfig', 'main');
  const logsQuery = params.isManagerOrAdmin
    ? query(
        collection(db, 'completionLogs'),
        where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL),
        limit(250)
      )
    : query(
        collection(db, 'completionLogs'),
        where('createdByUid', '==', authUser.uid),
        limit(200)
      );

  const [admSnap, branchConfigSnap, logsSnap] = await Promise.all([
    getDocFromServer(admRef),
    getDocFromServer(branchConfigRef),
    getDocsFromServer(logsQuery),
  ]);

  let admItems: AdmChecklistMap | null = null;
  if (admSnap.exists()) {
    const data = admSnap.data();
    if (data.items && typeof data.items === 'object') {
      admItems = data.items as AdmChecklistMap;
    } else {
      admItems = {};
    }
  } else {
    admItems = {};
  }

  const branchConfigData = branchConfigSnap.exists()
    ? (branchConfigSnap.data() as Record<string, unknown>)
    : null;

  const parsedLogs = logsSnap.docs.map((d, idx) => {
    const raw = d.data();
    const rawTs = raw.createdAt as { toMillis?: () => number } | undefined;
    const createdAtMs =
      rawTs && typeof rawTs.toMillis === 'function' ? rawTs.toMillis() : 0;
    const notif: AdminNotification = {
      id: createdAtMs ? createdAtMs + idx : idx + 1,
      rowKey: String(raw.rowKey || ''),
      category: String(raw.category || ''),
      anggota: String(raw.anggota || '-'),
      center: String(raw.center || '-'),
      staffName: String(raw.staffName || ''),
      checkedBy: String(raw.checkedBy || ''),
      systemNote: String(raw.systemNote || ''),
      manualNote: String(raw.manualNote || ''),
      time: String(raw.time || ''),
      readByAdmin: Boolean(raw.readByAdmin),
    };
    return { docId: d.id, createdAtMs, notification: notif };
  });
  parsedLogs.sort((a, b) => b.createdAtMs - a.createdAtMs);

  return { admItems, branchConfigData, logs: parsedLogs };
}

export async function markCompletionLogReadInCloud(logId: string): Promise<void> {
  const path = `completionLogs/${logId}`;
  await ensureFirebaseAuth();
  try {
    await updateDoc(doc(db, 'completionLogs', logId), {
      readByAdmin: true,
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export async function deleteCompletionLogInCloud(logId: string): Promise<void> {
  const path = `completionLogs/${logId}`;
  await ensureFirebaseAuth();
  try {
    await deleteDoc(doc(db, 'completionLogs', logId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export async function submitAccessRequest(params: {
  uid: string;
  email: string;
  name: string;
  nik: string;
  existsAlready: boolean;
}): Promise<void> {
  const path = `accessRequests/${params.uid}`;
  try {
    if (params.existsAlready) {
      await updateDoc(doc(db, 'accessRequests', params.uid), {
        name: params.name.trim().slice(0, 120),
        nik: params.nik.trim().slice(0, 64),
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(doc(db, 'accessRequests', params.uid), {
        uid: params.uid,
        email: params.email.slice(0, 200),
        name: params.name.trim().slice(0, 120),
        nik: params.nik.trim().slice(0, 64),
        status: 'PENDING',
        adminEmail: BOOTSTRAP_ADMIN_EMAIL,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export interface CloudApprovedMemberDoc {
  uid: string;
  email: string;
  name: string;
  nik: string;
  position: string;
  accessMode: 'FULL' | 'SELECTED';
  assignedStaff: string;
  savedSession: boolean;
  device: string;
  lastLogin: string;
  passwordResetAt: string;
  active: boolean;
  adminEmail: string;
  createdAt: Timestamp;
  updatedAt: Timestamp;
}

export interface CloudAccessRequestDoc {
  uid: string;
  email: string;
  name: string;
  nik: string;
  status: 'PENDING' | 'APPROVED' | 'REJECTED';
  adminEmail: string;
  createdAt: Timestamp;
  updatedAt: Timestamp;
}

export async function approveMemberRequestInCloud(params: {
  request: CloudAccessRequestDoc;
  position: string;
  accessMode: 'FULL' | 'SELECTED';
  assignedStaff: string;
}): Promise<void> {
  const memberPath = `approvedMembers/${params.request.uid}`;
  const reqPath = `accessRequests/${params.request.uid}`;
  const effectiveAccessMode: 'FULL' | 'SELECTED' =
    isMsaOrFsaPosition(params.position) ||
    isAsmenPosition(params.position) ||
    isTamuPosition(params.position)
      ? 'FULL'
      : params.accessMode;
  try {
    await setDoc(doc(db, 'approvedMembers', params.request.uid), {
      uid: params.request.uid,
      email: params.request.email.slice(0, 200),
      name: params.request.name.slice(0, 120),
      nik: params.request.nik.slice(0, 64),
      position: params.position.slice(0, 64),
      accessMode: effectiveAccessMode,
      assignedStaff:
        effectiveAccessMode === 'FULL'
          ? 'ALL'
          : (params.assignedStaff || params.request.name).slice(0, 120),
      savedSession: true,
      device: 'Perangkat Terdaftar',
      lastLogin: 'Baru Disetujui',
      passwordResetAt: '-',
      active: true,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, memberPath);
  }

  try {
    await updateDoc(doc(db, 'accessRequests', params.request.uid), {
      status: 'APPROVED',
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, reqPath);
  }
}

export async function updateApprovedMemberInCloud(
  member: CloudApprovedMemberDoc,
  patch: Partial<
    Pick<
      CloudApprovedMemberDoc,
      'accessMode' | 'assignedStaff' | 'active' | 'position' | 'device' | 'lastLogin' | 'savedSession'
    >
  >
): Promise<void> {
  const path = `approvedMembers/${member.uid}`;
  try {
    await updateDoc(doc(db, 'approvedMembers', member.uid), {
      ...patch,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export async function rejectAccessRequestInCloud(uid: string): Promise<void> {
  const path = `accessRequests/${uid}`;
  try {
    await updateDoc(doc(db, 'accessRequests', uid), {
      status: 'REJECTED',
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export async function deleteApprovedMemberInCloud(uid: string): Promise<void> {
  const memberPath = `approvedMembers/${uid}`;
  try {
    await deleteDoc(doc(db, 'approvedMembers', uid));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, memberPath);
  }

  const reqPath = `accessRequests/${uid}`;
  try {
    await deleteDoc(doc(db, 'accessRequests', uid));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, reqPath);
  }
}

function sanitizeParEstimationEntries(
  items?: ParEstimationEntry[]
): ParEstimationEntry[] {
  if (!Array.isArray(items)) return [];
  return items
    .filter(
      (entry) =>
        Boolean(entry?.namaAnggota?.trim()) ||
        Boolean(entry?.center?.trim()) ||
        Boolean(entry?.outstanding?.trim()) ||
        Boolean(entry?.keterangan?.trim())
    )
    .slice(0, 50)
    .map((entry) => ({
      namaAnggota: String(entry.namaAnggota || '').trim().slice(0, 200),
      center: String(entry.center || '').trim().slice(0, 64),
      outstanding: String(entry.outstanding || '0').trim().slice(0, 64),
      keterangan: String(entry.keterangan || '').trim().slice(0, 300),
    }));
}

const PENDING_STAFF_TARGETS_QUEUE_KEY = 'mybranch_pending_staff_targets_v1';

function sanitizeStaffTargetSnapshot(
  snapshot?: StaffTargetSnapshot | null
): StaffTargetSnapshot | undefined {
  if (!snapshot || typeof snapshot !== 'object') return undefined;
  const capturedAtMs =
    typeof snapshot.capturedAtMs === 'number' &&
    Number.isFinite(snapshot.capturedAtMs) &&
    snapshot.capturedAtMs >= 0
      ? Math.round(snapshot.capturedAtMs)
      : undefined;
  return {
    am: String(snapshot.am ?? '0').trim().slice(0, 120) || '0',
    ak: String(snapshot.ak ?? '0').trim().slice(0, 120) || '0',
    pu: String(snapshot.pu ?? '0').trim().slice(0, 120) || '0',
    monitoring: String(snapshot.monitoring ?? '0').trim().slice(0, 200) || '0',
    tpk: String(snapshot.tpk ?? '0').trim().slice(0, 120) || '0',
    tpkOs: String(snapshot.tpkOs ?? '0').trim().slice(0, 120) || '0',
    parNaikAgt: String(snapshot.parNaikAgt ?? '0').trim().slice(0, 64) || '0',
    parNaikOs: String(snapshot.parNaikOs ?? '0').trim().slice(0, 64) || '0',
    parTurunAgt: String(snapshot.parTurunAgt ?? '0').trim().slice(0, 64) || '0',
    parTurunOs: String(snapshot.parTurunOs ?? '0').trim().slice(0, 64) || '0',
    netParAgt: String(snapshot.netParAgt ?? '0').trim().slice(0, 64) || '0',
    netParOs: String(snapshot.netParOs ?? '0').trim().slice(0, 64) || '0',
    capturedAtLabel:
      String(snapshot.capturedAtLabel ?? '-').trim().slice(0, 64) || '-',
    ...(capturedAtMs !== undefined ? { capturedAtMs } : {}),
  };
}

export function getPendingStaffTargets(): StaffTargetReport[] {
  try {
    const raw = localStorage.getItem(PENDING_STAFF_TARGETS_QUEUE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as StaffTargetReport[]) : [];
  } catch {
    return [];
  }
}

export function enqueuePendingStaffTarget(target: StaffTargetReport): void {
  try {
    const current = getPendingStaffTargets().filter((t) => t.id !== target.id);
    current.push(target);
    localStorage.setItem(
      PENDING_STAFF_TARGETS_QUEUE_KEY,
      JSON.stringify(current.slice(-40))
    );
  } catch {
    // ignore storage quota errors
  }
}

export function removePendingStaffTarget(targetId: string): void {
  try {
    const current = getPendingStaffTargets().filter((t) => t.id !== targetId);
    if (current.length === 0) {
      localStorage.removeItem(PENDING_STAFF_TARGETS_QUEUE_KEY);
    } else {
      localStorage.setItem(
        PENDING_STAFF_TARGETS_QUEUE_KEY,
        JSON.stringify(current)
      );
    }
  } catch {
    // ignore storage quota errors
  }
}

export async function submitStaffTargetInCloud(params: {
  uid?: string;
  target: StaffTargetReport;
}): Promise<{ uid: string }> {
  const path = `staffTargets/${params.target.id}`;
  const authUser = await ensureFirebaseAuth({ allowAnonymous: true });
  const activeUid = String(authUser?.uid || params.uid || '').trim();
  if (!activeUid) {
    throw new Error('Sesi Firebase Auth belum aktif untuk mengirim target staf.');
  }

  const sentAtLabel = (params.target.sentAtLabel.trim() || '-').slice(0, 64);
  const safeNaikItems = sanitizeParEstimationEntries(params.target.parNaikItems);
  const safeTurunItems = sanitizeParEstimationEntries(params.target.parTurunItems);
  const safeWeekSlot =
    params.target.weekSlot &&
    params.target.weekSlot >= 1 &&
    params.target.weekSlot <= 5
      ? Math.round(params.target.weekSlot)
      : undefined;
  const safeWeekMonthKey = (params.target.weekMonthKey ?? '').trim().slice(0, 16);
  const safeWeekRangeLabel = (params.target.weekRangeLabel ?? '')
    .trim()
    .slice(0, 64);
  const rawTargetDate = (params.target.targetDate ?? '').trim().slice(0, 16);
  const safeTargetDate = /^\d{4}-\d{2}-\d{2}$/.test(rawTargetDate)
    ? rawTargetDate
    : '';
  const safeLastSubmittedAtMs =
    typeof params.target.lastSubmittedAtMs === 'number' &&
    Number.isFinite(params.target.lastSubmittedAtMs) &&
    params.target.lastSubmittedAtMs >= 0
      ? Math.round(params.target.lastSubmittedAtMs)
      : Math.round(Date.now());
  const rawSubmittedDateKey = (params.target.lastSubmittedDateKey ?? '')
    .trim()
    .slice(0, 16);
  const safeLastSubmittedDateKey = /^\d{4}-\d{2}-\d{2}$/.test(
    rawSubmittedDateKey
  )
    ? rawSubmittedDateKey
    : '';
  const safePreviousSnapshot = sanitizeStaffTargetSnapshot(
    params.target.previousSnapshot
  );

  try {
    await setDoc(doc(db, 'staffTargets', params.target.id), {
      id: params.target.id.slice(0, 128),
      createdByUid: activeUid,
      staffName: (params.target.staffName.trim() || 'STAF').slice(0, 120),
      staffNik: (params.target.staffNik.trim() || '-').slice(0, 64),
      am: (params.target.am.trim() || '0').slice(0, 120),
      ak: (params.target.ak.trim() || '0').slice(0, 120),
      pu: ((params.target.pu ?? '').trim() || '0').slice(0, 120),
      monitoring: (params.target.monitoring.trim() || '0').slice(0, 200),
      tpk: (params.target.tpk.trim() || '0').slice(0, 120),
      tpkOs: ((params.target.tpkOs ?? '').trim() || '0').slice(0, 120),
      parNaikAgt: ((params.target.parNaikAgt ?? '').trim() || '0').slice(0, 64),
      parNaikOs: ((params.target.parNaikOs ?? '').trim() || '0').slice(0, 64),
      parNaikItems: safeNaikItems,
      parTurunAgt: ((params.target.parTurunAgt ?? '').trim() || '0').slice(0, 64),
      parTurunOs: ((params.target.parTurunOs ?? '').trim() || '0').slice(0, 64),
      parTurunItems: safeTurunItems,
      netParAgt: ((params.target.netParAgt ?? '').trim() || '0').slice(0, 64),
      netParOs: ((params.target.netParOs ?? '').trim() || '0').slice(0, 64),
      hiddenFromStaff: Boolean(params.target.hiddenFromStaff),
      ...(safeWeekSlot ? { weekSlot: safeWeekSlot } : {}),
      ...(safeWeekMonthKey ? { weekMonthKey: safeWeekMonthKey } : {}),
      ...(safeWeekRangeLabel ? { weekRangeLabel: safeWeekRangeLabel } : {}),
      ...(safeTargetDate ? { targetDate: safeTargetDate } : {}),
      lastSubmittedAtMs: safeLastSubmittedAtMs,
      ...(safeLastSubmittedDateKey
        ? { lastSubmittedDateKey: safeLastSubmittedDateKey }
        : {}),
      ...(safePreviousSnapshot
        ? { previousSnapshot: safePreviousSnapshot }
        : {}),
      rencanaTarget: (params.target.rencanaTarget.trim() || '-').slice(0, 1000),
      status: 'SENT',
      sentAtLabel,
      sentToAdminEmail: BOOTSTRAP_ADMIN_EMAIL,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    removePendingStaffTarget(params.target.id);
    return { uid: activeUid };
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, path);
    throw error;
  }
}

export async function flushPendingStaffTargets(): Promise<{
  flushedCount: number;
  remainingCount: number;
}> {
  const pending = getPendingStaffTargets();
  if (pending.length === 0) {
    return { flushedCount: 0, remainingCount: 0 };
  }
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return { flushedCount: 0, remainingCount: pending.length };
  }
  let flushedCount = 0;
  for (const item of pending) {
    try {
      await submitStaffTargetInCloud({ target: item });
      flushedCount += 1;
    } catch (err) {
      console.warn('[Flush Pending StaffTarget]', item.id, err);
    }
  }
  return {
    flushedCount,
    remainingCount: getPendingStaffTargets().length,
  };
}

export async function hideStaffTargetFromStaffInCloud(
  targetId: string
): Promise<void> {
  const path = `staffTargets/${targetId}`;
  try {
    await ensureFirebaseAuth({ allowAnonymous: true });
    await updateDoc(doc(db, 'staffTargets', targetId), {
      hiddenFromStaff: true,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export async function deleteStaffTargetInCloud(targetId: string): Promise<void> {
  const path = `staffTargets/${targetId}`;
  try {
    await ensureFirebaseAuth({ allowAnonymous: true });
    await deleteDoc(doc(db, 'staffTargets', targetId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export function getStaffMissionDocId(staffName: string): string {
  const normalized = String(staffName || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  const slug = normalized
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 80);
  let hash = 0;
  for (let i = 0; i < normalized.length; i++) {
    hash = (hash * 31 + normalized.charCodeAt(i)) >>> 0;
  }
  const suffix = hash.toString(36);
  return `staff_${slug || 'staf'}_${suffix}`.slice(0, 120);
}

function sanitizeMissionsForCloud(missions: StaffMissionItem[]): StaffMissionItem[] {
  return missions.slice(0, 100).map((m, idx) => ({
    id: (String(m.id || `m_${Date.now()}_${idx}`).replace(/[^a-zA-Z0-9_-]/g, '_') || `m_${idx}`).slice(0, 128),
    text: (String(m.text || '').trim() || '-').slice(0, 500),
    completed: Boolean(m.completed),
    createdAtLabel: (String(m.createdAtLabel || '').trim() || '-').slice(0, 64),
  }));
}

export async function saveStaffMissionBoardToCloud(params: {
  uid: string;
  staffName: string;
  missions: StaffMissionItem[];
}): Promise<void> {
  const cleanName = String(params.staffName || '').replace(/\s+/g, ' ').trim();
  if (!cleanName) return;
  const docId = getStaffMissionDocId(cleanName);
  const path = `staffMissions/${docId}`;
  try {
    await setDoc(doc(db, 'staffMissions', docId), {
      id: docId,
      staffName: cleanName.slice(0, 120),
      missions: sanitizeMissionsForCloud(params.missions),
      updatedByUid: params.uid,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function updateStaffMissionCompletionInCloud(params: {
  uid: string;
  staffName: string;
  missions: StaffMissionItem[];
}): Promise<void> {
  const cleanName = String(params.staffName || '').replace(/\s+/g, ' ').trim();
  if (!cleanName) return;
  const docId = getStaffMissionDocId(cleanName);
  const path = `staffMissions/${docId}`;
  try {
    await updateDoc(doc(db, 'staffMissions', docId), {
      missions: sanitizeMissionsForCloud(params.missions),
      updatedByUid: params.uid,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export interface CloudStaffDirectoryDoc {
  id: string;
  nik: string;
  normalizedNik: string;
  name: string;
  normalizedName: string;
  position: string;
  accessMode: 'FULL' | 'SELECTED';
  assignedStaff: string;
  savedSession: boolean;
  email: string;
  boundUid: string;
  isOwner: boolean;
  adminEmail: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

export function getStaffDirectoryDocId(nik: string): string {
  const normalized = normalizeNikText(nik);
  const slug = normalized
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 64);
  let hash = 0;
  for (let i = 0; i < normalized.length; i++) {
    hash = (hash * 31 + normalized.charCodeAt(i)) >>> 0;
  }
  return `dir_${slug || 'nik'}_${hash.toString(36)}`.slice(0, 120);
}

export async function getAccessCodeIndexId(code: string): Promise<string> {
  return sha256Hex(`code:${normalizeAccessCode(code)}`);
}

export async function getStaffLoginIndexId(
  nik: string,
  name: string
): Promise<string> {
  return sha256Hex(`${normalizeNikText(nik)}|${normalizeIdentityText(name)}`);
}

export async function getOwnerEmailHash(email: string): Promise<string> {
  return sha256Hex(`email:${String(email || '').trim().toLowerCase()}`);
}

export interface CloudBranchAccessSecretDoc {
  id: string;
  accessCode: string;
  codeHash: string;
  ownerEmailHash: string;
  ownerEmail?: string;
  updatedByUid: string;
  updatedAt?: Timestamp;
}

export interface CloudStaffLoginIndexDoc {
  id: string;
  staffDirId: string;
  position: string;
  accessMode: 'FULL' | 'SELECTED';
  savedSession: boolean;
  isOwner: boolean;
  ownerEmailHash: string;
  active: boolean;
  adminEmail: string;
  updatedAt?: Timestamp;
}

export interface CloudStaffEmailClaimDoc {
  id: string;
  loginHash: string;
  codeHash: string;
  staffDirId: string;
  email: string;
  device: string;
  lastLogin: string;
  adminEmail: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

async function getDocFreshOrCache(
  ref: ReturnType<typeof doc>
) {
  if (typeof navigator !== 'undefined' && navigator.onLine) {
    try {
      return await getDocFromServer(ref);
    } catch {
      // fall through to getDoc
    }
  }
  return getDoc(ref);
}

export async function saveAccessCodeToCloud(params: {
  uid: string;
  nextCode: string;
  prevCode?: string;
  ownerEmail?: string;
  preserveExistingOwnerHash?: boolean;
}): Promise<void> {
  if (!isFirebaseConfigured) {
    return;
  }
  const cleanCode = normalizeAccessCode(params.nextCode);
  if (cleanCode.length < 3) {
    throw new Error('Kode Akses minimal 3 karakter.');
  }

  const nextCodeHash = await getAccessCodeIndexId(cleanCode);
  const cleanParamOwnerEmail = String(params.ownerEmail || '')
    .trim()
    .toLowerCase()
    .slice(0, 200);
  const defaultOwnerEmailHash = await getOwnerEmailHash(
    cleanParamOwnerEmail || BOOTSTRAP_ADMIN_EMAIL
  );
  const secretRef = doc(db, 'branchAccess', 'secret');
  const statusRef = doc(db, 'branchAccess', 'status');

  const currentAuthEmail = (auth.currentUser?.email || '').trim().toLowerCase();
  const isBootstrapCaller =
    currentAuthEmail === BOOTSTRAP_ADMIN_EMAIL.toLowerCase();
  const shouldPreserveExistingOwner =
    params.preserveExistingOwnerHash ?? !isBootstrapCaller;

  try {
    let existingCodeHash = '';
    let secretExists = false;
    let statusExists = false;
    let existingSecretOwnerHash = '';
    let existingSecretOwnerEmail = '';
    let existingStatusOwnerHash = '';

    try {
      const [existingSecret, existingStatus] = await Promise.all([
        getDoc(secretRef),
        getDoc(statusRef),
      ]);
      if (existingSecret.exists()) {
        secretExists = true;
        existingCodeHash = String(existingSecret.data()?.codeHash || '');
        existingSecretOwnerHash = String(
          existingSecret.data()?.ownerEmailHash || ''
        );
        existingSecretOwnerEmail = String(
          existingSecret.data()?.ownerEmail || ''
        )
          .trim()
          .toLowerCase()
          .slice(0, 200);
      }
      if (existingStatus.exists()) {
        statusExists = true;
        existingStatusOwnerHash = String(
          existingStatus.data()?.ownerEmailHash || ''
        );
      }
    } catch {
      // ignore read failure
    }

    const secretOwnerEmailHash =
      shouldPreserveExistingOwner && existingSecretOwnerHash
        ? existingSecretOwnerHash
        : defaultOwnerEmailHash;
    const statusOwnerEmailHash =
      shouldPreserveExistingOwner && existingStatusOwnerHash
        ? existingStatusOwnerHash
        : secretOwnerEmailHash;
    const resolvedSecretOwnerEmail = shouldPreserveExistingOwner
      ? existingSecretOwnerEmail
      : cleanParamOwnerEmail || existingSecretOwnerEmail;

    const batch = writeBatch(db);
    if (secretExists) {
      batch.update(secretRef, {
        accessCode: cleanCode.slice(0, 32),
        codeHash: nextCodeHash,
        ownerEmailHash: secretOwnerEmailHash,
        ...(resolvedSecretOwnerEmail
          ? { ownerEmail: resolvedSecretOwnerEmail }
          : {}),
        updatedByUid: params.uid,
        updatedAt: serverTimestamp(),
      });
    } else {
      batch.set(secretRef, {
        id: 'secret',
        accessCode: cleanCode.slice(0, 32),
        codeHash: nextCodeHash,
        ownerEmailHash: secretOwnerEmailHash,
        ...(resolvedSecretOwnerEmail
          ? { ownerEmail: resolvedSecretOwnerEmail }
          : {}),
        updatedByUid: params.uid,
        updatedAt: serverTimestamp(),
      });
    }

    if (statusExists) {
      batch.update(statusRef, {
        initialized: true,
        ownerEmailHash: statusOwnerEmailHash,
        updatedByUid: params.uid,
        updatedAt: serverTimestamp(),
      });
    } else {
      batch.set(statusRef, {
        id: 'status',
        initialized: true,
        ownerEmailHash: statusOwnerEmailHash,
        updatedByUid: params.uid,
        updatedAt: serverTimestamp(),
      });
    }

    batch.set(doc(db, 'accessCodeIndex', nextCodeHash), {
      id: nextCodeHash,
      active: true,
      updatedByUid: params.uid,
      updatedAt: serverTimestamp(),
    });

    const staleHashes = new Set<string>();
    if (existingCodeHash && existingCodeHash !== nextCodeHash) {
      staleHashes.add(existingCodeHash);
    }
    if (params.prevCode) {
      const prevHash = await getAccessCodeIndexId(params.prevCode);
      if (prevHash !== nextCodeHash) {
        staleHashes.add(prevHash);
      }
    }
    staleHashes.forEach((h) => {
      batch.delete(doc(db, 'accessCodeIndex', h));
    });

    await batch.commit();
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, 'branchAccess/secret');
  }
}

export async function fetchAdminAccessCodeFromCloud(): Promise<CloudBranchAccessSecretDoc | null> {
  if (!isFirebaseConfigured) {
    return null;
  }
  try {
    const snap = await getDocFreshOrCache(doc(db, 'branchAccess', 'secret'));
    if (!snap.exists()) return null;
    return snap.data() as CloudBranchAccessSecretDoc;
  } catch {
    return null;
  }
}

export interface CloudDynamicManagerAuthInfo {
  branchAccessInitialized: boolean;
  secretOwnerEmail: string;
  secretOwnerEmailHash: string;
  statusOwnerEmailHash: string;
  configOwnerEmail: string;
  configOwnerNik: string;
  configOwnerName: string;
  staffDirEntry: CloudStaffDirectoryDoc | null;
  staffDirOwnerEmail: string;
  staffDirOwnerEmailHash: string;
  effectiveOwnerEmailHash: string;
  offlineFallback: boolean;
}

export async function fetchDynamicManagerAuthFromCloud(params: {
  nik: string;
  email: string;
}): Promise<CloudDynamicManagerAuthInfo> {
  if (!isFirebaseConfigured) {
    return {
      branchAccessInitialized: false,
      secretOwnerEmail: '',
      secretOwnerEmailHash: '',
      statusOwnerEmailHash: '',
      configOwnerEmail: '',
      configOwnerNik: '',
      configOwnerName: '',
      staffDirEntry: null,
      staffDirOwnerEmail: '',
      staffDirOwnerEmailHash: '',
      effectiveOwnerEmailHash: '',
      offlineFallback: true,
    };
  }

  const cleanNik = String(params.nik || '').trim();
  const cleanEmail = String(params.email || '').trim().toLowerCase();

  let branchAccessInitialized = false;
  let secretOwnerEmail = '';
  let secretOwnerEmailHash = '';
  let statusOwnerEmailHash = '';
  let configOwnerEmail = '';
  let configOwnerNik = '';
  let configOwnerName = '';
  let staffDirEntry: CloudStaffDirectoryDoc | null = null;
  let offlineFallback = false;

  const [secretRes, statusRes, configRes, dirByNikRes, dirByEmailRes] =
    await Promise.allSettled([
      getDocFreshOrCache(doc(db, 'branchAccess', 'secret')),
      getDocFreshOrCache(doc(db, 'branchAccess', 'status')),
      getDocFreshOrCache(doc(db, 'branchConfig', 'main')),
      cleanNik
        ? getDocFreshOrCache(
            doc(db, 'staffDirectory', getStaffDirectoryDocId(cleanNik))
          )
        : Promise.resolve(null),
      cleanEmail
        ? findStaffDirectoryByEmailInCloud(cleanEmail)
        : Promise.resolve(null),
    ]);

  const checkUnavailable = (reason: unknown) => {
    const code =
      typeof reason === 'object' && reason !== null && 'code' in reason
        ? String((reason as { code?: string }).code || '')
        : '';
    const msg = reason instanceof Error ? reason.message.toLowerCase() : '';
    if (
      code.includes('unavailable') ||
      msg.includes('offline') ||
      (typeof navigator !== 'undefined' && !navigator.onLine)
    ) {
      offlineFallback = true;
    }
  };

  if (secretRes.status === 'fulfilled' && secretRes.value?.exists()) {
    secretOwnerEmail = String(secretRes.value.data()?.ownerEmail || '')
      .trim()
      .toLowerCase();
    secretOwnerEmailHash = String(
      secretRes.value.data()?.ownerEmailHash || ''
    ).trim();
  } else if (secretRes.status === 'rejected') {
    checkUnavailable(secretRes.reason);
  }

  if (statusRes.status === 'fulfilled' && statusRes.value?.exists()) {
    const sData = statusRes.value.data();
    branchAccessInitialized = sData?.initialized === true;
    statusOwnerEmailHash = String(sData?.ownerEmailHash || '').trim();
  } else if (statusRes.status === 'rejected') {
    checkUnavailable(statusRes.reason);
  }

  if (configRes.status === 'fulfilled' && configRes.value?.exists()) {
    const cData = configRes.value.data();
    configOwnerEmail = String(cData?.ownerEmail || '')
      .trim()
      .toLowerCase();
    configOwnerNik = String(cData?.ownerNik || '').trim();
    configOwnerName = String(cData?.ownerName || '')
      .trim()
      .toUpperCase();
  } else if (configRes.status === 'rejected') {
    checkUnavailable(configRes.reason);
  }

  if (dirByNikRes.status === 'fulfilled' && dirByNikRes.value?.exists()) {
    const candidate = dirByNikRes.value.data() as CloudStaffDirectoryDoc;
    if (candidate.isOwner) {
      staffDirEntry = candidate;
    }
  } else if (dirByNikRes.status === 'rejected') {
    checkUnavailable(dirByNikRes.reason);
  }

  if (
    !staffDirEntry &&
    dirByEmailRes.status === 'fulfilled' &&
    dirByEmailRes.value
  ) {
    if (dirByEmailRes.value.isOwner) {
      staffDirEntry = dirByEmailRes.value;
    }
  } else if (dirByEmailRes.status === 'rejected') {
    checkUnavailable(dirByEmailRes.reason);
  }

  if (!staffDirEntry && cleanEmail === BOOTSTRAP_ADMIN_EMAIL.toLowerCase()) {
    try {
      const ownerSnap = await getDocs(
        query(
          collection(db, 'staffDirectory'),
          where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL),
          where('isOwner', '==', true),
          limit(1)
        )
      );
      if (!ownerSnap.empty) {
        staffDirEntry = ownerSnap.docs[0].data() as CloudStaffDirectoryDoc;
      }
    } catch {
      // ignore if permission-denied or offline
    }
  }

  const staffDirOwnerEmail = String(staffDirEntry?.email || '')
    .trim()
    .toLowerCase();
  const staffDirOwnerEmailHash = staffDirOwnerEmail
    ? await getOwnerEmailHash(staffDirOwnerEmail)
    : '';
  const configOwnerEmailHash = configOwnerEmail
    ? await getOwnerEmailHash(configOwnerEmail)
    : '';

  const effectiveOwnerEmailHash =
    secretOwnerEmailHash ||
    configOwnerEmailHash ||
    staffDirOwnerEmailHash ||
    statusOwnerEmailHash;

  return {
    branchAccessInitialized,
    secretOwnerEmail,
    secretOwnerEmailHash,
    statusOwnerEmailHash,
    configOwnerEmail,
    configOwnerNik,
    configOwnerName,
    staffDirEntry,
    staffDirOwnerEmail,
    staffDirOwnerEmailHash,
    effectiveOwnerEmailHash,
    offlineFallback,
  };
}

export async function verifyAccessCodeInCloud(code: string): Promise<{
  valid: boolean;
  codeHash: string;
  cloudInitialized: boolean;
  offlineFallback: boolean;
}> {
  const cleanCode = normalizeAccessCode(code);
  const codeHash = cleanCode ? await getAccessCodeIndexId(cleanCode) : '';
  if (!cleanCode) {
    return {
      valid: false,
      codeHash: '',
      cloudInitialized: false,
      offlineFallback: false,
    };
  }
  if (!isFirebaseConfigured) {
    return {
      valid: false,
      codeHash,
      cloudInitialized: false,
      offlineFallback: true,
    };
  }

  try {
    const [statusSnap, indexSnap] = await Promise.all([
      getDocFreshOrCache(doc(db, 'branchAccess', 'status')),
      getDocFreshOrCache(doc(db, 'accessCodeIndex', codeHash)),
    ]);
    const cloudInitialized =
      statusSnap.exists() && statusSnap.data()?.initialized === true;
    const valid = indexSnap.exists() && indexSnap.data()?.active === true;
    return {
      valid,
      codeHash,
      cloudInitialized,
      offlineFallback: false,
    };
  } catch {
    return {
      valid: false,
      codeHash,
      cloudInitialized: false,
      offlineFallback: true,
    };
  }
}

export async function verifyStaffLoginInCloud(
  nik: string,
  name: string
): Promise<{
  found: boolean;
  loginHash: string;
  entry?: CloudStaffLoginIndexDoc;
  offlineFallback: boolean;
}> {
  const cleanNik = nik.trim();
  const cleanName = name.trim();
  if (!cleanNik || !cleanName) {
    return { found: false, loginHash: '', offlineFallback: false };
  }
  const loginHash = await getStaffLoginIndexId(cleanNik, cleanName);
  if (!isFirebaseConfigured) {
    return { found: false, loginHash, offlineFallback: true };
  }
  try {
    const snap = await getDocFreshOrCache(doc(db, 'staffLoginIndex', loginHash));
    if (!snap.exists()) {
      return { found: false, loginHash, offlineFallback: false };
    }
    return {
      found: true,
      loginHash,
      entry: snap.data() as CloudStaffLoginIndexDoc,
      offlineFallback: false,
    };
  } catch {
    return { found: false, loginHash, offlineFallback: true };
  }
}

export async function submitStaffEmailClaimInCloud(params: {
  loginHash: string;
  codeHash: string;
  staffDirId: string;
  email: string;
  device: string;
  lastLogin: string;
}): Promise<void> {
  const claimId = `${params.loginHash}_${Date.now()}`.slice(0, 128);
  try {
    await setDoc(doc(db, 'staffEmailClaims', claimId), {
      id: claimId,
      loginHash: params.loginHash,
      codeHash: params.codeHash,
      staffDirId: params.staffDirId,
      email: params.email.trim().toLowerCase().slice(0, 200),
      device: params.device.slice(0, 160),
      lastLogin: params.lastLogin.slice(0, 120),
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    console.warn('Gagal mencatat klaim email login staf ke cloud:', error);
  }
}

export async function updateStaffDirectoryEmailByAdmin(params: {
  staffDirId: string;
  email: string;
}): Promise<void> {
  const cleanEmail = params.email.trim().toLowerCase().slice(0, 200);
  if (!params.staffDirId || !cleanEmail) return;
  try {
    await updateDoc(doc(db, 'staffDirectory', params.staffDirId), {
      email: cleanEmail,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    console.warn('Gagal memperbarui email staffDirectory:', error);
  }
}

export async function deleteStaffEmailClaimInCloud(claimId: string): Promise<void> {
  try {
    await deleteDoc(doc(db, 'staffEmailClaims', claimId));
  } catch (error) {
    console.warn('Gagal menghapus klaim email yang sudah diproses:', error);
  }
}

export async function upsertStaffDirectoryInCloud(params: {
  nik: string;
  name: string;
  position: string;
  accessMode: 'FULL' | 'SELECTED';
  assignedStaff: string;
  savedSession: boolean;
  isOwner?: boolean;
  email?: string;
  boundUid?: string;
  ownerEmail?: string;
}): Promise<void> {
  const cleanNik = params.nik.trim();
  const cleanName = params.name.trim().toUpperCase();
  if (!cleanNik || !cleanName) return;

  const docId = getStaffDirectoryDocId(cleanNik);
  const docRef = doc(db, 'staffDirectory', docId);
  const path = `staffDirectory/${docId}`;

  try {
    const existingSnap = await getDoc(docRef);
    const prev = existingSnap.exists()
      ? (existingSnap.data() as Partial<CloudStaffDirectoryDoc>)
      : null;

    const isOwner = Boolean(params.isOwner ?? prev?.isOwner ?? false);
    const resolvedPosition = isOwner
      ? 'MANAGER CABANG'
      : (params.position.trim() || 'STAF LAPANG').slice(0, 64);
    const resolvedAccessMode: 'FULL' | 'SELECTED' =
      isOwner ||
      isMsaOrFsaPosition(resolvedPosition) ||
      isAsmenPosition(resolvedPosition) ||
      isTamuPosition(resolvedPosition)
        ? 'FULL'
        : params.accessMode;
    const resolvedEmail = (params.email ?? prev?.email ?? '').trim().toLowerCase().slice(0, 200);

    const payload = {
      id: docId,
      nik: cleanNik.slice(0, 64),
      normalizedNik: normalizeNikText(cleanNik).slice(0, 64),
      name: cleanName.slice(0, 120),
      normalizedName: normalizeIdentityText(cleanName).slice(0, 120),
      position: resolvedPosition,
      accessMode: resolvedAccessMode,
      assignedStaff:
        resolvedAccessMode === 'FULL'
          ? 'ALL'
          : (params.assignedStaff || cleanName).slice(0, 120),
      savedSession: params.savedSession !== false,
      email: resolvedEmail,
      boundUid: (params.boundUid ?? prev?.boundUid ?? '').trim().slice(0, 128),
      isOwner,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      updatedAt: serverTimestamp(),
    };

    const newLoginHash = await getStaffLoginIndexId(cleanNik, cleanName);
    const ownerEmailSource =
      params.ownerEmail || resolvedEmail || BOOTSTRAP_ADMIN_EMAIL;
    const ownerEmailHash = isOwner
      ? await getOwnerEmailHash(ownerEmailSource)
      : '';

    const batch = writeBatch(db);
    if (existingSnap.exists()) {
      batch.update(docRef, payload);
      if (prev?.nik && prev?.name) {
        const prevHash = await getStaffLoginIndexId(prev.nik, prev.name);
        if (prevHash !== newLoginHash) {
          batch.delete(doc(db, 'staffLoginIndex', prevHash));
        }
      }
    } else {
      batch.set(docRef, {
        ...payload,
        createdAt: serverTimestamp(),
      });
    }

    batch.set(doc(db, 'staffLoginIndex', newLoginHash), {
      id: newLoginHash,
      staffDirId: docId,
      position: resolvedPosition,
      accessMode: resolvedAccessMode,
      savedSession: params.savedSession !== false,
      isOwner,
      ownerEmailHash,
      active: true,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      updatedAt: serverTimestamp(),
    });

    await batch.commit();
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function deleteStaffDirectoryInCloud(
  nik: string,
  nameHint?: string,
  emailHint?: string
): Promise<void> {
  const cleanNik = nik.trim();
  if (!cleanNik) return;
  const docId = getStaffDirectoryDocId(cleanNik);
  const dirRef = doc(db, 'staffDirectory', docId);
  const path = `staffDirectory/${docId}`;
  try {
    let resolvedName = (nameHint || '').trim();
    let resolvedEmail = (emailHint || '').trim().toLowerCase();
    try {
      const snap = await getDoc(dirRef);
      if (snap.exists()) {
        if (!resolvedName) {
          resolvedName = String(snap.data()?.name || '').trim();
        }
        if (!resolvedEmail) {
          resolvedEmail = String(snap.data()?.email || '').trim().toLowerCase();
        }
      }
    } catch {
      // ignore
    }
    const batch = writeBatch(db);
    batch.delete(dirRef);
    if (resolvedName) {
      const loginHash = await getStaffLoginIndexId(cleanNik, resolvedName);
      batch.delete(doc(db, 'staffLoginIndex', loginHash));
    }
    if (resolvedEmail) {
      const emailHash = await getGoogleEmailIndexId(resolvedEmail);
      batch.delete(doc(db, 'googleEmailIndex', emailHash));
    }
    await batch.commit();
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export async function fetchStaffDirectoryByNikInCloud(nik: string): Promise<
  | { status: 'NOT_FOUND' }
  | { status: 'ALREADY_BOUND' }
  | { status: 'FOUND'; entry: CloudStaffDirectoryDoc }
> {
  const cleanNik = nik.trim();
  if (!cleanNik) return { status: 'NOT_FOUND' };
  const docId = getStaffDirectoryDocId(cleanNik);
  try {
    const snap = await getDoc(doc(db, 'staffDirectory', docId));
    if (!snap.exists()) return { status: 'NOT_FOUND' };
    return { status: 'FOUND', entry: snap.data() as CloudStaffDirectoryDoc };
  } catch (error) {
    const msg = error instanceof Error ? error.message.toLowerCase() : '';
    const code =
      typeof error === 'object' && error !== null && 'code' in error
        ? String((error as { code?: string }).code || '')
        : '';
    if (
      code.includes('permission-denied') ||
      msg.includes('permission-denied') ||
      msg.includes('missing or insufficient permissions')
    ) {
      return { status: 'ALREADY_BOUND' };
    }
    throw error;
  }
}

export async function findStaffDirectoryByEmailInCloud(
  email: string
): Promise<CloudStaffDirectoryDoc | null> {
  const cleanEmail = email.trim().toLowerCase();
  if (!cleanEmail) return null;
  const snap = await getDocs(
    query(
      collection(db, 'staffDirectory'),
      where('email', '==', cleanEmail),
      limit(1)
    )
  );
  if (!snap.empty) {
    return snap.docs[0].data() as CloudStaffDirectoryDoc;
  }
  const rawTrimmed = email.trim();
  if (rawTrimmed && rawTrimmed !== cleanEmail) {
    const fallbackSnap = await getDocs(
      query(
        collection(db, 'staffDirectory'),
        where('email', '==', rawTrimmed),
        limit(1)
      )
    );
    if (!fallbackSnap.empty) {
      return fallbackSnap.docs[0].data() as CloudStaffDirectoryDoc;
    }
  }
  return null;
}

export interface CloudGoogleEmailIndexDoc {
  id: string;
  staffDirId: string;
  boundUid: string;
  isOwner: boolean;
  active: boolean;
  adminEmail: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

export async function getGoogleEmailIndexId(email: string): Promise<string> {
  return sha256Hex(`google_email:${String(email || '').trim().toLowerCase()}`);
}

export async function deleteGoogleEmailIndexByEmail(
  email: string
): Promise<void> {
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!cleanEmail) return;
  try {
    const emailHash = await getGoogleEmailIndexId(cleanEmail);
    await deleteDoc(doc(db, 'googleEmailIndex', emailHash));
  } catch (error) {
    console.warn('Gagal menghapus indeks email Google:', error);
  }
}

export async function hasGoogleEmailIndexForStaffInCloud(
  email: string,
  staffDirId: string
): Promise<boolean> {
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!cleanEmail || !staffDirId) return false;
  try {
    const emailHash = await getGoogleEmailIndexId(cleanEmail);
    const snap = await getDocFreshOrCache(doc(db, 'googleEmailIndex', emailHash));
    if (!snap.exists()) return false;
    const data = snap.data() as CloudGoogleEmailIndexDoc;
    return data.active === true && data.staffDirId === staffDirId;
  } catch {
    return false;
  }
}

export type VerifyBindGoogleEmailResult =
  | { ok: true; offlineFallback?: boolean }
  | {
      ok: false;
      reason:
        | 'AUTH_REQUIRED'
        | 'EMAIL_USED_BY_OTHER_STAFF'
        | 'NIK_BOUND_TO_OTHER_EMAIL';
      message: string;
    };

export async function verifyAndBindGoogleEmailInCloud(params: {
  uid: string;
  email: string;
  nik: string;
  staffDirId?: string;
  isOwner: boolean;
}): Promise<VerifyBindGoogleEmailResult> {
  const cleanEmail = String(params.email || '').trim().toLowerCase();
  const cleanNik = String(params.nik || '').trim();
  const targetStaffDirId = (
    params.staffDirId || (cleanNik ? getStaffDirectoryDocId(cleanNik) : '')
  ).trim();

  if (!params.uid || !cleanEmail || !targetStaffDirId) {
    return {
      ok: false,
      reason: 'AUTH_REQUIRED',
      message: 'Hubungkan akun Google Anda terlebih dahulu sebelum menekan Masuk.',
    };
  }

  const emailHash = await getGoogleEmailIndexId(cleanEmail);
  const indexRef = doc(db, 'googleEmailIndex', emailHash);

  try {
    const indexSnap = await getDocFreshOrCache(indexRef);
    let alreadyIndexedForSelf = false;
    if (indexSnap.exists()) {
      const idxData = indexSnap.data() as CloudGoogleEmailIndexDoc;
      if (idxData.active !== false) {
        if (idxData.staffDirId !== targetStaffDirId) {
          return {
            ok: false,
            reason: 'EMAIL_USED_BY_OTHER_STAFF',
            message:
              'Akun Google ini sudah terdaftar untuk staf lain. Silakan gunakan akun Google pribadi Anda sendiri.',
          };
        }
        alreadyIndexedForSelf = true;
      }
    }

    // Legacy / cross-collection check on staffDirectory by email
    try {
      const dirByEmail = await findStaffDirectoryByEmailInCloud(cleanEmail);
      if (dirByEmail && dirByEmail.id !== targetStaffDirId) {
        return {
          ok: false,
          reason: 'EMAIL_USED_BY_OTHER_STAFF',
          message:
            'Akun Google ini sudah terdaftar untuk staf lain. Silakan gunakan akun Google pribadi Anda sendiri.',
        };
      }
    } catch {
      // Ignore list error if offline; server rules still enforce integrity on write
    }

    const checkAllowedByLatestOwnerHash = async (): Promise<boolean> => {
      if (!params.isOwner) return false;
      try {
        const dynAuth = await fetchDynamicManagerAuthFromCloud({
          nik: cleanNik,
          email: cleanEmail,
        });
        const enteredHash = await getOwnerEmailHash(cleanEmail);
        return (
          dynAuth.secretOwnerEmailHash === enteredHash ||
          dynAuth.statusOwnerEmailHash === enteredHash ||
          dynAuth.staffDirOwnerEmail === cleanEmail
        );
      } catch {
        return false;
      }
    };

    let allowedByLatestSecretHash = false;

    // Reverse check: ensure target NIK is not already bound to a different Google email
    const nikLookup = await fetchStaffDirectoryByNikInCloud(cleanNik);
    if (nikLookup.status === 'ALREADY_BOUND') {
      allowedByLatestSecretHash = await checkAllowedByLatestOwnerHash();
      if (!allowedByLatestSecretHash) {
        return {
          ok: false,
          reason: 'NIK_BOUND_TO_OTHER_EMAIL',
          message:
            'NIK ini sudah terikat dengan akun Google lain. Hubungi Manajer Cabang untuk Reset Email jika ingin mengganti akun.',
        };
      }
    }
    if (nikLookup.status === 'FOUND') {
      const existingEmail = String(nikLookup.entry.email || '')
        .trim()
        .toLowerCase();
      if (existingEmail && existingEmail !== cleanEmail) {
        allowedByLatestSecretHash = await checkAllowedByLatestOwnerHash();
        if (!allowedByLatestSecretHash) {
          return {
            ok: false,
            reason: 'NIK_BOUND_TO_OTHER_EMAIL',
            message:
              'NIK ini sudah terikat dengan akun Google lain. Hubungi Manajer Cabang untuk Reset Email jika ingin mengganti akun.',
          };
        }
      }
      if (!params.isOwner && nikLookup.entry.isOwner) {
        return {
          ok: false,
          reason: 'EMAIL_USED_BY_OTHER_STAFF',
          message:
            'Akun Google ini sudah terdaftar untuk staf lain. Silakan gunakan akun Google pribadi Anda sendiri.',
        };
      }
    }

    if (!alreadyIndexedForSelf) {
      await setDoc(indexRef, {
        id: emailHash,
        staffDirId: targetStaffDirId,
        boundUid: params.uid.slice(0, 128),
        isOwner: Boolean(params.isOwner),
        active: true,
        adminEmail: BOOTSTRAP_ADMIN_EMAIL,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }

    return { ok: true };
  } catch (error) {
    const code =
      typeof error === 'object' && error !== null && 'code' in error
        ? String((error as { code?: string }).code || '')
        : '';
    const msg = error instanceof Error ? error.message.toLowerCase() : '';

    if (
      code.includes('permission-denied') ||
      msg.includes('permission-denied') ||
      msg.includes('missing or insufficient permissions')
    ) {
      try {
        const recheckSnap = await getDocFreshOrCache(indexRef);
        if (recheckSnap.exists()) {
          const data = recheckSnap.data() as CloudGoogleEmailIndexDoc;
          if (data.staffDirId && data.staffDirId !== targetStaffDirId) {
            return {
              ok: false,
              reason: 'EMAIL_USED_BY_OTHER_STAFF',
              message:
                'Akun Google ini sudah terdaftar untuk staf lain. Silakan gunakan akun Google pribadi Anda sendiri.',
            };
          }
          if (data.staffDirId === targetStaffDirId) {
            return { ok: true };
          }
        }
      } catch {
        // fall through
      }
      if (params.isOwner) {
        try {
          const dynAuth = await fetchDynamicManagerAuthFromCloud({
            nik: cleanNik,
            email: cleanEmail,
          });
          const enteredHash = await getOwnerEmailHash(cleanEmail);
          if (
            dynAuth.secretOwnerEmailHash === enteredHash ||
            dynAuth.statusOwnerEmailHash === enteredHash ||
            dynAuth.staffDirOwnerEmail === cleanEmail
          ) {
            return { ok: true };
          }
        } catch {
          // fall through
        }
      }
      return {
        ok: false,
        reason: 'NIK_BOUND_TO_OTHER_EMAIL',
        message:
          'NIK ini sudah terikat dengan akun Google lain. Hubungi Manajer Cabang untuk Reset Email jika ingin mengganti akun.',
      };
    }

    if (
      code.includes('unavailable') ||
      msg.includes('offline') ||
      (typeof navigator !== 'undefined' && !navigator.onLine)
    ) {
      return { ok: true, offlineFallback: true };
    }

    handleFirestoreError(error, OperationType.WRITE, `googleEmailIndex/${emailHash}`);
  }
}

export async function resetStaffEmailBindingInCloud(params: {
  nik: string;
  emailHints?: Array<string | undefined>;
  cloudMemberUid?: string;
}): Promise<void> {
  const cleanNik = String(params.nik || '').trim();
  const normNik = normalizeNikText(cleanNik);
  const dirId = cleanNik ? getStaffDirectoryDocId(cleanNik) : '';

  const emailsToFree = new Set<string>();
  const uidsToRemove = new Set<string>();

  (params.emailHints || []).forEach((em) => {
    const clean = String(em || '').trim().toLowerCase();
    if (clean) emailsToFree.add(clean);
  });
  if (params.cloudMemberUid) {
    uidsToRemove.add(params.cloudMemberUid.trim());
  }

  if (dirId) {
    const dirRef = doc(db, 'staffDirectory', dirId);
    try {
      const dirSnap = await getDoc(dirRef);
      if (dirSnap.exists()) {
        const dirData = dirSnap.data() as CloudStaffDirectoryDoc;
        if (dirData.isOwner) {
          throw new Error('Akun email pemilik/manajer utama tidak dapat direset di sini.');
        }
        if (dirData.email) {
          emailsToFree.add(String(dirData.email).trim().toLowerCase());
        }
        if (dirData.boundUid) {
          uidsToRemove.add(String(dirData.boundUid).trim());
        }
        await updateDoc(dirRef, {
          email: '',
          boundUid: '',
          updatedAt: serverTimestamp(),
        });
      }
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, `staffDirectory/${dirId}`);
    }
  }

  if (normNik) {
    try {
      const membersSnap = await getDocs(
        query(
          collection(db, 'approvedMembers'),
          where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
        )
      );
      membersSnap.docs.forEach((d) => {
        const data = d.data() as CloudApprovedMemberDoc;
        if (normalizeNikText(data.nik) === normNik) {
          uidsToRemove.add(d.id);
          if (data.email) {
            emailsToFree.add(String(data.email).trim().toLowerCase());
          }
        }
      });
    } catch (error) {
      console.warn('Gagal memeriksa approvedMembers saat reset email:', error);
    }
  }

  if (dirId) {
    try {
      const claimsSnap = await getDocs(
        query(
          collection(db, 'staffEmailClaims'),
          where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
        )
      );
      for (const claimDoc of claimsSnap.docs) {
        const claimData = claimDoc.data() as CloudStaffEmailClaimDoc;
        if (claimData.staffDirId === dirId) {
          if (claimData.email) {
            emailsToFree.add(String(claimData.email).trim().toLowerCase());
          }
          await deleteDoc(doc(db, 'staffEmailClaims', claimDoc.id));
        }
      }
    } catch (error) {
      console.warn('Gagal membersihkan staffEmailClaims saat reset email:', error);
    }
  }

  for (const uid of uidsToRemove) {
    if (!uid) continue;
    try {
      await deleteApprovedMemberInCloud(uid);
    } catch (error) {
      console.warn('Gagal menghapus approvedMember saat reset email:', error);
    }
  }

  for (const em of emailsToFree) {
    await deleteGoogleEmailIndexByEmail(em);
  }
}

export async function reclaimBootstrapOwnerEmailInCloud(params: {
  uid: string;
  email: string;
  nik: string;
  name: string;
  accessCode?: string;
  staffDirId?: string;
}): Promise<void> {
  const cleanEmail = String(params.email || '').trim().toLowerCase();
  const cleanNik = String(params.nik || '').trim();
  const cleanName = String(params.name || '').trim().toUpperCase();
  if (
    !params.uid ||
    cleanEmail !== BOOTSTRAP_ADMIN_EMAIL.toLowerCase() ||
    !cleanNik ||
    !cleanName
  ) {
    throw new Error(
      'Hanya akun Google Admin Utama terverifikasi yang dapat mereset ikatan email Manajer.'
    );
  }

  const targetDirId = (
    params.staffDirId || getStaffDirectoryDocId(cleanNik)
  ).trim();

  // 1. Free any forgotten old email previously bound to the owner staffDirectory doc
  try {
    const ownerDirSnap = await getDocFreshOrCache(
      doc(db, 'staffDirectory', targetDirId)
    );
    if (ownerDirSnap.exists()) {
      const prevEmail = String(ownerDirSnap.data()?.email || '')
        .trim()
        .toLowerCase();
      if (prevEmail && prevEmail !== cleanEmail) {
        await deleteGoogleEmailIndexByEmail(prevEmail);
      }
    }
  } catch (err) {
    console.warn('Lewati pemeriksaan email lama staffDirectory pemilik:', err);
  }

  // 2. Clear any stale non-owner staffDirectory doc that might have bound cleanEmail
  try {
    const conflictingDir = await findStaffDirectoryByEmailInCloud(cleanEmail);
    if (conflictingDir && conflictingDir.id !== targetDirId) {
      await updateDoc(doc(db, 'staffDirectory', conflictingDir.id), {
        email: '',
        boundUid: '',
        updatedAt: serverTimestamp(),
      });
    }
  } catch (err) {
    console.warn('Lewati pembersihan duplikasi staffDirectory:', err);
  }

  // 3. Upsert owner staffDirectory + staffLoginIndex with cleanEmail as ownerEmailHash
  await upsertStaffDirectoryInCloud({
    nik: cleanNik,
    name: cleanName,
    position: 'MANAGER CABANG',
    accessMode: 'FULL',
    assignedStaff: 'ALL',
    savedSession: true,
    isOwner: true,
    email: cleanEmail,
    boundUid: params.uid.slice(0, 128),
    ownerEmail: cleanEmail,
  });

  // 4. Rebind googleEmailIndex for cleanEmail to the owner staffDirId
  const emailHash = await getGoogleEmailIndexId(cleanEmail);
  const indexRef = doc(db, 'googleEmailIndex', emailHash);
  try {
    const existingIndexSnap = await getDocFreshOrCache(indexRef);
    if (existingIndexSnap.exists()) {
      await updateDoc(indexRef, {
        staffDirId: targetDirId,
        boundUid: params.uid.slice(0, 128),
        isOwner: true,
        active: true,
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(indexRef, {
        id: emailHash,
        staffDirId: targetDirId,
        boundUid: params.uid.slice(0, 128),
        isOwner: true,
        active: true,
        adminEmail: BOOTSTRAP_ADMIN_EMAIL,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (error) {
    handleFirestoreError(
      error,
      OperationType.WRITE,
      `googleEmailIndex/${emailHash}`
    );
  }

  // 5. Ensure branchAccess/secret, branchAccess/status, and accessCodeIndex exist and have latest ownerEmailHash
  try {
    const ownerEmailHash = await getOwnerEmailHash(cleanEmail);
    const secretRef = doc(db, 'branchAccess', 'secret');
    const statusRef = doc(db, 'branchAccess', 'status');
    const [secretSnap, statusSnap] = await Promise.all([
      getDocFreshOrCache(secretRef),
      getDocFreshOrCache(statusRef),
    ]);

    if (!secretSnap.exists() || !statusSnap.exists()) {
      const existingAccessCode = secretSnap.exists()
        ? String(secretSnap.data()?.accessCode || '')
        : '';
      const fallbackCode = normalizeAccessCode(
        params.accessCode || existingAccessCode || DEFAULT_ACCESS_CODE
      );
      await saveAccessCodeToCloud({
        uid: params.uid,
        nextCode:
          fallbackCode.length >= 3 ? fallbackCode : DEFAULT_ACCESS_CODE,
        ownerEmail: cleanEmail,
      });
    } else {
      const existingCodeHash = String(secretSnap.data()?.codeHash || '').trim();
      let codeIndexExists = false;
      if (existingCodeHash) {
        try {
          const idxSnap = await getDocFreshOrCache(
            doc(db, 'accessCodeIndex', existingCodeHash)
          );
          codeIndexExists = idxSnap.exists() && idxSnap.data()?.active === true;
        } catch {
          codeIndexExists = false;
        }
      }
      if (!codeIndexExists) {
        const existingAccessCode = String(
          secretSnap.data()?.accessCode || ''
        );
        const fallbackCode = normalizeAccessCode(
          params.accessCode || existingAccessCode || DEFAULT_ACCESS_CODE
        );
        await saveAccessCodeToCloud({
          uid: params.uid,
          nextCode:
            fallbackCode.length >= 3 ? fallbackCode : DEFAULT_ACCESS_CODE,
          ownerEmail: cleanEmail,
        });
      } else {
        await updateDoc(secretRef, {
          ownerEmailHash,
          ownerEmail: cleanEmail,
          updatedByUid: params.uid,
          updatedAt: serverTimestamp(),
        });
        await updateDoc(statusRef, {
          ownerEmailHash,
          updatedByUid: params.uid,
          updatedAt: serverTimestamp(),
        });
      }
    }
  } catch (err) {
    console.warn('Lewati pembaruan ownerEmailHash pada branchAccess:', err);
  }
}

export async function checkBranchRegistrationStatusInCloud(): Promise<{
  initialized: boolean;
  ownerEmailHash: string;
  offlineFallback: boolean;
}> {
  if (!isFirebaseConfigured) {
    return { initialized: false, ownerEmailHash: '', offlineFallback: true };
  }
  try {
    const snap = await getDocFreshOrCache(doc(db, 'branchAccess', 'status'));
    if (!snap.exists()) {
      return { initialized: false, ownerEmailHash: '', offlineFallback: false };
    }
    const data = snap.data();
    return {
      initialized: data?.initialized === true,
      ownerEmailHash: String(data?.ownerEmailHash || '').trim(),
      offlineFallback: false,
    };
  } catch (error) {
    const code =
      typeof error === 'object' && error !== null && 'code' in error
        ? String((error as { code?: string }).code || '')
        : '';
    const msg = error instanceof Error ? error.message.toLowerCase() : '';
    const isOffline =
      code.includes('unavailable') ||
      msg.includes('offline') ||
      (typeof navigator !== 'undefined' && !navigator.onLine);
    return { initialized: false, ownerEmailHash: '', offlineFallback: isOffline };
  }
}

export async function registerNewBranchOwnerInCloud(params: {
  uid?: string;
  email: string;
  nik: string;
  name: string;
  branchName?: string;
  accessCode: string;
  deviceLabel?: string;
  lastLoginLabel?: string;
}): Promise<{
  status:
    | 'CLOUD_INITIALIZED'
    | 'ALREADY_INITIALIZED_LOCAL_SAVED'
    | 'OFFLINE_LOCAL_SAVED'
    | 'LOCAL_ONLY_NO_GOOGLE';
}> {
  const cleanEmail = String(params.email || '').trim().toLowerCase().slice(0, 200);
  const cleanNik = String(params.nik || '').trim().slice(0, 64);
  const cleanName = String(params.name || '').trim().toUpperCase().slice(0, 120);
  const cleanBranchName = String(params.branchName || '').trim().slice(0, 120);
  const cleanCode = normalizeAccessCode(params.accessCode || '');

  if (!cleanNik || !cleanName || !cleanEmail || cleanCode.length < 3) {
    throw new Error('Data pendaftaran cabang belum lengkap.');
  }

  if (!isFirebaseConfigured) {
    return { status: 'OFFLINE_LOCAL_SAVED' };
  }

  if (!params.uid) {
    return { status: 'LOCAL_ONLY_NO_GOOGLE' };
  }

  const regStatus = await checkBranchRegistrationStatusInCloud();
  if (regStatus.offlineFallback) {
    return { status: 'OFFLINE_LOCAL_SAVED' };
  }
  if (regStatus.initialized) {
    return { status: 'ALREADY_INITIALIZED_LOCAL_SAVED' };
  }

  const codeHash = await getAccessCodeIndexId(cleanCode);
  const ownerEmailHash = await getOwnerEmailHash(cleanEmail);
  const googleEmailHash = await getGoogleEmailIndexId(cleanEmail);
  const dirId = getStaffDirectoryDocId(cleanNik);
  const loginHash = await getStaffLoginIndexId(cleanNik, cleanName);
  const cleanUid = params.uid.trim().slice(0, 128);
  const device = (params.deviceLabel || 'Web / Mobile App').slice(0, 160);
  const lastLogin = (
    params.lastLoginLabel || new Date().toLocaleString('id-ID')
  ).slice(0, 120);

  let branchConfigExists = false;
  try {
    const cfgSnap = await getDocFreshOrCache(doc(db, 'branchConfig', 'main'));
    branchConfigExists = cfgSnap.exists();
  } catch {
    branchConfigExists = false;
  }

  try {
    const batch = writeBatch(db);
    batch.set(doc(db, 'branchAccess', 'status'), {
      id: 'status',
      initialized: true,
      ownerEmailHash,
      updatedByUid: cleanUid,
      updatedAt: serverTimestamp(),
    });
    batch.set(doc(db, 'branchAccess', 'secret'), {
      id: 'secret',
      accessCode: cleanCode.slice(0, 32),
      codeHash,
      ownerEmailHash,
      ownerEmail: cleanEmail,
      updatedByUid: cleanUid,
      updatedAt: serverTimestamp(),
    });
    if (!branchConfigExists) {
      batch.set(doc(db, 'branchConfig', 'main'), {
        name: cleanName,
        idTitle: `${cleanNik} · Manager Cabang`.slice(0, 160),
        ownerEmail: cleanEmail,
        ownerNik: cleanNik,
        ownerName: cleanName,
        ...(cleanBranchName ? { branchName: cleanBranchName } : {}),
        updatedByUid: cleanUid,
        updatedAt: serverTimestamp(),
      });
    }
    batch.set(doc(db, 'accessCodeIndex', codeHash), {
      id: codeHash,
      active: true,
      updatedByUid: cleanUid,
      updatedAt: serverTimestamp(),
    });
    batch.set(doc(db, 'staffDirectory', dirId), {
      id: dirId,
      nik: cleanNik,
      normalizedNik: normalizeNikText(cleanNik).slice(0, 64),
      name: cleanName,
      normalizedName: normalizeIdentityText(cleanName).slice(0, 120),
      position: 'MANAGER CABANG',
      accessMode: 'FULL',
      assignedStaff: 'ALL',
      savedSession: true,
      email: cleanEmail,
      boundUid: cleanUid,
      isOwner: true,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    batch.set(doc(db, 'staffLoginIndex', loginHash), {
      id: loginHash,
      staffDirId: dirId,
      position: 'MANAGER CABANG',
      accessMode: 'FULL',
      savedSession: true,
      isOwner: true,
      ownerEmailHash,
      active: true,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      updatedAt: serverTimestamp(),
    });
    batch.set(doc(db, 'googleEmailIndex', googleEmailHash), {
      id: googleEmailHash,
      staffDirId: dirId,
      boundUid: cleanUid,
      isOwner: true,
      active: true,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    batch.set(doc(db, 'approvedMembers', cleanUid), {
      uid: cleanUid,
      email: cleanEmail,
      name: cleanName,
      nik: cleanNik,
      position: 'MANAGER CABANG',
      accessMode: 'FULL',
      assignedStaff: 'ALL',
      savedSession: true,
      device,
      lastLogin,
      passwordResetAt: '-',
      active: true,
      directoryId: dirId,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });

    await batch.commit();
    return { status: 'CLOUD_INITIALIZED' };
  } catch (error) {
    const code =
      typeof error === 'object' && error !== null && 'code' in error
        ? String((error as { code?: string }).code || '')
        : '';
    const msg = error instanceof Error ? error.message.toLowerCase() : '';
    if (
      code.includes('unavailable') ||
      msg.includes('offline') ||
      (typeof navigator !== 'undefined' && !navigator.onLine)
    ) {
      return { status: 'OFFLINE_LOCAL_SAVED' };
    }
    if (
      code.includes('permission-denied') ||
      msg.includes('permission-denied') ||
      msg.includes('missing or insufficient permissions')
    ) {
      return { status: 'ALREADY_INITIALIZED_LOCAL_SAVED' };
    }
    throw error;
  }
}

export async function transferBranchOwnershipInCloud(params: {
  actorUid: string;
  prevNik: string;
  prevName: string;
  prevEmail?: string;
  nextNik: string;
  nextName: string;
  nextEmail: string;
  branchName?: string;
  accessCode: string;
  updateAccessCode?: boolean;
}): Promise<{ synced: boolean; demotedActorEmailChanged: boolean }> {
  const cleanPrevNik = String(params.prevNik || '').trim();
  const cleanPrevName = String(params.prevName || '').trim().toUpperCase();
  const cleanPrevEmail = String(params.prevEmail || '').trim().toLowerCase();
  const cleanNextNik = String(params.nextNik || '').trim().slice(0, 64);
  const cleanNextName = String(params.nextName || '').trim().toUpperCase().slice(0, 120);
  const cleanNextEmail = String(params.nextEmail || '').trim().toLowerCase().slice(0, 200);
  const cleanBranchName =
    params.branchName !== undefined
      ? String(params.branchName || '').trim().slice(0, 120)
      : undefined;
  const cleanCode = normalizeAccessCode(params.accessCode || DEFAULT_ACCESS_CODE);
  const safeCode = cleanCode.length >= 3 ? cleanCode : DEFAULT_ACCESS_CODE;
  const cleanActorUid = String(params.actorUid || '').trim().slice(0, 128);

  if (!isFirebaseConfigured || !cleanActorUid || !cleanNextNik || !cleanNextName || !cleanNextEmail) {
    return { synced: false, demotedActorEmailChanged: false };
  }

  const prevDirId = cleanPrevNik ? getStaffDirectoryDocId(cleanPrevNik) : '';
  const nextDirId = getStaffDirectoryDocId(cleanNextNik);
  const prevLoginHash =
    cleanPrevNik && cleanPrevName
      ? await getStaffLoginIndexId(cleanPrevNik, cleanPrevName)
      : '';
  const nextLoginHash = await getStaffLoginIndexId(cleanNextNik, cleanNextName);
  const nextOwnerEmailHash = await getOwnerEmailHash(cleanNextEmail);
  const nextGoogleEmailHash = await getGoogleEmailIndexId(cleanNextEmail);
  const prevGoogleEmailHash = cleanPrevEmail
    ? await getGoogleEmailIndexId(cleanPrevEmail)
    : '';
  const codeHash = await getAccessCodeIndexId(safeCode);

  const actorAuthEmail = (auth.currentUser?.email || '').trim().toLowerCase();
  const demotedActorEmailChanged =
    Boolean(actorAuthEmail) && actorAuthEmail !== cleanNextEmail;

  try {
    // Gather existing records so we cleanly migrate ownership without leaving orphaned locks
    const [
      secretSnap,
      statusSnap,
      configSnap,
      nextDirSnap,
      prevDirSnap,
      nextEmailIndexSnap,
      membersSnap,
      dirListSnap,
    ] = await Promise.all([
      getDocFreshOrCache(doc(db, 'branchAccess', 'secret')).catch(() => null),
      getDocFreshOrCache(doc(db, 'branchAccess', 'status')).catch(() => null),
      getDocFreshOrCache(doc(db, 'branchConfig', 'main')).catch(() => null),
      getDocFreshOrCache(doc(db, 'staffDirectory', nextDirId)).catch(() => null),
      prevDirId && prevDirId !== nextDirId
        ? getDocFreshOrCache(doc(db, 'staffDirectory', prevDirId)).catch(() => null)
        : Promise.resolve(null),
      getDocFreshOrCache(doc(db, 'googleEmailIndex', nextGoogleEmailHash)).catch(
        () => null
      ),
      getDocs(
        query(
          collection(db, 'approvedMembers'),
          where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
        )
      ).catch(() => null),
      getDocs(
        query(
          collection(db, 'staffDirectory'),
          where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
        )
      ).catch(() => null),
    ]);

    const existingNextDir = nextDirSnap?.exists()
      ? (nextDirSnap.data() as CloudStaffDirectoryDoc)
      : null;
    const existingPrevDir = prevDirSnap?.exists()
      ? (prevDirSnap.data() as CloudStaffDirectoryDoc)
      : null;

    // Determine whether the new owner already has a Firebase UID in approvedMembers
    let newOwnerUid = '';
    const prevOwnerMemberDocs: CloudApprovedMemberDoc[] = [];
    let newOwnerMemberDoc: CloudApprovedMemberDoc | null = null;

    if (membersSnap) {
      membersSnap.docs.forEach((d) => {
        const m = d.data() as CloudApprovedMemberDoc;
        const mEmail = String(m.email || '').trim().toLowerCase();
        const mNikNorm = normalizeNikText(m.nik || '');
        if (mEmail === cleanNextEmail) {
          newOwnerUid = d.id;
          newOwnerMemberDoc = m;
        } else if (
          (cleanPrevEmail && mEmail === cleanPrevEmail) ||
          (cleanPrevNik && mNikNorm === normalizeNikText(cleanPrevNik))
        ) {
          prevOwnerMemberDocs.push(m);
        }
      });
    }
    if (
      !newOwnerUid &&
      existingNextDir?.email &&
      existingNextDir.email.trim().toLowerCase() === cleanNextEmail &&
      existingNextDir.boundUid
    ) {
      newOwnerUid = existingNextDir.boundUid.trim();
    }
    if (!newOwnerUid && actorAuthEmail === cleanNextEmail) {
      newOwnerUid = cleanActorUid;
    }

    const batch = writeBatch(db);

    // 1. Update branchAccess/secret, branchAccess/status, branchConfig/main, and ensure accessCodeIndex
    const existingSecretData = secretSnap?.exists() ? secretSnap.data() : null;
    const existingAccessCode = normalizeAccessCode(
      String(existingSecretData?.accessCode || '')
    );
    const existingCodeHash = String(existingSecretData?.codeHash || '').trim();
    const resolvedAccessCode =
      params.updateAccessCode && cleanCode.length >= 3
        ? cleanCode
        : existingAccessCode || safeCode;
    const resolvedCodeHash = await getAccessCodeIndexId(resolvedAccessCode);

    if (secretSnap?.exists()) {
      batch.update(doc(db, 'branchAccess', 'secret'), {
        accessCode: resolvedAccessCode.slice(0, 32),
        codeHash: resolvedCodeHash,
        ownerEmailHash: nextOwnerEmailHash,
        ownerEmail: cleanNextEmail,
        updatedByUid: cleanActorUid,
        updatedAt: serverTimestamp(),
      });
    } else {
      batch.set(doc(db, 'branchAccess', 'secret'), {
        id: 'secret',
        accessCode: resolvedAccessCode.slice(0, 32),
        codeHash: resolvedCodeHash,
        ownerEmailHash: nextOwnerEmailHash,
        ownerEmail: cleanNextEmail,
        updatedByUid: cleanActorUid,
        updatedAt: serverTimestamp(),
      });
    }

    const branchConfigOwnerPatch = {
      name: cleanNextName,
      idTitle: `${cleanNextNik} · Manager Cabang`.slice(0, 160),
      ownerEmail: cleanNextEmail,
      ownerNik: cleanNextNik,
      ownerName: cleanNextName,
      ...(cleanBranchName !== undefined ? { branchName: cleanBranchName } : {}),
      updatedByUid: cleanActorUid,
      updatedAt: serverTimestamp(),
    };

    if (configSnap?.exists()) {
      batch.update(doc(db, 'branchConfig', 'main'), branchConfigOwnerPatch);
    } else {
      batch.set(doc(db, 'branchConfig', 'main'), branchConfigOwnerPatch);
    }

    if (statusSnap?.exists()) {
      batch.update(doc(db, 'branchAccess', 'status'), {
        initialized: true,
        ownerEmailHash: nextOwnerEmailHash,
        updatedByUid: cleanActorUid,
        updatedAt: serverTimestamp(),
      });
    } else {
      batch.set(doc(db, 'branchAccess', 'status'), {
        id: 'status',
        initialized: true,
        ownerEmailHash: nextOwnerEmailHash,
        updatedByUid: cleanActorUid,
        updatedAt: serverTimestamp(),
      });
    }

    if (existingCodeHash && existingCodeHash !== resolvedCodeHash) {
      batch.delete(doc(db, 'accessCodeIndex', existingCodeHash));
    }
    if (existingAccessCode && existingAccessCode !== resolvedAccessCode) {
      const oldComputedCodeHash = await getAccessCodeIndexId(existingAccessCode);
      if (
        oldComputedCodeHash !== resolvedCodeHash &&
        oldComputedCodeHash !== existingCodeHash
      ) {
        batch.delete(doc(db, 'accessCodeIndex', oldComputedCodeHash));
      }
    }

    batch.set(doc(db, 'accessCodeIndex', resolvedCodeHash || codeHash), {
      id: resolvedCodeHash || codeHash,
      active: true,
      updatedByUid: cleanActorUid,
      updatedAt: serverTimestamp(),
    });

    // 2. Demote any stale owner docs or conflicting email bindings in staffDirectory
    if (dirListSnap) {
      for (const d of dirListSnap.docs) {
        const entry = d.data() as CloudStaffDirectoryDoc;
        if (d.id === nextDirId) continue;
        const entryEmail = String(entry.email || '').trim().toLowerCase();
        const isOldOwnerDoc = d.id === prevDirId;
        const hasConflictingEmail = entryEmail === cleanNextEmail;
        if (entry.isOwner || hasConflictingEmail) {
          const nextPos =
            isOldOwnerDoc || entry.isOwner
              ? 'ASMEN'
              : entry.position || 'STAF LAPANG';
          batch.update(doc(db, 'staffDirectory', d.id), {
            isOwner: false,
            position: nextPos,
            email: hasConflictingEmail ? '' : entry.email || '',
            boundUid: hasConflictingEmail ? '' : entry.boundUid || '',
            updatedAt: serverTimestamp(),
          });
          if (entry.nik && entry.name) {
            const staleHash = await getStaffLoginIndexId(entry.nik, entry.name);
            if (staleHash !== nextLoginHash) {
              batch.set(doc(db, 'staffLoginIndex', staleHash), {
                id: staleHash,
                staffDirId: d.id,
                position: nextPos,
                accessMode: 'FULL',
                savedSession: entry.savedSession !== false,
                isOwner: false,
                ownerEmailHash: '',
                active: true,
                adminEmail: BOOTSTRAP_ADMIN_EMAIL,
                updatedAt: serverTimestamp(),
              });
            }
          }
        }
      }
    } else if (existingPrevDir && prevDirId && prevDirId !== nextDirId) {
      batch.update(doc(db, 'staffDirectory', prevDirId), {
        isOwner: false,
        position: 'ASMEN',
        updatedAt: serverTimestamp(),
      });
      if (prevLoginHash && prevLoginHash !== nextLoginHash) {
        batch.set(doc(db, 'staffLoginIndex', prevLoginHash), {
          id: prevLoginHash,
          staffDirId: prevDirId,
          position: 'ASMEN',
          accessMode: 'FULL',
          savedSession: existingPrevDir.savedSession !== false,
          isOwner: false,
          ownerEmailHash: '',
          active: true,
          adminEmail: BOOTSTRAP_ADMIN_EMAIL,
          updatedAt: serverTimestamp(),
        });
      }
    }

    // 3. Upsert the new owner in staffDirectory + staffLoginIndex
    const nextDirPayload = {
      id: nextDirId,
      nik: cleanNextNik,
      normalizedNik: normalizeNikText(cleanNextNik).slice(0, 64),
      name: cleanNextName,
      normalizedName: normalizeIdentityText(cleanNextName).slice(0, 120),
      position: 'MANAGER CABANG',
      accessMode: 'FULL' as const,
      assignedStaff: 'ALL',
      savedSession: true,
      email: cleanNextEmail,
      boundUid: newOwnerUid.slice(0, 128),
      isOwner: true,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      updatedAt: serverTimestamp(),
    };
    if (existingNextDir) {
      batch.update(doc(db, 'staffDirectory', nextDirId), nextDirPayload);
      if (existingNextDir.nik && existingNextDir.name) {
        const oldHashForSameDir = await getStaffLoginIndexId(
          existingNextDir.nik,
          existingNextDir.name
        );
        if (oldHashForSameDir !== nextLoginHash) {
          batch.delete(doc(db, 'staffLoginIndex', oldHashForSameDir));
        }
      }
      // If same NIK changed email, release old email from googleEmailIndex
      const prevBoundOnNext = String(existingNextDir.email || '')
        .trim()
        .toLowerCase();
      if (prevBoundOnNext && prevBoundOnNext !== cleanNextEmail) {
        const oldEmailHash = await getGoogleEmailIndexId(prevBoundOnNext);
        batch.delete(doc(db, 'googleEmailIndex', oldEmailHash));
      }
    } else {
      batch.set(doc(db, 'staffDirectory', nextDirId), {
        ...nextDirPayload,
        createdAt: serverTimestamp(),
      });
    }

    if (
      prevDirId === nextDirId &&
      prevLoginHash &&
      prevLoginHash !== nextLoginHash
    ) {
      batch.delete(doc(db, 'staffLoginIndex', prevLoginHash));
    }

    batch.set(doc(db, 'staffLoginIndex', nextLoginHash), {
      id: nextLoginHash,
      staffDirId: nextDirId,
      position: 'MANAGER CABANG',
      accessMode: 'FULL',
      savedSession: true,
      isOwner: true,
      ownerEmailHash: nextOwnerEmailHash,
      active: true,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      updatedAt: serverTimestamp(),
    });

    // 4. Clean/rebind googleEmailIndex for old & new owner emails
    if (
      prevDirId === nextDirId &&
      prevGoogleEmailHash &&
      prevGoogleEmailHash !== nextGoogleEmailHash
    ) {
      batch.delete(doc(db, 'googleEmailIndex', prevGoogleEmailHash));
    } else if (
      prevDirId !== nextDirId &&
      prevGoogleEmailHash &&
      prevGoogleEmailHash !== nextGoogleEmailHash
    ) {
      // Old owner was demoted to ASMEN on prevDirId; update their googleEmailIndex isOwner -> false if exists
      try {
        const prevIdxSnap = await getDocFreshOrCache(
          doc(db, 'googleEmailIndex', prevGoogleEmailHash)
        );
        if (prevIdxSnap.exists()) {
          batch.update(doc(db, 'googleEmailIndex', prevGoogleEmailHash), {
            staffDirId: prevDirId,
            isOwner: false,
            active: true,
            updatedAt: serverTimestamp(),
          });
        }
      } catch {
        // ignore
      }
    }

    if (newOwnerUid) {
      if (nextEmailIndexSnap?.exists()) {
        batch.update(doc(db, 'googleEmailIndex', nextGoogleEmailHash), {
          staffDirId: nextDirId,
          boundUid: newOwnerUid.slice(0, 128),
          isOwner: true,
          active: true,
          updatedAt: serverTimestamp(),
        });
      } else {
        batch.set(doc(db, 'googleEmailIndex', nextGoogleEmailHash), {
          id: nextGoogleEmailHash,
          staffDirId: nextDirId,
          boundUid: newOwnerUid.slice(0, 128),
          isOwner: true,
          active: true,
          adminEmail: BOOTSTRAP_ADMIN_EMAIL,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
    } else if (nextEmailIndexSnap?.exists()) {
      // Free stale index so new owner can self-bind seamlessly on first login
      batch.delete(doc(db, 'googleEmailIndex', nextGoogleEmailHash));
    }

    // 5. Upgrade new owner's existing approvedMembers doc (if they logged in before)
    if (newOwnerUid && newOwnerMemberDoc) {
      batch.update(doc(db, 'approvedMembers', newOwnerUid), {
        nik: cleanNextNik,
        name: cleanNextName,
        position: 'MANAGER CABANG',
        accessMode: 'FULL',
        assignedStaff: 'ALL',
        active: true,
        directoryId: nextDirId,
        updatedAt: serverTimestamp(),
      });
    }

    // 6. Demote or release previous owner's approvedMembers doc if email changed
    for (const prevM of prevOwnerMemberDocs) {
      if (prevM.uid === newOwnerUid) continue;
      if (prevDirId === nextDirId) {
        // Same NIK moved to a different Google email -> remove old email's member grant so old email cannot keep stale binding
        batch.delete(doc(db, 'approvedMembers', prevM.uid));
      } else {
        // Transferred to a different NIK -> demote old manager to ASMEN so they still have clean non-owner access
        batch.update(doc(db, 'approvedMembers', prevM.uid), {
          position: 'ASMEN',
          accessMode: 'FULL',
          assignedStaff: 'ALL',
          directoryId: prevDirId,
          updatedAt: serverTimestamp(),
        });
      }
    }

    await batch.commit();
    return { synced: true, demotedActorEmailChanged };
  } catch (error) {
    console.warn('Gagal menyinkronkan pemindahan kepemilikan ke cloud:', error);
    return { synced: false, demotedActorEmailChanged };
  }
}

export async function bindVerifiedManagerSessionInCloud(params: {
  uid: string;
  email: string;
  nik: string;
  name: string;
  accessCode?: string;
  staffDirId?: string;
  deviceLabel?: string;
  lastLoginLabel?: string;
}): Promise<void> {
  if (!isFirebaseConfigured) return;
  const cleanEmail = String(params.email || '').trim().toLowerCase().slice(0, 200);
  const cleanNik = String(params.nik || '').trim().slice(0, 64);
  const cleanName = String(params.name || '').trim().toUpperCase().slice(0, 120);
  const cleanUid = String(params.uid || '').trim().slice(0, 128);
  if (!cleanUid || !cleanEmail || !cleanNik || !cleanName) return;

  const targetDirId = (
    params.staffDirId || getStaffDirectoryDocId(cleanNik)
  ).trim();
  const device = (params.deviceLabel || 'Web / Mobile App').slice(0, 160);
  const lastLogin = (
    params.lastLoginLabel || new Date().toLocaleString('id-ID')
  ).slice(0, 120);

  // If cloud branch isn't initialized yet, initialize atomically right now
  const regStatus = await checkBranchRegistrationStatusInCloud();
  if (!regStatus.offlineFallback && !regStatus.initialized) {
    const safeCode = normalizeAccessCode(params.accessCode || DEFAULT_ACCESS_CODE);
    await registerNewBranchOwnerInCloud({
      uid: cleanUid,
      email: cleanEmail,
      nik: cleanNik,
      name: cleanName,
      accessCode: safeCode.length >= 3 ? safeCode : DEFAULT_ACCESS_CODE,
      deviceLabel: device,
      lastLoginLabel: lastLogin,
    });
    return;
  }

  // If bootstrap admin and owner email matches bootstrap, keep using reclaim helper for full index healing
  if (cleanEmail === BOOTSTRAP_ADMIN_EMAIL.toLowerCase()) {
    try {
      await reclaimBootstrapOwnerEmailInCloud({
        uid: cleanUid,
        email: cleanEmail,
        nik: cleanNik,
        name: cleanName,
        accessCode: params.accessCode,
        staffDirId: targetDirId,
      });
    } catch (err) {
      console.warn('Lewati reclaim bootstrap saat bind sesi manajer:', err);
    }
    return;
  }

  // For any newly registered or transferred Manajer Cabang:
  // Bind staffDirectory -> approvedMembers/{uid} -> googleEmailIndex atomically so Firestore isBranchManager() activates immediately.
  try {
    const [dirSnap, memberSnap] = await Promise.all([
      getDocFreshOrCache(doc(db, 'staffDirectory', targetDirId)).catch(() => null),
      getDocFreshOrCache(doc(db, 'approvedMembers', cleanUid)).catch(() => null),
    ]);

    if (dirSnap?.exists()) {
      const dirEntry = dirSnap.data() as CloudStaffDirectoryDoc;
      await registerStaffWithDirectoryInCloud({
        uid: cleanUid,
        email: cleanEmail,
        dirEntry,
        lastLoginLabel: lastLogin,
        deviceLabel: device,
      });
    } else if (memberSnap?.exists()) {
      await updateDoc(doc(db, 'approvedMembers', cleanUid), {
        lastLogin,
        device,
        savedSession: true,
        updatedAt: serverTimestamp(),
      });
    }

    await verifyAndBindGoogleEmailInCloud({
      uid: cleanUid,
      email: cleanEmail,
      nik: cleanNik,
      staffDirId: targetDirId,
      isOwner: true,
    });

    // Ensure branchAccess/secret.ownerEmail & branchConfig/main.ownerEmail stay aligned with the verified manager email
    try {
      const secretSnap = await getDocFreshOrCache(
        doc(db, 'branchAccess', 'secret')
      ).catch(() => null);
      if (
        secretSnap?.exists() &&
        String(secretSnap.data()?.ownerEmail || '').trim().toLowerCase() !==
          cleanEmail
      ) {
        const expectedHash = await getOwnerEmailHash(cleanEmail);
        if (
          String(secretSnap.data()?.ownerEmailHash || '').trim() === expectedHash
        ) {
          await updateDoc(doc(db, 'branchAccess', 'secret'), {
            ownerEmail: cleanEmail,
            updatedByUid: cleanUid,
            updatedAt: serverTimestamp(),
          });
        }
      }
    } catch {
      // ignore if secret update not permitted yet
    }
  } catch (err) {
    console.warn('Lewati sinkronisasi bind sesi manajer ke cloud:', err);
  }
}

export async function registerStaffWithDirectoryInCloud(params: {
  uid: string;
  email: string;
  dirEntry: CloudStaffDirectoryDoc;
  lastLoginLabel: string;
  deviceLabel: string;
}): Promise<void> {
  const path = `staffDirectory/${params.dirEntry.id}`;
  const cleanEmail = params.email.trim().toLowerCase().slice(0, 200);
  const dirRef = doc(db, 'staffDirectory', params.dirEntry.id);
  const memberRef = doc(db, 'approvedMembers', params.uid);

  try {
    let memberExists = false;
    try {
      const existingMemberSnap = await getDocFreshOrCache(memberRef);
      memberExists = existingMemberSnap.exists();
    } catch {
      memberExists = false;
    }

    const batch = writeBatch(db);
    const alreadyBoundToSelf =
      params.dirEntry.email.trim().toLowerCase() === cleanEmail.toLowerCase() &&
      params.dirEntry.boundUid === params.uid;
    if (!alreadyBoundToSelf) {
      batch.update(dirRef, {
        email: cleanEmail,
        boundUid: params.uid,
        updatedAt: serverTimestamp(),
      });
    }
    const baseMemberFields = {
      uid: params.uid,
      email: cleanEmail,
      name: params.dirEntry.name.slice(0, 120),
      nik: params.dirEntry.nik.slice(0, 64),
      position: (params.dirEntry.position || 'STAF LAPANG').slice(0, 64),
      accessMode: params.dirEntry.accessMode || 'SELECTED',
      assignedStaff:
        params.dirEntry.accessMode === 'FULL'
          ? 'ALL'
          : (params.dirEntry.assignedStaff || params.dirEntry.name).slice(0, 120),
      savedSession: params.dirEntry.savedSession !== false,
      device: params.deviceLabel.slice(0, 160),
      lastLogin: params.lastLoginLabel.slice(0, 120),
      passwordResetAt: '-',
      active: true,
      directoryId: params.dirEntry.id,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      updatedAt: serverTimestamp(),
    };
    if (memberExists) {
      batch.update(memberRef, baseMemberFields);
    } else {
      batch.set(memberRef, {
        ...baseMemberFields,
        createdAt: serverTimestamp(),
      });
    }
    await batch.commit();
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function checkGoogleEmailIndexInCloud(
  email: string
): Promise<CloudGoogleEmailIndexDoc | null> {
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!cleanEmail) return null;
  try {
    const emailHash = await getGoogleEmailIndexId(cleanEmail);
    const snap = await getDocFreshOrCache(doc(db, 'googleEmailIndex', emailHash));
    if (!snap.exists()) return null;
    const data = snap.data() as CloudGoogleEmailIndexDoc;
    return data.active === false ? null : data;
  } catch {
    return null;
  }
}

export interface RebuildLoginIndexesResult {
  ownerEmail: string;
  ownerNik: string;
  ownerName: string;
  accessCode: string;
  accessCodeIndexCount: number;
  staffLoginIndexCount: number;
  googleEmailIndexCount: number;
  directoryCount: number;
}

export async function rebuildLoginIndexesInCloud(params: {
  uid: string;
  ownerNikFallback: string;
  ownerNameFallback: string;
  ownerEmailFallback?: string;
  accessCodeFallback: string;
  localStaffList?: Array<{
    nik: string;
    name: string;
    position?: string;
    accessMode?: 'FULL' | 'SELECTED';
    assignedStaff?: string;
    savedSession?: boolean;
    isOwner?: boolean;
    email?: string;
  }>;
}): Promise<RebuildLoginIndexesResult> {
  const canonicalOwnerEmail = (
    params.ownerEmailFallback ||
    auth.currentUser?.email ||
    BOOTSTRAP_ADMIN_EMAIL
  )
    .trim()
    .toLowerCase();
  const canonicalOwnerEmailHash = await getOwnerEmailHash(canonicalOwnerEmail);

  // 1. Read branchConfig/main, branchAccess/secret, and branchAccess/status without deleting anything
  const [configRes, secretRes, statusRes] = await Promise.allSettled([
    getDocFreshOrCache(doc(db, 'branchConfig', 'main')),
    getDocFreshOrCache(doc(db, 'branchAccess', 'secret')),
    getDocFreshOrCache(doc(db, 'branchAccess', 'status')),
  ]);

  let cfgOwnerName = '';
  let cfgOwnerNik = '';
  if (configRes.status === 'fulfilled' && configRes.value?.exists()) {
    const cfgData = configRes.value.data();
    cfgOwnerName = String(cfgData?.name || '').trim().toUpperCase();
    const rawIdTitle = String(cfgData?.idTitle || '').trim();
    if (rawIdTitle.includes('·')) {
      const nikPart = rawIdTitle.split('·')[0].trim();
      if (nikPart && !nikPart.toUpperCase().includes('MANAGER')) {
        cfgOwnerNik = nikPart;
      }
    }
  }

  let secretAccessCode = '';
  if (secretRes.status === 'fulfilled' && secretRes.value?.exists()) {
    secretAccessCode = normalizeAccessCode(
      String(secretRes.value.data()?.accessCode || '')
    );
  }
  const fallbackAccessCode = normalizeAccessCode(params.accessCodeFallback);
  const resolvedAccessCode =
    secretAccessCode.length >= 3
      ? secretAccessCode
      : fallbackAccessCode.length >= 3
      ? fallbackAccessCode
      : DEFAULT_ACCESS_CODE;
  const activeCodeHash = await getAccessCodeIndexId(resolvedAccessCode);

  // 2. Ensure branchAccess/secret, branchAccess/status, and accessCodeIndex/{activeCodeHash}
  //    have the unified ownerEmailHash and active access code (additive, no deletes).
  try {
    const batch = writeBatch(db);
    batch.set(doc(db, 'branchAccess', 'secret'), {
      id: 'secret',
      accessCode: resolvedAccessCode.slice(0, 32),
      codeHash: activeCodeHash,
      ownerEmailHash: canonicalOwnerEmailHash,
      updatedByUid: params.uid,
      updatedAt: serverTimestamp(),
    });
    batch.set(doc(db, 'branchAccess', 'status'), {
      id: 'status',
      initialized: true,
      ownerEmailHash: canonicalOwnerEmailHash,
      updatedByUid: params.uid,
      updatedAt: serverTimestamp(),
    });
    batch.set(doc(db, 'accessCodeIndex', activeCodeHash), {
      id: activeCodeHash,
      active: true,
      updatedByUid: params.uid,
      updatedAt: serverTimestamp(),
    });
    await batch.commit();
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, 'branchAccess/secret');
  }

  let accessCodeIndexCount = 1;
  if (secretRes.status === 'fulfilled' && secretRes.value?.exists()) {
    const prevSecretCodeHash = String(secretRes.value.data()?.codeHash || '').trim();
    if (
      prevSecretCodeHash &&
      prevSecretCodeHash !== activeCodeHash &&
      /^[a-f0-9]+$/.test(prevSecretCodeHash)
    ) {
      // Preserve existing document if it belonged to a valid hash; ensure active codeIndex is present
      accessCodeIndexCount = 1;
    }
  }

  // 3. Collect all staffDirectory documents (all docs + explicit NIK lookups + approvedMembers enrichment)
  const dirMap = new Map<string, CloudStaffDirectoryDoc>();
  try {
    const allDirSnap = await getDocs(collection(db, 'staffDirectory'));
    allDirSnap.docs.forEach((d) => {
      const data = d.data() as CloudStaffDirectoryDoc;
      if (data?.nik) {
        dirMap.set(d.id, { ...data, id: data.id || d.id });
      }
    });
  } catch {
    try {
      const scopedDirSnap = await getDocs(
        query(
          collection(db, 'staffDirectory'),
          where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
        )
      );
      scopedDirSnap.docs.forEach((d) => {
        const data = d.data() as CloudStaffDirectoryDoc;
        if (data?.nik) {
          dirMap.set(d.id, { ...data, id: data.id || d.id });
        }
      });
    } catch (err) {
      console.warn('Gagal membaca koleksi staffDirectory:', err);
    }
  }

  const candidateNiks = new Set<string>();
  if (cfgOwnerNik) candidateNiks.add(cfgOwnerNik);
  if (params.ownerNikFallback.trim()) candidateNiks.add(params.ownerNikFallback.trim());
  (params.localStaffList || []).forEach((st) => {
    if (st.nik?.trim()) candidateNiks.add(st.nik.trim());
  });

  await Promise.allSettled(
    Array.from(candidateNiks).map(async (nikCandidate) => {
      const docId = getStaffDirectoryDocId(nikCandidate);
      if (dirMap.has(docId)) return;
      const snap = await getDocFreshOrCache(doc(db, 'staffDirectory', docId));
      if (snap.exists()) {
        const data = snap.data() as CloudStaffDirectoryDoc;
        if (data?.nik) {
          dirMap.set(snap.id, { ...data, id: data.id || snap.id });
        }
      }
    })
  );

  const approvedByNik = new Map<string, CloudApprovedMemberDoc>();
  try {
    const membersSnap = await getDocs(
      query(
        collection(db, 'approvedMembers'),
        where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
      )
    );
    membersSnap.docs.forEach((d) => {
      const m = d.data() as CloudApprovedMemberDoc;
      const norm = normalizeNikText(m.nik);
      if (norm && m.active !== false) {
        approvedByNik.set(norm, m);
      }
    });
  } catch {
    // ignore approvedMembers enrichment failure
  }

  // 4. Identify or reconstruct the canonical Owner entry in staffDirectory
  const existingOwnerCandidates = Array.from(dirMap.values()).filter((d) => d.isOwner);
  const preferredOwnerNikNorm = normalizeNikText(
    cfgOwnerNik || params.ownerNikFallback
  );
  const existingOwnerDir =
    existingOwnerCandidates.find(
      (d) => normalizeNikText(d.nik) === preferredOwnerNikNorm
    ) ||
    existingOwnerCandidates[0] ||
    Array.from(dirMap.values()).find(
      (d) => normalizeNikText(d.nik) === preferredOwnerNikNorm
    );

  const resolvedOwnerNik = (
    existingOwnerDir?.nik ||
    cfgOwnerNik ||
    params.ownerNikFallback ||
    '002446/2016'
  ).trim();
  const resolvedOwnerName = (
    existingOwnerDir?.name ||
    cfgOwnerName ||
    params.ownerNameFallback ||
    'INDRA RAMADHAN'
  )
    .trim()
    .toUpperCase();
  const ownerDirId = getStaffDirectoryDocId(resolvedOwnerNik);
  const ownerDirRef = doc(db, 'staffDirectory', ownerDirId);

  try {
    const ownerDirSnap = await getDocFreshOrCache(ownerDirRef);
    const prevOwner = ownerDirSnap.exists()
      ? (ownerDirSnap.data() as Partial<CloudStaffDirectoryDoc>)
      : null;
    const ownerPayload = {
      id: ownerDirId,
      nik: resolvedOwnerNik.slice(0, 64),
      normalizedNik: normalizeNikText(resolvedOwnerNik).slice(0, 64),
      name: resolvedOwnerName.slice(0, 120),
      normalizedName: normalizeIdentityText(resolvedOwnerName).slice(0, 120),
      position: 'MANAGER CABANG',
      accessMode: 'FULL' as const,
      assignedStaff: 'ALL',
      savedSession: prevOwner?.savedSession ?? true,
      email: canonicalOwnerEmail.slice(0, 200),
      boundUid: params.uid.slice(0, 128),
      isOwner: true,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      updatedAt: serverTimestamp(),
    };
    if (ownerDirSnap.exists()) {
      await updateDoc(ownerDirRef, ownerPayload);
    } else {
      await setDoc(ownerDirRef, {
        ...ownerPayload,
        createdAt: serverTimestamp(),
      });
    }
    dirMap.set(ownerDirId, {
      ...ownerPayload,
      id: ownerDirId,
      createdAt: undefined,
      updatedAt: undefined,
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, `staffDirectory/${ownerDirId}`);
  }

  // Add any local non-owner staff missing from staffDirectory (never deleting existing entries)
  for (const st of params.localStaffList || []) {
    const cleanNik = String(st.nik || '').trim();
    const cleanName = String(st.name || '').trim().toUpperCase();
    if (!cleanNik || !cleanName) continue;
    const stDirId = getStaffDirectoryDocId(cleanNik);
    if (stDirId === ownerDirId || st.isOwner || dirMap.has(stDirId)) continue;
    const stPos = (st.position || 'STAF LAPANG').slice(0, 64);
    const stAccessMode: 'FULL' | 'SELECTED' =
      isMsaOrFsaPosition(stPos) ||
      isAsmenPosition(stPos) ||
      isTamuPosition(stPos)
        ? 'FULL'
        : ((st.accessMode || 'SELECTED') as 'FULL' | 'SELECTED');
    const stPayload = {
      id: stDirId,
      nik: cleanNik.slice(0, 64),
      normalizedNik: normalizeNikText(cleanNik).slice(0, 64),
      name: cleanName.slice(0, 120),
      normalizedName: normalizeIdentityText(cleanName).slice(0, 120),
      position: stPos,
      accessMode: stAccessMode,
      assignedStaff:
        stAccessMode === 'FULL'
          ? 'ALL'
          : (st.assignedStaff || cleanName).slice(0, 120),
      savedSession: st.savedSession !== false,
      email:
        st.email && st.email.trim().toLowerCase() !== canonicalOwnerEmail
          ? st.email.trim().toLowerCase().slice(0, 200)
          : '',
      boundUid: '',
      isOwner: false,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    };
    try {
      await setDoc(doc(db, 'staffDirectory', stDirId), stPayload);
      dirMap.set(stDirId, {
        ...stPayload,
        createdAt: undefined,
        updatedAt: undefined,
      });
    } catch (err) {
      console.warn(`Lewati penambahan staffDirectory lokal ${cleanNik}:`, err);
    }
  }

  // 5. Rebuild staffLoginIndex and googleEmailIndex for every entry in staffDirectory
  let staffLoginIndexCount = 0;
  let googleEmailIndexCount = 0;
  const indexedEmails = new Set<string>();

  for (const dir of dirMap.values()) {
    const cleanNik = String(dir.nik || '').trim();
    const cleanName = String(dir.name || '').trim().toUpperCase();
    if (!cleanNik || !cleanName) continue;

    const isOwnerEntry = dir.id === ownerDirId || Boolean(dir.isOwner);
    const normNik = normalizeNikText(cleanNik);
    const normName = normalizeIdentityText(cleanName);
    const approvedMatch = !isOwnerEntry ? approvedByNik.get(normNik) : undefined;

    let resolvedEmail = isOwnerEntry
      ? canonicalOwnerEmail
      : String(dir.email || '').trim().toLowerCase();
    let resolvedBoundUid = isOwnerEntry
      ? params.uid.slice(0, 128)
      : String(dir.boundUid || '').trim();

    if (
      !isOwnerEntry &&
      !resolvedEmail &&
      approvedMatch?.email &&
      approvedMatch.email.trim().toLowerCase() !== canonicalOwnerEmail
    ) {
      resolvedEmail = approvedMatch.email.trim().toLowerCase();
    }
    if (!isOwnerEntry && !resolvedBoundUid && approvedMatch?.uid) {
      resolvedBoundUid = approvedMatch.uid.trim();
    }

    const needsDirSync =
      dir.adminEmail !== BOOTSTRAP_ADMIN_EMAIL ||
      dir.normalizedNik !== normNik ||
      dir.normalizedName !== normName ||
      (isOwnerEntry && dir.email !== canonicalOwnerEmail) ||
      (!isOwnerEntry && resolvedEmail !== String(dir.email || '').trim().toLowerCase()) ||
      (!isOwnerEntry && resolvedBoundUid !== String(dir.boundUid || '').trim());

    if (needsDirSync && dir.id !== ownerDirId) {
      try {
        await updateDoc(doc(db, 'staffDirectory', dir.id), {
          normalizedNik: normNik.slice(0, 64),
          normalizedName: normName.slice(0, 120),
          email: resolvedEmail.slice(0, 200),
          boundUid: resolvedBoundUid.slice(0, 128),
          adminEmail: BOOTSTRAP_ADMIN_EMAIL,
          updatedAt: serverTimestamp(),
        });
      } catch (err) {
        console.warn(`Gagal menyelaraskan staffDirectory/${dir.id}:`, err);
      }
    }

    // Rebuild staffLoginIndex/{loginHash}
    const loginHash = await getStaffLoginIndexId(cleanNik, cleanName);
    const resolvedPos = isOwnerEntry
      ? 'MANAGER CABANG'
      : (dir.position || 'STAF LAPANG').slice(0, 64);
    const resolvedAccess =
      isOwnerEntry ||
      isMsaOrFsaPosition(resolvedPos) ||
      isAsmenPosition(resolvedPos) ||
      isTamuPosition(resolvedPos)
        ? 'FULL'
        : dir.accessMode || 'SELECTED';

    try {
      await setDoc(doc(db, 'staffLoginIndex', loginHash), {
        id: loginHash,
        staffDirId: dir.id,
        position: resolvedPos,
        accessMode: resolvedAccess,
        savedSession: dir.savedSession !== false,
        isOwner: isOwnerEntry,
        ownerEmailHash: canonicalOwnerEmailHash,
        active: true,
        adminEmail: BOOTSTRAP_ADMIN_EMAIL,
        updatedAt: serverTimestamp(),
      });
      staffLoginIndexCount += 1;
    } catch (error) {
      handleFirestoreError(
        error,
        OperationType.WRITE,
        `staffLoginIndex/${loginHash}`
      );
    }

    // Rebuild googleEmailIndex/{emailHash} for non-owner staff with bound email
    if (!isOwnerEntry && resolvedEmail && resolvedEmail !== canonicalOwnerEmail) {
      const emailHash = await getGoogleEmailIndexId(resolvedEmail);
      const idxRef = doc(db, 'googleEmailIndex', emailHash);
      try {
        const existingIdxSnap = await getDocFreshOrCache(idxRef);
        const existingBoundUid = existingIdxSnap.exists()
          ? String(existingIdxSnap.data()?.boundUid || '').trim()
          : '';
        const safeBoundUid = (
          resolvedBoundUid ||
          existingBoundUid ||
          `dir_${dir.id}`
        )
          .replace(/[^a-zA-Z0-9_-]/g, '_')
          .slice(0, 128);

        if (existingIdxSnap.exists()) {
          await updateDoc(idxRef, {
            staffDirId: dir.id,
            boundUid: safeBoundUid,
            isOwner: false,
            active: true,
            adminEmail: BOOTSTRAP_ADMIN_EMAIL,
            updatedAt: serverTimestamp(),
          });
        } else {
          await setDoc(idxRef, {
            id: emailHash,
            staffDirId: dir.id,
            boundUid: safeBoundUid,
            isOwner: false,
            active: true,
            adminEmail: BOOTSTRAP_ADMIN_EMAIL,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
        }
        indexedEmails.add(resolvedEmail);
        googleEmailIndexCount += 1;
      } catch (error) {
        handleFirestoreError(
          error,
          OperationType.WRITE,
          `googleEmailIndex/${emailHash}`
        );
      }
    }
  }

  // 6. Guarantee googleEmailIndex for the canonical owner email points to ownerDirId
  if (!indexedEmails.has(canonicalOwnerEmail)) {
    const ownerEmailHashId = await getGoogleEmailIndexId(canonicalOwnerEmail);
    const ownerIdxRef = doc(db, 'googleEmailIndex', ownerEmailHashId);
    try {
      const existingOwnerIdxSnap = await getDocFreshOrCache(ownerIdxRef);
      if (existingOwnerIdxSnap.exists()) {
        await updateDoc(ownerIdxRef, {
          staffDirId: ownerDirId,
          boundUid: params.uid.slice(0, 128),
          isOwner: true,
          active: true,
          adminEmail: BOOTSTRAP_ADMIN_EMAIL,
          updatedAt: serverTimestamp(),
        });
      } else {
        await setDoc(ownerIdxRef, {
          id: ownerEmailHashId,
          staffDirId: ownerDirId,
          boundUid: params.uid.slice(0, 128),
          isOwner: true,
          active: true,
          adminEmail: BOOTSTRAP_ADMIN_EMAIL,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
      googleEmailIndexCount += 1;
    } catch (error) {
      handleFirestoreError(
        error,
        OperationType.WRITE,
        `googleEmailIndex/${ownerEmailHashId}`
      );
    }
  }

  return {
    ownerEmail: canonicalOwnerEmail,
    ownerNik: resolvedOwnerNik,
    ownerName: resolvedOwnerName,
    accessCode: resolvedAccessCode,
    accessCodeIndexCount,
    staffLoginIndexCount,
    googleEmailIndexCount,
    directoryCount: dirMap.size,
  };
}

export async function clearOperationalReportDataInCloud(params: {
  uid: string;
  logDocIds?: string[];
  memberUidsToRemove?: string[];
}): Promise<void> {
  const tasks: Promise<unknown>[] = [];
  const ownerEmailLower = BOOTSTRAP_ADMIN_EMAIL.toLowerCase();

  // 1. Delete all 7 branchSheets documents
  Object.values(SHEET_DOC_ID_MAP).forEach((docId) => {
    tasks.push(
      deleteDoc(doc(db, 'branchSheets', docId)).catch((err) => {
        console.warn(`Gagal menghapus branchSheets/${docId}:`, err);
      })
    );
  });

  // 2. Reset admState/checklist
  tasks.push(
    setDoc(doc(db, 'admState', 'checklist'), {
      items: {},
      updatedByUid: params.uid,
      updatedAt: serverTimestamp(),
    }).catch((err) => {
      handleFirestoreError(err, OperationType.WRITE, 'admState/checklist');
    })
  );

  // 3. Delete all completionLogs documents (adminEmail + explicit IDs)
  const logIds = new Set<string>((params.logDocIds || []).filter(Boolean));
  try {
    const logsSnap = await getDocs(
      query(
        collection(db, 'completionLogs'),
        where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
      )
    );
    logsSnap.forEach((d) => logIds.add(d.id));
  } catch (err) {
    console.warn('Gagal membaca completionLogs untuk pembersihan:', err);
  }
  logIds.forEach((id) => {
    tasks.push(
      deleteDoc(doc(db, 'completionLogs', id)).catch((err) => {
        console.warn(`Gagal menghapus completionLogs/${id}:`, err);
      })
    );
  });

  // 4. Delete non-owner & non-current-user approvedMembers (never touch staffTargets, staffDirectory, login indexes, or branchAccess)
  const memberUids = new Set<string>(
    (params.memberUidsToRemove || []).filter(
      (id) => Boolean(id) && id !== params.uid
    )
  );
  try {
    const membersSnap = await getDocs(
      query(
        collection(db, 'approvedMembers'),
        where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
      )
    );
    membersSnap.forEach((d) => {
      const data = d.data() as Partial<CloudApprovedMemberDoc>;
      const emailLower = String(data.email || '').trim().toLowerCase();
      if (d.id !== params.uid && emailLower !== ownerEmailLower) {
        memberUids.add(d.id);
      }
    });
  } catch (err) {
    console.warn('Gagal membaca approvedMembers untuk pembersihan:', err);
  }
  memberUids.forEach((memberUid) => {
    tasks.push(
      deleteDoc(doc(db, 'approvedMembers', memberUid)).catch((err) => {
        console.warn(`Gagal menghapus approvedMembers/${memberUid}:`, err);
      })
    );
  });

  await Promise.allSettled(tasks);
}

export function getManagerAssignedTargetDocId(nik: string): string {
  const normalized = normalizeNikText(nik);
  const slug = normalized
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 64);
  let hash = 0;
  for (let i = 0; i < normalized.length; i++) {
    hash = (hash * 31 + normalized.charCodeAt(i)) >>> 0;
  }
  return `tgt_nik_${slug || 'nik'}_${hash.toString(36)}`.slice(0, 120);
}

export async function saveManagerAssignedTargetInCloud(params: {
  uid: string;
  staffName: string;
  staffNik: string;
  netAnggota: number;
  monitoring: number;
  jumlahTpk: number;
  nominalTpk: number;
  pu: number;
  outstandingPar: number;
  assignedBy: string;
  assignedRole: 'MANAJER' | 'ASMEN';
  updatedAtLabel: string;
}): Promise<ManagerAssignedTarget> {
  const cleanNik = String(params.staffNik || '').trim().slice(0, 64);
  const normalizedNik = normalizeNikText(cleanNik).slice(0, 64);
  const cleanName = String(params.staffName || '').trim().toUpperCase().slice(0, 120);
  if (!cleanNik || !normalizedNik || !cleanName) {
    throw new Error('NIK dan Nama Staf tujuan wajib valid.');
  }

  const docId = getManagerAssignedTargetDocId(cleanNik);
  const path = `managerAssignedTargets/${docId}`;

  const clampInt = (n: number) =>
    Math.min(100000000, Math.max(0, Math.round(Number.isFinite(n) ? n : 0)));
  const clampNum = (n: number) =>
    Math.min(1000000000000, Math.max(0, Math.round(Number.isFinite(n) ? n : 0)));
  const clampNegativePar = (n: number) => {
    const rounded = Math.round(Number.isFinite(n) ? n : 0);
    if (rounded === 0) return 0;
    return Math.max(-1000000000000, -Math.abs(rounded));
  };

  const netAnggota = clampInt(params.netAnggota);
  const monitoring = clampInt(params.monitoring);
  const jumlahTpk = clampInt(params.jumlahTpk);
  const nominalTpk = clampNum(params.nominalTpk);
  const pu = clampInt(params.pu);
  const outstandingPar = clampNegativePar(params.outstandingPar);
  const assignedBy = String(params.assignedBy || 'MANAJER').trim().slice(0, 120) || 'MANAJER';
  const assignedRole: 'MANAJER' | 'ASMEN' =
    params.assignedRole === 'ASMEN' ? 'ASMEN' : 'MANAJER';
  const updatedAtLabel = String(params.updatedAtLabel || '').trim().slice(0, 64);

  try {
    await setDoc(doc(db, 'managerAssignedTargets', docId), {
      id: docId,
      staffName: cleanName,
      staffNik: cleanNik,
      normalizedNik,
      netAnggota,
      monitoring,
      jumlahTpk,
      nominalTpk,
      pu,
      outstandingPar,
      assignedBy,
      assignedRole,
      assignedByUid: params.uid,
      updatedAtLabel,
      adminEmail: BOOTSTRAP_ADMIN_EMAIL,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }

  return {
    id: docId,
    staffName: cleanName,
    staffNik: cleanNik,
    normalizedNik,
    netAnggota,
    monitoring,
    jumlahTpk,
    nominalTpk,
    pu,
    outstandingPar,
    assignedBy,
    assignedRole,
    assignedByUid: params.uid,
    updatedAtLabel,
  };
}

export async function deleteManagerAssignedTargetInCloud(
  targetId: string
): Promise<void> {
  const cleanId = String(targetId || '').trim();
  if (!cleanId) return;
  const path = `managerAssignedTargets/${cleanId}`;
  try {
    await deleteDoc(doc(db, 'managerAssignedTargets', cleanId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

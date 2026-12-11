import {
  onAuthStateChanged,
  onIdTokenChanged,
  signInWithPopup,
  signOut,
  type User,
} from 'firebase/auth';
import {
  collection,
  doc,
  getDoc,
  limit,
  onSnapshot,
  query,
  serverTimestamp,
  Timestamp,
  updateDoc,
  where,
} from 'firebase/firestore';
import { ArrowLeft, Eye, RefreshCw } from 'lucide-react';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { AdmView } from './components/AdmView';
import { AnalisaView } from './components/AnalisaView';
import { AuthView, type AccessLoginPayload } from './components/AuthView';
import { CalculatorView } from './components/CalculatorView';
import { FloatingNotificationBar } from './components/FloatingNotificationBar';
import { HomeView } from './components/HomeView';
import { LainLainView } from './components/LainLainView';
import { ParView } from './components/ParView';
import { PencairanView } from './components/PencairanView';
import { ProgresView } from './components/ProgresView';
import {
  AppUpdateBanner,
  OfflineIndicator,
} from './components/PWAInstallButton';
import { SettingsModal } from './components/SettingsModal';
import { TopBar } from './components/TopBar';
import { usePWAOfflineStatus } from './hooks/usePWAInstall';
import {
  APP_VERSION,
  DEFAULT_ACCESS_CODE,
  DEFAULT_BRANCH_NOTES,
  DEFAULT_MARGIN_TABLES,
  DEFAULT_NOTIFICATION_SETTINGS,
  DEFAULT_OWNER,
  DEFAULT_PROFILE,
  DEFAULT_STAFF_LIST,
  EMPTY_SHEETS,
} from './constants/loanMargins';
import {
  auth,
  BOOTSTRAP_ADMIN_EMAIL,
  db,
  ensureFirebaseAuth,
  extractFirebaseErrorDetails,
  formatFirebaseErrorForDisplay,
  googleProvider,
  handleFirestoreError,
  OperationType,
} from './firebase';
import firebaseConfig from '../firebase-applet-config.json';
import {
  approveMemberRequestInCloud,
  clearExcelUploadMetadataInCloud,
  clearOperationalReportDataInCloud,
  deleteApprovedMemberInCloud,
  deleteCompletionLogInCloud,
  deleteGoogleEmailIndexByEmail,
  deleteManagerAssignedTargetInCloud,
  deleteStaffDirectoryInCloud,
  deleteStaffEmailClaimInCloud,
  deleteStaffTargetInCloud,
  fetchLatestAdmAndLogsFromCloud,
  fetchMonitoringCompletedRegistryFromCloud,
  fetchStaffDirectoryByNikInCloud,
  findStaffDirectoryByEmailInCloud,
  flushAdmSyncQueue,
  getManagerAssignedTargetDocId,
  getPendingAdmEntriesMap,
  getPendingAdmSyncCount,
  getStaffDirectoryDocId,
  getStaffMissionDocId,
  hasGoogleEmailIndexForStaffInCloud,
  hasPendingCustomObrolanScriptsSync,
  hideStaffTargetFromStaffInCloud,
  markCompletionLogReadInCloud,
  rebuildLoginIndexesInCloud,
  registerStaffWithDirectoryInCloud,
  rejectAccessRequestInCloud,
  removeMonitoringCompletedKeyFromCloud,
  replaceMonitoringCompletedRegistryInCloud,
  resetStaffEmailBindingInCloud,
  saveAccessCodeToCloud,
  saveAdmChecklistToCloud,
  type RebuildLoginIndexesResult,
  saveBranchConfigToCloud,
  saveBranchSheetsToCloud,
  saveManagerAssignedTargetInCloud,
  saveMonitoringCompletedUpsertsToCloud,
  saveStaffMissionBoardToCloud,
  sanitizeCustomObrolanScripts,
  sanitizeStaffAccessOverrides,
  SHEET_DOC_ID_MAP,
  submitStaffTargetInCloud,
  syncAdmCompletionAndNotifWithRetry,
  syncCustomObrolanScriptsWithRetry,
  updateApprovedMemberInCloud,
  updateStaffDirectoryEmailByAdmin,
  updateStaffMissionCompletionInCloud,
  uploadAdmDraftBatchToCloud,
  upsertStaffDirectoryInCloud,
  type CloudAccessRequestDoc,
  type CloudApprovedMemberDoc,
  type CloudStaffDirectoryDoc,
  type CloudStaffEmailClaimDoc,
} from './services/branchSync';
import type {
  AdmChecklistMap,
  AdmLocalDraftMap,
  AdminNotification,
  BulananColumnsConfig,
  CustomObrolanScriptsMap,
  EligibleTargetStaffOption,
  ExcelDataState,
  ExcelSheetsMap,
  FloatingNotificationItem,
  GenericSheetRow,
  LainLainRangeConfig,
  ManagerAssignedTarget,
  MarginTables,
  MonitoringColumnsConfig,
  MonitoringCompletedMap,
  NotificationSettings,
  OwnerConfig,
  ParColumnsConfig,
  ParEstimationEntry,
  ParThresholdsConfig,
  PencairanColumnsConfig,
  RegisteredAccount,
  RekapRow,
  RekapSheetConfig,
  SettingsSection,
  StaffAccessOverridesMap,
  StaffMember,
  StaffMissionBoard,
  StaffMissionItem,
  StaffTargetReport,
  TableCustomizationEntry,
  TableCustomizationsMap,
  ToastMessage,
  UserProfile,
  ViewId,
} from './types/branch';
import {
  TableCustomizationContext,
  type TableCustomizationBranchOverrides,
} from './contexts/TableCustomizationContext';
import { normalizeAccessCode, normalizeNikText } from './utils/authCrypto';
import {
  detectWorkweekForDate,
  formatIndonesianFullDate,
  formatMonthKey,
  formatWeekSlotLabel,
  getEffectiveWeekSlot,
  getWorkweeksForMonth,
  parseIsoDateToLocalDate,
  parseValidWeekSlot,
} from './utils/targetWeekCalendar';
import {
  applyMonitoringAutoCarryover,
  buildForceSyncMonitoringToExcel,
  buildMonitoringCarryoverKey,
  buildStableAdmChecklistKey,
  createGlobalStaffSessionFilter,
  type MonitoringSyncResetMode,
  DEFAULT_LAIN_LAIN_RANGE,
  DEFAULT_MONITORING_COLUMNS,
  DEFAULT_PAR_COLUMNS,
  DEFAULT_PAR_THRESHOLDS,
  DEFAULT_PENCAIRAN_COLUMNS,
  DEFAULT_REKAP_SHEET_CONFIG,
  formatThresholdPctValue,
  getMonitoringAdminNoteExcel,
  getMonitoringRowFields,
  getSheetRowsCaseInsensitive,
  getStaffAccessFilter,
  isAsmenPosition,
  isAsmenProfile,
  isManagerOrAdminProfile,
  isManagerTitlePosition,
  isMsaOrFsaPosition,
  isMsaOrFsaProfile,
  isSummaryRow,
  isTamuPosition,
  isTamuProfile,
  matchesStaffFilter,
  normalizeRekapSheetRows,
  parseWorkbookArrayBuffer,
  sanitizeLainLainRange,
  sanitizeMonitoringColumns,
  sanitizeParColumns,
  sanitizeParThresholds,
  sanitizePencairanColumns,
  sanitizeRekapSheetConfig,
  sanitizeTableCustomizationEntry,
  sanitizeTableCustomizations,
} from './utils/excelParser';
import { formatNowShort, formatUploadDateTime } from './utils/formatters';
import {
  clearBackgroundSyncConfig,
  registerBackgroundReportSync,
  saveBackgroundSyncConfig,
  triggerServiceWorkerReportCheck,
} from './utils/backgroundSync';
import {
  getNotificationSoundLabel,
  normalizeNotificationSound,
  playNotificationSound,
  showSystemDeviceNotification,
} from './utils/notificationSound';
import { getDailyMonitoringAndAdmAlert } from './utils/staffReminders';

const APP_STORAGE_KEY = 'my_branch_app_state_v1';
const SESSION_STORAGE_KEY = 'my_branch_saved_session_v1';
const TAB_SESSION_STORAGE_KEY = 'my_branch_active_tab_session_v1';
const LOGGED_OUT_STORAGE_KEY = 'my_branch_logged_out_v1';
const NOTIF_CHANNEL_NAME = 'my_branch_notif_prefs_v1';
const STAFF_MISSIONS_STORAGE_KEY = 'my_branch_staff_missions_v1';
const STAFF_TARGETS_STORAGE_KEY = 'mybranch_staff_targets_v1';
const MANAGER_ASSIGNED_TARGETS_STORAGE_KEY =
  'mybranch_manager_assigned_targets_v1';
const LAST_SHARE_REV_STORAGE_KEY = 'my_branch_last_share_rev_v1';
const UNSHARED_EXCEL_DRAFT_STORAGE_KEY = 'my_branch_unshared_excel_draft_v1';
const SEEN_MON_RETURNS_STORAGE_KEY = 'my_branch_seen_mon_returns_v1';
const PREVIEW_RETURN_PROFILE_STORAGE_KEY =
  'my_branch_preview_return_profile_v1';

interface PublishedExcelMetaSnapshot {
  fileName: string;
  uploadedAt: string;
  shareRevision: number;
  sharedAtLabel: string;
  sharedByName: string;
  lastUpdate: string;
}

const EMPTY_PUBLISHED_EXCEL_META: PublishedExcelMetaSnapshot = {
  fileName: '',
  uploadedAt: '',
  shareRevision: 0,
  sharedAtLabel: '',
  sharedByName: '',
  lastUpdate: '',
};

function readInitialUnsharedExcelDraft(): {
  pending: boolean;
  publishedMeta: PublishedExcelMetaSnapshot;
} {
  try {
    const raw = localStorage.getItem(UNSHARED_EXCEL_DRAFT_STORAGE_KEY);
    if (!raw) {
      return {
        pending: false,
        publishedMeta: { ...EMPTY_PUBLISHED_EXCEL_META },
      };
    }
    if (raw === '1') {
      return {
        pending: true,
        publishedMeta: { ...EMPTY_PUBLISHED_EXCEL_META },
      };
    }
    const parsed = JSON.parse(raw) as {
      pending?: boolean;
      publishedMeta?: Partial<PublishedExcelMetaSnapshot>;
    } | null;
    return {
      pending: Boolean(parsed?.pending),
      publishedMeta: {
        fileName: String(parsed?.publishedMeta?.fileName || ''),
        uploadedAt: String(parsed?.publishedMeta?.uploadedAt || ''),
        shareRevision: Number(parsed?.publishedMeta?.shareRevision || 0) || 0,
        sharedAtLabel: String(parsed?.publishedMeta?.sharedAtLabel || ''),
        sharedByName: String(parsed?.publishedMeta?.sharedByName || ''),
        lastUpdate: String(parsed?.publishedMeta?.lastUpdate || ''),
      },
    };
  } catch {
    return {
      pending: false,
      publishedMeta: { ...EMPTY_PUBLISHED_EXCEL_META },
    };
  }
}

function hasValidStoredSession(): boolean {
  try {
    if (localStorage.getItem(LOGGED_OUT_STORAGE_KEY) === '1') {
      return false;
    }
    if (sessionStorage.getItem(TAB_SESSION_STORAGE_KEY) === '1') {
      return true;
    }
    const raw = localStorage.getItem(SESSION_STORAGE_KEY);
    if (!raw) return false;
    const parsed = JSON.parse(raw) as {
      profile?: Partial<UserProfile>;
    } | null;
    if (!parsed?.profile) return false;
    if (parsed.profile.saveSession === false) return false;
    const name = String(parsed.profile.name || '').trim();
    const nik = String(parsed.profile.nik || '').trim();
    return Boolean(name && nik && nik !== '-');
  } catch {
    return false;
  }
}

function loadInitialStaffMissions(): Record<string, StaffMissionBoard> {
  try {
    const raw = localStorage.getItem(STAFF_MISSIONS_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') {
        return parsed as Record<string, StaffMissionBoard>;
      }
    }
  } catch {
    // ignore storage parse failure
  }
  return {};
}

function loadInitialStaffTargets(): StaffTargetReport[] {
  try {
    const raw = localStorage.getItem(STAFF_TARGETS_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) {
        return parsed as StaffTargetReport[];
      }
    }
    const legacyAppRaw = localStorage.getItem(APP_STORAGE_KEY);
    if (legacyAppRaw) {
      const legacyParsed = JSON.parse(legacyAppRaw);
      if (Array.isArray(legacyParsed?.staffTargets)) {
        return legacyParsed.staffTargets as StaffTargetReport[];
      }
    }
  } catch {
    // ignore storage parse failure
  }
  return [];
}

function loadInitialManagerAssignedTargets(): ManagerAssignedTarget[] {
  try {
    const raw = localStorage.getItem(MANAGER_ASSIGNED_TARGETS_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) {
        return parsed as ManagerAssignedTarget[];
      }
    }
  } catch {
    // ignore storage parse failure
  }
  return [];
}
const LEGACY_DEMO_STAFF_NIKS = new Set([
  '10101/2023',
  '10102/2023',
  '10103/2023',
  '10104/2024',
  '10105/2024',
  '10106/2024',
]);

interface PersistedState {
  profile: UserProfile;
  ownerConfig: OwnerConfig;
  branchAccessCode: string;
  marginTables: MarginTables;
  excelData: ExcelDataState;
  staffList: StaffMember[];
  registeredAccounts: RegisteredAccount[];
  branchNotes: string[];
  admChecklist: AdmChecklistMap;
  adminNotifications: AdminNotification[];
  notificationSettings: NotificationSettings;
  lainLainRange: LainLainRangeConfig;
  monitoringColumns: MonitoringColumnsConfig;
  parColumns: ParColumnsConfig;
  pencairanColumns: PencairanColumnsConfig;
  bulananConfig: RekapSheetConfig;
  tahunanConfig: RekapSheetConfig;
  parThresholds: ParThresholdsConfig;
  tableCustomizations: TableCustomizationsMap;
  customObrolanScripts: CustomObrolanScriptsMap;
  staffAccessOverrides: StaffAccessOverridesMap;
  legacySeedStaffCleaned?: boolean;
}

const CUSTOM_OBROLAN_SCRIPTS_STORAGE_KEY =
  'mybranch_custom_obrolan_scripts_v1';
const STAFF_ACCESS_OVERRIDES_STORAGE_KEY =
  'mybranch_staff_access_overrides_v1';

function buildStaffAccessOverrideKeys(nik?: string, name?: string): string[] {
  const keys: string[] = [];
  const normNik = normalizeNikText(String(nik || ''));
  if (normNik && normNik !== '-') {
    keys.push(`nik:${normNik}`);
  }
  const normName = String(name || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (normName && normName !== '-' && normName !== 'ALL') {
    keys.push(`name:${normName}`);
  }
  return keys;
}

function resolveStaffAccessOverride(
  overrides: StaffAccessOverridesMap | undefined | null,
  nik?: string,
  name?: string
): 'FULL' | 'SELECTED' | null {
  if (!overrides || typeof overrides !== 'object') return null;
  const normNik = normalizeNikText(String(nik || ''));
  if (normNik && normNik !== '-') {
    const byNik = overrides[`nik:${normNik}`];
    if (byNik === 'FULL' || byNik === 'SELECTED') return byNik;
  }
  const normName = String(name || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (normName && normName !== '-' && normName !== 'ALL') {
    const byName = overrides[`name:${normName}`];
    if (byName === 'FULL' || byName === 'SELECTED') return byName;
  }
  return null;
}

function mergeStaffAccessOverride(
  base: StaffAccessOverridesMap,
  nik: string | undefined,
  name: string | undefined,
  mode: 'FULL' | 'SELECTED'
): StaffAccessOverridesMap {
  const next: StaffAccessOverridesMap = { ...base };
  const keys = buildStaffAccessOverrideKeys(nik, name);
  for (const key of keys) {
    next[key] = mode;
  }
  return sanitizeStaffAccessOverrides(next);
}

function isAutoFullRoleOrOwnerProfile(
  prof: Pick<UserProfile, 'nik' | 'position' | 'role'>,
  ownerNik: string
): boolean {
  const normOwner = normalizeNikText(ownerNik);
  const normProfNik = normalizeNikText(prof.nik);
  if (normOwner && normProfNik && normProfNik === normOwner) return true;
  if (
    isManagerTitlePosition(prof.position) ||
    isManagerTitlePosition(prof.role) ||
    isAsmenPosition(prof.position) ||
    isAsmenPosition(prof.role) ||
    isMsaOrFsaPosition(prof.position) ||
    isMsaOrFsaPosition(prof.role) ||
    isTamuPosition(prof.position) ||
    isTamuPosition(prof.role)
  ) {
    return true;
  }
  return false;
}

interface CloudCompletionLogEntry {
  docId: string;
  createdAtMs: number;
  notification: AdminNotification;
}

function loadInitialState(): PersistedState {
  const fallback: PersistedState = {
    profile: DEFAULT_PROFILE,
    ownerConfig: DEFAULT_OWNER,
    branchAccessCode: DEFAULT_ACCESS_CODE,
    marginTables: JSON.parse(JSON.stringify(DEFAULT_MARGIN_TABLES)),
    excelData: {
      fileName: '',
      uploadedAt: '',
      sheets: JSON.parse(JSON.stringify(EMPTY_SHEETS)),
    },
    staffList: DEFAULT_STAFF_LIST,
    registeredAccounts: [],
    branchNotes: DEFAULT_BRANCH_NOTES,
    admChecklist: {},
    adminNotifications: [],
    notificationSettings: { ...DEFAULT_NOTIFICATION_SETTINGS },
    lainLainRange: { ...DEFAULT_LAIN_LAIN_RANGE },
    monitoringColumns: { ...DEFAULT_MONITORING_COLUMNS },
    parColumns: { ...DEFAULT_PAR_COLUMNS },
    pencairanColumns: { ...DEFAULT_PENCAIRAN_COLUMNS },
    bulananConfig: { ...DEFAULT_REKAP_SHEET_CONFIG },
    tahunanConfig: { ...DEFAULT_REKAP_SHEET_CONFIG },
    parThresholds: { ...DEFAULT_PAR_THRESHOLDS },
    tableCustomizations: {},
    customObrolanScripts: {},
    staffAccessOverrides: {},
    legacySeedStaffCleaned: true,
  };

  try {
    let wasLegacySeedCleaned = false;
    const hasActiveSession = hasValidStoredSession();
    const saved = localStorage.getItem(APP_STORAGE_KEY);
    if (saved) {
      const parsed = JSON.parse(saved);
      wasLegacySeedCleaned = Boolean(parsed.legacySeedStaffCleaned);
      if (hasActiveSession && parsed.profile) {
        fallback.profile = { ...fallback.profile, ...parsed.profile };
      }
      if (parsed.ownerConfig?.nik && parsed.ownerConfig?.name) {
        fallback.ownerConfig = {
          nik: String(parsed.ownerConfig.nik).trim(),
          name: String(parsed.ownerConfig.name).trim(),
          ...(parsed.ownerConfig.email
            ? { email: String(parsed.ownerConfig.email).trim().toLowerCase() }
            : {}),
        };
      }
      if (
        typeof parsed.branchAccessCode === 'string' &&
        normalizeAccessCode(parsed.branchAccessCode).length >= 3
      ) {
        fallback.branchAccessCode = normalizeAccessCode(parsed.branchAccessCode);
      }
      if (parsed.marginTables) fallback.marginTables = parsed.marginTables;
      if (parsed.excelData) {
        fallback.excelData = {
          fileName: parsed.excelData.fileName || '',
          uploadedAt: parsed.excelData.uploadedAt || '',
          shareRevision:
            typeof parsed.excelData.shareRevision === 'number'
              ? parsed.excelData.shareRevision
              : undefined,
          sharedAtLabel:
            typeof parsed.excelData.sharedAtLabel === 'string'
              ? parsed.excelData.sharedAtLabel
              : undefined,
          sharedByName:
            typeof parsed.excelData.sharedByName === 'string'
              ? parsed.excelData.sharedByName
              : undefined,
          sheets: {
            ...fallback.excelData.sheets,
            ...(parsed.excelData.sheets || {}),
          },
        };
      }
      if (Array.isArray(parsed.staffList)) fallback.staffList = parsed.staffList;
      if (Array.isArray(parsed.registeredAccounts)) {
        fallback.registeredAccounts = parsed.registeredAccounts;
      }
      if (Array.isArray(parsed.branchNotes)) {
        fallback.branchNotes = parsed.branchNotes;
      }
      if (parsed.admChecklist) fallback.admChecklist = parsed.admChecklist;
      if (Array.isArray(parsed.adminNotifications)) {
        fallback.adminNotifications = parsed.adminNotifications;
      }
      if (parsed.notificationSettings) {
        fallback.notificationSettings = {
          sound: normalizeNotificationSound(parsed.notificationSettings.sound),
          notifyStaffCompletion:
            parsed.notificationSettings.notifyStaffCompletion !== false,
          notifyDueReminder:
            parsed.notificationSettings.notifyDueReminder !== false,
          notifyAppUpdate:
            parsed.notificationSettings.notifyAppUpdate !== false,
        };
      }
      if (parsed.lainLainRange && typeof parsed.lainLainRange === 'object') {
        fallback.lainLainRange = sanitizeLainLainRange(
          parsed.lainLainRange as Partial<LainLainRangeConfig>
        );
      }
      if (
        parsed.monitoringColumns &&
        typeof parsed.monitoringColumns === 'object'
      ) {
        fallback.monitoringColumns = sanitizeMonitoringColumns(
          parsed.monitoringColumns as Partial<MonitoringColumnsConfig>
        );
      }
      if (parsed.parColumns && typeof parsed.parColumns === 'object') {
        fallback.parColumns = sanitizeParColumns(
          parsed.parColumns as Partial<ParColumnsConfig>
        );
      }
      if (
        parsed.pencairanColumns &&
        typeof parsed.pencairanColumns === 'object'
      ) {
        fallback.pencairanColumns = sanitizePencairanColumns(
          parsed.pencairanColumns as Partial<PencairanColumnsConfig>
        );
      }
      if (
        parsed.bulananConfig &&
        typeof parsed.bulananConfig === 'object'
      ) {
        fallback.bulananConfig = sanitizeRekapSheetConfig(
          parsed.bulananConfig as Partial<RekapSheetConfig>
        );
      }
      if (
        parsed.tahunanConfig &&
        typeof parsed.tahunanConfig === 'object'
      ) {
        fallback.tahunanConfig = sanitizeRekapSheetConfig(
          parsed.tahunanConfig as Partial<RekapSheetConfig>
        );
      }
      if (
        parsed.parThresholds &&
        typeof parsed.parThresholds === 'object'
      ) {
        fallback.parThresholds = sanitizeParThresholds(
          parsed.parThresholds as Partial<ParThresholdsConfig>
        );
      }
      if (
        parsed.tableCustomizations &&
        typeof parsed.tableCustomizations === 'object'
      ) {
        fallback.tableCustomizations = sanitizeTableCustomizations(
          parsed.tableCustomizations as Record<
            string,
            Partial<TableCustomizationEntry>
          >
        );
      }
      if (
        parsed.customObrolanScripts &&
        typeof parsed.customObrolanScripts === 'object'
      ) {
        fallback.customObrolanScripts = sanitizeCustomObrolanScripts(
          parsed.customObrolanScripts as Record<string, unknown>
        );
      }
      if (
        parsed.staffAccessOverrides &&
        typeof parsed.staffAccessOverrides === 'object'
      ) {
        fallback.staffAccessOverrides = sanitizeStaffAccessOverrides(
          parsed.staffAccessOverrides as Record<string, unknown>
        );
      }
    }

    try {
      const dedicatedScriptsRaw = localStorage.getItem(
        CUSTOM_OBROLAN_SCRIPTS_STORAGE_KEY
      );
      if (dedicatedScriptsRaw) {
        const parsedDedicated = JSON.parse(dedicatedScriptsRaw);
        if (parsedDedicated && typeof parsedDedicated === 'object') {
          fallback.customObrolanScripts = {
            ...fallback.customObrolanScripts,
            ...sanitizeCustomObrolanScripts(
              parsedDedicated as Record<string, unknown>
            ),
          };
        }
      }
    } catch {
      // ignore dedicated script backup parse error
    }

    try {
      const dedicatedAccessRaw = localStorage.getItem(
        STAFF_ACCESS_OVERRIDES_STORAGE_KEY
      );
      if (dedicatedAccessRaw) {
        const parsedAccess = JSON.parse(dedicatedAccessRaw);
        if (parsedAccess && typeof parsedAccess === 'object') {
          fallback.staffAccessOverrides = sanitizeStaffAccessOverrides({
            ...fallback.staffAccessOverrides,
            ...(parsedAccess as Record<string, unknown>),
          });
        }
      }
    } catch {
      // ignore staff access overrides backup parse error
    }

    if (hasActiveSession) {
      const savedSession = localStorage.getItem(SESSION_STORAGE_KEY);
      if (savedSession) {
        const sess = JSON.parse(savedSession);
        if (sess?.profile && sess.profile.saveSession !== false) {
          fallback.profile = {
            ...fallback.profile,
            ...sess.profile,
            saveSession: true,
          };
        }
      }
    }

    // One-time cleanup: remove untouched legacy sample-file staff seeds if not registered
    if (!wasLegacySeedCleaned) {
      const regNiks = new Set(
        fallback.registeredAccounts.map((a) => normalizeNikText(a.nik))
      );
      fallback.staffList = fallback.staffList.filter((st) => {
        const norm = normalizeNikText(st.nik);
        if (LEGACY_DEMO_STAFF_NIKS.has(norm) && !regNiks.has(norm)) {
          return false;
        }
        return true;
      });
    }

    // Migrate legacy typo '00244/2016' for Indra Ramadhan to '002446/2016'
    const isDefaultOwner =
      normalizeNikText(fallback.ownerConfig.nik) ===
      normalizeNikText(DEFAULT_OWNER.nik);
    if (isDefaultOwner) {
      if (
        normalizeNikText(fallback.profile.nik) === '00244/2016' &&
        fallback.profile.name.trim().toUpperCase() === 'INDRA RAMADHAN'
      ) {
        fallback.profile = {
          ...fallback.profile,
          nik: DEFAULT_OWNER.nik,
          idTitle: `${DEFAULT_OWNER.nik} Manager Cabang`,
        };
      }
      fallback.staffList = fallback.staffList.map((st) => {
        if (
          normalizeNikText(st.nik) === '00244/2016' &&
          st.name.trim().toUpperCase() === 'INDRA RAMADHAN'
        ) {
          return {
            ...st,
            nik: DEFAULT_OWNER.nik,
            position: 'MANAGER CABANG',
            team: 'MANAGER CABANG',
            isOwner: true,
            accessMode: 'FULL',
            assignedStaff: 'ALL',
          };
        }
        return st;
      });
      fallback.registeredAccounts = fallback.registeredAccounts.map((acc) => {
        if (
          normalizeNikText(acc.nik) === '00244/2016' &&
          acc.name.trim().toUpperCase() === 'INDRA RAMADHAN'
        ) {
          return {
            ...acc,
            nik: DEFAULT_OWNER.nik,
            position: 'MANAGER CABANG',
          };
        }
        return acc;
      });
    }

    // Guarantee active Owner is stored inside Daftar Staf & Reset Sandi
    const ownerNorm = normalizeNikText(fallback.ownerConfig.nik);
    const hasOwnerInStaff = fallback.staffList.some(
      (st) => normalizeNikText(st.nik) === ownerNorm
    );
    if (hasOwnerInStaff) {
      fallback.staffList = fallback.staffList.map((st) =>
        normalizeNikText(st.nik) === ownerNorm
          ? {
              ...st,
              nik: fallback.ownerConfig.nik,
              name: fallback.ownerConfig.name.toUpperCase(),
              position: 'MANAGER CABANG',
              team: 'MANAGER CABANG',
              isOwner: true,
              accessMode: 'FULL',
              assignedStaff: 'ALL',
            }
          : st.isOwner
          ? { ...st, isOwner: false }
          : st
      );
    } else {
      fallback.staffList = [
        {
          nik: fallback.ownerConfig.nik,
          name: fallback.ownerConfig.name.toUpperCase(),
          position: 'MANAGER CABANG',
          team: 'MANAGER CABANG',
          isOwner: true,
          accessMode: 'FULL',
          assignedStaff: 'ALL',
          savedSession: true,
          passwordResetAt: '-',
          device: 'Perangkat Manajer / Cabang',
          lastLogin: 'Terdaftar (Belum Login)',
        },
        ...fallback.staffList.map((st) =>
          st.isOwner ? { ...st, isOwner: false } : st
        ),
      ];
    }
  } catch (err) {
    console.warn('Gagal memuat state dari localStorage:', err);
  }

  return fallback;
}

function timestampToMs(ts: unknown): number {
  if (ts instanceof Timestamp) return ts.toMillis();
  if (
    ts &&
    typeof ts === 'object' &&
    'toMillis' in ts &&
    typeof (ts as { toMillis?: () => number }).toMillis === 'function'
  ) {
    return (ts as { toMillis: () => number }).toMillis();
  }
  return 0;
}

interface AppHistoryState {
  __myBranchNav: true;
  depth: number;
  view: ViewId;
  settingsOpen: boolean;
  settingsSection: SettingsSection;
  progresFullscreen: boolean;
}

const ROOT_NAV_STATE: AppHistoryState = {
  __myBranchNav: true,
  depth: 0,
  view: 'home',
  settingsOpen: false,
  settingsSection: 'menu',
  progresFullscreen: false,
};

export default function App() {
  const [initial] = useState<PersistedState>(() => loadInitialState());

  const [currentView, setCurrentView] = useState<ViewId>('home');
  const [profile, setProfile] = useState<UserProfile>(() => {
    if (initial.profile.isLocalPreview) {
      const cleaned = { ...initial.profile };
      delete cleaned.isLocalPreview;
      return cleaned;
    }
    return initial.profile;
  });
  const [previewReturnProfile, setPreviewReturnProfile] =
    useState<UserProfile | null>(() => {
      try {
        const raw = sessionStorage.getItem(PREVIEW_RETURN_PROFILE_STORAGE_KEY);
        if (!raw) return null;
        const parsed = JSON.parse(raw) as UserProfile;
        if (parsed && typeof parsed === 'object' && parsed.name) {
          const cleaned = { ...parsed };
          delete cleaned.isLocalPreview;
          return cleaned;
        }
      } catch {
        // ignore sessionStorage parse error
      }
      return null;
    });
  const previewReturnProfileRef = useRef<UserProfile | null>(
    previewReturnProfile
  );
  previewReturnProfileRef.current = previewReturnProfile;
  const [ownerConfig, setOwnerConfig] = useState<OwnerConfig>(
    initial.ownerConfig
  );
  const [branchAccessCode, setBranchAccessCode] = useState<string>(
    initial.branchAccessCode
  );
  const [marginTables, setMarginTables] = useState<MarginTables>(
    initial.marginTables
  );
  const [excelData, setExcelData] = useState<ExcelDataState>(initial.excelData);
  const [staffList, setStaffList] = useState<StaffMember[]>(initial.staffList);
  const [registeredAccounts, setRegisteredAccounts] = useState<
    RegisteredAccount[]
  >(initial.registeredAccounts);
  const [isLoggedOut, setIsLoggedOut] = useState<boolean>(() => {
    return !hasValidStoredSession();
  });
  // Cold-start offline/sesi lokal: langsung boot ke Beranda tanpa menunggu respons internet/Firebase Auth
  const [isCheckingSession, setIsCheckingSession] = useState<boolean>(() => {
    if (hasValidStoredSession()) return false;
    if (typeof navigator !== 'undefined' && !navigator.onLine) return false;
    return true;
  });
  const [branchNotes, setBranchNotes] = useState<string[]>(initial.branchNotes);
  const [admChecklist, setAdmChecklist] = useState<AdmChecklistMap>(
    initial.admChecklist
  );
  const [admLocalDrafts, setAdmLocalDrafts] = useState<AdmLocalDraftMap>(() => {
    try {
      const raw = localStorage.getItem('mybranch_adm_local_drafts_v1');
      if (!raw) return {};
      const parsed = JSON.parse(raw);
      return parsed && typeof parsed === 'object'
        ? (parsed as AdmLocalDraftMap)
        : {};
    } catch {
      return {};
    }
  });
  const [monitoringCompletedMap, setMonitoringCompletedMap] =
    useState<MonitoringCompletedMap>(() => {
      try {
        const raw = localStorage.getItem('mybranch_monitoring_completed_v1');
        if (!raw) return {};
        const parsed = JSON.parse(raw);
        return parsed && typeof parsed === 'object'
          ? (parsed as MonitoringCompletedMap)
          : {};
      } catch {
        return {};
      }
    });
  const monitoringCompletedMapRef = useRef<MonitoringCompletedMap>(
    monitoringCompletedMap
  );
  monitoringCompletedMapRef.current = monitoringCompletedMap;
  const [isForceSyncingMonExcel, setIsForceSyncingMonExcel] =
    useState<boolean>(false);
  const [isUploadingAdmDrafts, setIsUploadingAdmDrafts] =
    useState<boolean>(false);
  const admLocalDraftsRef = useRef<AdmLocalDraftMap>(admLocalDrafts);
  admLocalDraftsRef.current = admLocalDrafts;

  useEffect(() => {
    try {
      if (Object.keys(admLocalDrafts).length === 0) {
        localStorage.removeItem('mybranch_adm_local_drafts_v1');
      } else {
        localStorage.setItem(
          'mybranch_adm_local_drafts_v1',
          JSON.stringify(admLocalDrafts)
        );
      }
    } catch {
      // ignore localStorage quota errors
    }
  }, [admLocalDrafts]);

  useEffect(() => {
    try {
      if (Object.keys(monitoringCompletedMap).length === 0) {
        localStorage.removeItem('mybranch_monitoring_completed_v1');
      } else {
        localStorage.setItem(
          'mybranch_monitoring_completed_v1',
          JSON.stringify(monitoringCompletedMap)
        );
      }
    } catch {
      // ignore localStorage quota errors
    }
  }, [monitoringCompletedMap]);
  const [adminNotifications, setAdminNotifications] = useState<
    AdminNotification[]
  >(initial.adminNotifications);
  const [staffTargets, setStaffTargets] = useState<StaffTargetReport[]>(() =>
    loadInitialStaffTargets()
  );
  const [managerAssignedTargets, setManagerAssignedTargets] = useState<
    ManagerAssignedTarget[]
  >(() => loadInitialManagerAssignedTargets());
  const [staffMissions, setStaffMissions] = useState<
    Record<string, StaffMissionBoard>
  >(() => loadInitialStaffMissions());
  const [notificationSettings, setNotificationSettings] =
    useState<NotificationSettings>(initial.notificationSettings);
  const [lainLainRange, setLainLainRange] = useState<LainLainRangeConfig>(
    initial.lainLainRange
  );
  const [monitoringColumns, setMonitoringColumns] =
    useState<MonitoringColumnsConfig>(initial.monitoringColumns);
  const [parColumns, setParColumns] = useState<ParColumnsConfig>(
    initial.parColumns
  );
  const [pencairanColumns, setPencairanColumns] =
    useState<PencairanColumnsConfig>(initial.pencairanColumns);
  const [bulananConfig, setBulananConfig] = useState<RekapSheetConfig>(
    initial.bulananConfig
  );
  const [tahunanConfig, setTahunanConfig] = useState<RekapSheetConfig>(
    initial.tahunanConfig
  );
  const [parThresholds, setParThresholds] = useState<ParThresholdsConfig>(
    initial.parThresholds
  );
  const [tableCustomizations, setTableCustomizations] =
    useState<TableCustomizationsMap>(initial.tableCustomizations);
  const tableCustomizationsRef = useRef<TableCustomizationsMap>(
    initial.tableCustomizations
  );
  tableCustomizationsRef.current = tableCustomizations;

  const [customObrolanScripts, setCustomObrolanScripts] =
    useState<CustomObrolanScriptsMap>(initial.customObrolanScripts);
  const customObrolanScriptsRef = useRef<CustomObrolanScriptsMap>(
    initial.customObrolanScripts
  );
  customObrolanScriptsRef.current = customObrolanScripts;

  const [staffAccessOverrides, setStaffAccessOverrides] =
    useState<StaffAccessOverridesMap>(initial.staffAccessOverrides);
  const staffAccessOverridesRef = useRef<StaffAccessOverridesMap>(
    initial.staffAccessOverrides
  );
  staffAccessOverridesRef.current = staffAccessOverrides;

  const [settingsOpen, setSettingsOpen] = useState<boolean>(false);
  const [settingsSection, setSettingsSection] =
    useState<SettingsSection>('menu');
  const [progresFullscreen, setProgresFullscreen] = useState<boolean>(false);
  const [toasts, setToasts] = useState<ToastMessage[]>([]);
  const [floatingNotif, setFloatingNotif] =
    useState<FloatingNotificationItem | null>(null);

  // Firebase Auth & Cloud Sync State
  const [cloudUser, setCloudUser] = useState<User | null>(null);
  const [activeSyncAuthUid, setActiveSyncAuthUid] = useState<string | null>(
    null
  );
  const [admSyncEpoch, setAdmSyncEpoch] = useState<number>(0);
  const [isManualAdmSyncing, setIsManualAdmSyncing] = useState<boolean>(false);
  const [pendingAdmSyncCount, setPendingAdmSyncCount] = useState<number>(() =>
    getPendingAdmSyncCount()
  );
  const [lastSyncTimeLabel, setLastSyncTimeLabel] = useState<string>(() => {
    try {
      return localStorage.getItem('mybranch_manual_sync_time_v2') || '';
    } catch {
      return '';
    }
  });
  const recordLastSyncTime = useCallback(() => {
    const now = new Date();
    const daysId = [
      'Minggu',
      'Senin',
      'Selasa',
      'Rabu',
      'Kamis',
      'Jumat',
      'Sabtu',
    ];
    const monthsId = [
      'Jan',
      'Feb',
      'Mar',
      'Apr',
      'Mei',
      'Jun',
      'Jul',
      'Agu',
      'Sep',
      'Okt',
      'Nov',
      'Des',
    ];
    const hh = String(now.getHours()).padStart(2, '0');
    const mm = String(now.getMinutes()).padStart(2, '0');
    const formatted = `${daysId[now.getDay()]}, ${now.getDate()} ${monthsId[now.getMonth()]} · ${hh}:${mm}`;
    setLastSyncTimeLabel(formatted);
    try {
      localStorage.setItem('mybranch_manual_sync_time_v2', formatted);
    } catch {
      // ignore storage errors
    }
    return formatted;
  }, []);
  const [firebaseIdToken, setFirebaseIdToken] = useState<string>('');
  const [isCloudAdmin, setIsCloudAdmin] = useState<boolean>(false);
  const [isMsaFsaCloudDelegate, setIsMsaFsaCloudDelegate] =
    useState<boolean>(false);
  const [isBranchManagerCloudMember, setIsBranchManagerCloudMember] =
    useState<boolean>(false);
  const [isFullAccessCloudMember, setIsFullAccessCloudMember] =
    useState<boolean>(false);
  const [cloudAccessStatus, setCloudAccessStatus] = useState<
    'GUEST' | 'ADMIN' | 'APPROVED' | 'PENDING' | 'REJECTED'
  >('GUEST');
  const [cloudMembers, setCloudMembers] = useState<CloudApprovedMemberDoc[]>(
    []
  );
  const [cloudBoundDirNiks, setCloudBoundDirNiks] = useState<string[]>([]);
  const [cloudRequests, setCloudRequests] = useState<CloudAccessRequestDoc[]>(
    []
  );
  const [cloudLogsMeta, setCloudLogsMeta] = useState<
    CloudCompletionLogEntry[]
  >([]);
  const [isBroadcastingResults, setIsBroadcastingResults] =
    useState<boolean>(false);
  const [broadcastError, setBroadcastError] = useState<string | null>(null);
  const {
    isOnline: isAppOnline,
    hasPendingUpdate,
    isUpdating: isApplyingAppUpdate,
    applyUpdate,
  } = usePWAOfflineStatus();
  const [updateBannerDismissed, setUpdateBannerDismissed] =
    useState<boolean>(false);

  const admNoteDebounceTimersRef = useRef<Record<string, number>>({});
  const lastAutoReconnectAtRef = useRef<number>(0);
  const touchedLoginUidRef = useRef<string | null>(null);
  const appliedAuthUidRef = useRef<string | null>(null);
  const autoBoundDirUidRef = useRef<string | null>(null);
  const prevCloudLoginsRef = useRef<Record<string, string>>({});
  const cloudMembersInitializedRef = useRef<boolean>(false);
  const staffDirectoryBootstrappedRef = useRef<boolean>(false);
  const accessCodeBootstrappedRef = useRef<boolean>(false);
  const ownerDirectoryBootstrappedRef = useRef<boolean>(false);
  const staffListRef = useRef<StaffMember[]>(staffList);
  staffListRef.current = staffList;
  const ownerConfigRef = useRef<OwnerConfig>(ownerConfig);
  ownerConfigRef.current = ownerConfig;
  const branchAccessCodeRef = useRef<string>(branchAccessCode);
  branchAccessCodeRef.current = branchAccessCode;
  const profileRef = useRef<UserProfile>(profile);
  profileRef.current = profile;
  const isLoggedOutRef = useRef<boolean>(isLoggedOut);
  isLoggedOutRef.current = isLoggedOut;
  const initialDraftState = readInitialUnsharedExcelDraft();
  const hasUnsharedExcelDraftRef = useRef<boolean>(initialDraftState.pending);
  const lastPublishedExcelMetaRef = useRef<PublishedExcelMetaSnapshot>(
    initialDraftState.publishedMeta
  );
  const canKeepLocalDraftRef = useRef<boolean>(false);
  canKeepLocalDraftRef.current = Boolean(
    isCloudAdmin || isMsaFsaCloudDelegate || !cloudUser
  );
  const lastSeenShareRevisionRef = useRef<number>((() => {
    try {
      return Number(localStorage.getItem(LAST_SHARE_REV_STORAGE_KEY) || '0') || 0;
    } catch {
      return 0;
    }
  })());
  const seenMonReturnsRef = useRef<Set<string>>((() => {
    try {
      const raw = localStorage.getItem(SEEN_MON_RETURNS_STORAGE_KEY);
      const parsed = raw ? (JSON.parse(raw) as unknown) : [];
      return new Set(
        Array.isArray(parsed) ? parsed.map((v) => String(v)) : []
      );
    } catch {
      return new Set<string>();
    }
  })());
  const floatingNotifTimerRef = useRef<number | null>(null);
  const reminderKeyShownRef = useRef<string>('');
  const navStateRef = useRef<AppHistoryState>(ROOT_NAV_STATE);
  const navStackRef = useRef<AppHistoryState[]>([ROOT_NAV_STATE]);

  const applyNavState = useCallback((next: AppHistoryState) => {
    const prevView = navStateRef.current.view;
    navStateRef.current = next;
    setCurrentView(next.view);
    setSettingsOpen(next.settingsOpen);
    setSettingsSection(next.settingsSection);
    setProgresFullscreen(next.progresFullscreen);
    if (next.view !== prevView) {
      window.scrollTo({ top: 0, behavior: 'auto' });
    }
  }, []);

  const pushNavState = useCallback(
    (patch: Partial<Omit<AppHistoryState, '__myBranchNav' | 'depth'>>) => {
      const curr = navStateRef.current;
      const candidate = {
        view: patch.view ?? curr.view,
        settingsOpen: patch.settingsOpen ?? curr.settingsOpen,
        settingsSection: patch.settingsSection ?? curr.settingsSection,
        progresFullscreen: patch.progresFullscreen ?? curr.progresFullscreen,
      };

      if (
        candidate.view === curr.view &&
        candidate.settingsOpen === curr.settingsOpen &&
        candidate.settingsSection === curr.settingsSection &&
        candidate.progresFullscreen === curr.progresFullscreen
      ) {
        return;
      }

      const nextDepth = curr.depth + 1;
      const nextState: AppHistoryState = {
        __myBranchNav: true,
        depth: nextDepth,
        ...candidate,
      };

      navStackRef.current = [
        ...navStackRef.current.slice(0, curr.depth + 1),
        nextState,
      ];
      window.history.pushState(nextState, '');
      applyNavState(nextState);
    },
    [applyNavState]
  );

  const resetNavToRoot = useCallback(() => {
    const freshRoot: AppHistoryState = { ...ROOT_NAV_STATE };
    const currDepth = navStateRef.current.depth;
    navStackRef.current = [freshRoot];
    if (currDepth > 0) {
      window.history.go(-currDepth);
    } else {
      window.history.replaceState(freshRoot, '');
      applyNavState(freshRoot);
    }
  }, [applyNavState]);

  useEffect(() => {
    const initialRoot: AppHistoryState = { ...ROOT_NAV_STATE };
    navStackRef.current = [initialRoot];
    navStateRef.current = initialRoot;
    window.history.replaceState(initialRoot, '');

    const handlePopState = (event: PopStateEvent) => {
      const rawState = event.state as
        | (Partial<AppHistoryState> & {
            __myBranchGuideModal?: boolean;
            __myBranchAuthTab?: string;
          })
        | null;

      if (rawState?.__myBranchGuideModal || rawState?.__myBranchAuthTab) {
        return;
      }

      if (rawState && rawState.__myBranchNav === true && rawState.view) {
        const depth = typeof rawState.depth === 'number' ? rawState.depth : 0;
        const restored: AppHistoryState = {
          __myBranchNav: true,
          depth,
          view: rawState.view,
          settingsOpen: Boolean(rawState.settingsOpen),
          settingsSection: rawState.settingsSection || 'menu',
          progresFullscreen: Boolean(rawState.progresFullscreen),
        };
        const nextStack = navStackRef.current.slice(0, depth + 1);
        nextStack[depth] = restored;
        navStackRef.current = nextStack;
        applyNavState(restored);
        return;
      }

      if (navStateRef.current.depth > 0) {
        const fallbackRoot: AppHistoryState = { ...ROOT_NAV_STATE };
        navStackRef.current = [fallbackRoot];
        window.history.replaceState(fallbackRoot, '');
        applyNavState(fallbackRoot);
      }
    };

    window.addEventListener('popstate', handlePopState);
    return () => window.removeEventListener('popstate', handlePopState);
  }, [applyNavState]);

  const showToast = useCallback(
    (
      title: string,
      message: string,
      type: ToastMessage['type'] = 'success'
    ) => {
      const id = Date.now() + Math.floor(Math.random() * 1000);
      setToasts((prev) => [...prev, { id, title, message, type }]);
      setTimeout(() => {
        setToasts((prev) => prev.filter((t) => t.id !== id));
      }, 3600);
    },
    []
  );

  const emitRichNotification = useCallback(
    (params: {
      kind: FloatingNotificationItem['kind'];
      badge: string;
      title: string;
      message: string;
      tag: string;
      actionLabel?: string;
      targetView?: ViewId;
      targetSection?: SettingsSection;
      isUpdateAction?: boolean;
      soundOverride?: NotificationSettings['sound'];
    }) => {
      const activeSound = params.soundOverride ?? notificationSettings.sound;
      const id = Date.now() + Math.floor(Math.random() * 1000);
      setFloatingNotif({
        id,
        kind: params.kind,
        badge: params.badge,
        title: params.title,
        message: params.message,
        soundLabel: getNotificationSoundLabel(activeSound),
        actionLabel: params.actionLabel,
        targetView: params.targetView,
        targetSection: params.targetSection,
        isUpdateAction: params.isUpdateAction,
      });

      if (floatingNotifTimerRef.current) {
        window.clearTimeout(floatingNotifTimerRef.current);
      }
      floatingNotifTimerRef.current = window.setTimeout(() => {
        setFloatingNotif((prev) => (prev?.id === id ? null : prev));
      }, 7500);

      void playNotificationSound(activeSound);
      void showSystemDeviceNotification({
        title: params.title,
        body: params.message,
        tag: params.tag,
        silent: activeSound === 'silent',
      });
    },
    [notificationSettings.sound]
  );
  const emitRichNotificationRef = useRef(emitRichNotification);
  emitRichNotificationRef.current = emitRichNotification;

  // Sync notification sound preferences across installed windows/tabs on device
  useEffect(() => {
    let channel: BroadcastChannel | null = null;
    if (typeof BroadcastChannel !== 'undefined') {
      channel = new BroadcastChannel(NOTIF_CHANNEL_NAME);
      channel.onmessage = (evt: MessageEvent) => {
        if (evt.data && typeof evt.data === 'object') {
          setNotificationSettings((prev) => ({
            ...prev,
            ...evt.data,
            sound: normalizeNotificationSound(evt.data.sound ?? prev.sound),
          }));
        }
      };
    }

    const handleStorage = (evt: StorageEvent) => {
      if (evt.key === APP_STORAGE_KEY && evt.newValue) {
        try {
          const parsed = JSON.parse(evt.newValue);
          if (parsed?.notificationSettings) {
            setNotificationSettings({
              sound: normalizeNotificationSound(
                parsed.notificationSettings.sound
              ),
              notifyStaffCompletion:
                parsed.notificationSettings.notifyStaffCompletion !== false,
              notifyDueReminder:
                parsed.notificationSettings.notifyDueReminder !== false,
              notifyAppUpdate:
                parsed.notificationSettings.notifyAppUpdate !== false,
            });
          }
        } catch {
          // ignore malformed storage sync
        }
      }
    };

    window.addEventListener('storage', handleStorage);
    return () => {
      channel?.close();
      window.removeEventListener('storage', handleStorage);
    };
  }, []);

  // Listen for Service Worker PWA updates -> show floating heads-up notification & sound
  useEffect(() => {
    const handleNeedRefresh = () => {
      if (!notificationSettings.notifyAppUpdate) return;
      emitRichNotification({
        kind: 'update',
        badge: 'UPDATE APLIKASI',
        title: `Pembaruan MY BRANCH v${APP_VERSION}`,
        message: 'Versi terbaru telah tersedia dengan peningkatan performa aplikasi.',
        tag: 'mybranch-sw-update',
        actionLabel: 'Perbarui',
        isUpdateAction: true,
      });
    };

    window.addEventListener('pwa-need-refresh', handleNeedRefresh);
    return () => {
      window.removeEventListener('pwa-need-refresh', handleNeedRefresh);
    };
  }, [notificationSettings.notifyAppUpdate, emitRichNotification]);

  // Simpan otomatis ke localStorage
  useEffect(() => {
    try {
      const persistedProfile: UserProfile = profile.isLocalPreview
        ? {
            ...(previewReturnProfileRef.current || profile),
            isLocalPreview: undefined,
          }
        : { ...profile, isLocalPreview: undefined };
      const payload: PersistedState = {
        profile: persistedProfile,
        ownerConfig,
        branchAccessCode,
        marginTables,
        excelData,
        staffList,
        registeredAccounts,
        branchNotes,
        admChecklist,
        adminNotifications,
        notificationSettings,
        lainLainRange,
        monitoringColumns,
        parColumns,
        pencairanColumns,
        bulananConfig,
        tahunanConfig,
        parThresholds,
        tableCustomizations,
        customObrolanScripts,
        staffAccessOverrides,
        legacySeedStaffCleaned: true,
      };
      localStorage.setItem(APP_STORAGE_KEY, JSON.stringify(payload));
      try {
        localStorage.setItem(
          CUSTOM_OBROLAN_SCRIPTS_STORAGE_KEY,
          JSON.stringify(customObrolanScripts)
        );
      } catch {
        // ignore dedicated script backup storage error
      }
      try {
        localStorage.setItem(
          STAFF_ACCESS_OVERRIDES_STORAGE_KEY,
          JSON.stringify(staffAccessOverrides)
        );
      } catch {
        // ignore dedicated staff access overrides backup storage error
      }
      if (isLoggedOut) {
        localStorage.setItem(LOGGED_OUT_STORAGE_KEY, '1');
        try {
          sessionStorage.removeItem(TAB_SESSION_STORAGE_KEY);
        } catch {
          // ignore sessionStorage error
        }
      } else {
        localStorage.removeItem(LOGGED_OUT_STORAGE_KEY);
        try {
          sessionStorage.setItem(TAB_SESSION_STORAGE_KEY, '1');
        } catch {
          // ignore sessionStorage error
        }
      }
      if (!isLoggedOut && persistedProfile.saveSession !== false) {
        localStorage.setItem(
          SESSION_STORAGE_KEY,
          JSON.stringify({
            profile: persistedProfile,
            savedAt: new Date().toISOString(),
          })
        );
      } else {
        localStorage.removeItem(SESSION_STORAGE_KEY);
      }
    } catch (err) {
      console.warn('Gagal menyimpan state ke localStorage:', err);
    }
  }, [
    profile,
    ownerConfig,
    branchAccessCode,
    marginTables,
    excelData,
    staffList,
    registeredAccounts,
    isLoggedOut,
    branchNotes,
    admChecklist,
    adminNotifications,
    notificationSettings,
    lainLainRange,
    monitoringColumns,
    parColumns,
    pencairanColumns,
    bulananConfig,
    tahunanConfig,
    parThresholds,
    tableCustomizations,
    customObrolanScripts,
    staffAccessOverrides,
  ]);

  useEffect(() => {
    try {
      localStorage.setItem(
        STAFF_TARGETS_STORAGE_KEY,
        JSON.stringify(staffTargets)
      );
    } catch {
      // ignore storage quota errors
    }
  }, [staffTargets]);

  useEffect(() => {
    try {
      localStorage.setItem(
        MANAGER_ASSIGNED_TARGETS_STORAGE_KEY,
        JSON.stringify(managerAssignedTargets)
      );
    } catch {
      // ignore storage quota errors
    }
  }, [managerAssignedTargets]);

  useEffect(() => {
    try {
      localStorage.setItem(
        STAFF_MISSIONS_STORAGE_KEY,
        JSON.stringify(staffMissions)
      );
    } catch {
      // ignore storage quota errors
    }
  }, [staffMissions]);

  // 1. Firebase Auth Listener
  useEffect(() => {
    let active = true;
    let initialSettled = false;

    const finishInitialCheck = () => {
      if (active && !initialSettled) {
        initialSettled = true;
        window.clearTimeout(settleTimer);
        setIsCheckingSession(false);
      }
    };

    const settleTimer = window.setTimeout(() => {
      finishInitialCheck();
    }, 1500);

    const unsubAuth = onAuthStateChanged(auth, async (user) => {
      if (!active) return;
      setActiveSyncAuthUid(user?.uid || null);
      if (!user) {
        setCloudUser(null);
        setIsCloudAdmin(false);
        setIsMsaFsaCloudDelegate(false);
        setIsBranchManagerCloudMember(false);
        setCloudAccessStatus('GUEST');
        setCloudMembers([]);
        setCloudRequests([]);
        setCloudLogsMeta([]);
        touchedLoginUidRef.current = null;
        appliedAuthUidRef.current = null;
        autoBoundDirUidRef.current = null;
        if (!hasValidStoredSession()) {
          isLoggedOutRef.current = true;
          setIsLoggedOut(true);
        }
        finishInitialCheck();
        return;
      }

      if (user.isAnonymous) {
        setCloudUser(null);
        setIsCloudAdmin(false);
        setIsMsaFsaCloudDelegate(false);
        setIsBranchManagerCloudMember(false);
        setCloudAccessStatus('GUEST');
        finishInitialCheck();
        return;
      }

      setCloudUser(user);

      const isBootstrap =
        user.email?.trim().toLowerCase() === BOOTSTRAP_ADMIN_EMAIL.toLowerCase() &&
        user.emailVerified === true;

      if (isBootstrap) {
        setIsCloudAdmin(true);
        setIsMsaFsaCloudDelegate(false);
        setIsBranchManagerCloudMember(true);
        setCloudAccessStatus('ADMIN');
        if (appliedAuthUidRef.current !== user.uid) {
          appliedAuthUidRef.current = user.uid;
          setProfile((prev) => ({
            ...prev,
            name: DEFAULT_PROFILE.name,
            nik: DEFAULT_PROFILE.nik,
            position: DEFAULT_PROFILE.position,
            idTitle: `${DEFAULT_PROFILE.nik} · Manager Cabang`,
            role: DEFAULT_PROFILE.role,
            accessMode: 'FULL',
            assignedStaff: DEFAULT_PROFILE.name,
          }));
        }
        finishInitialCheck();
        return;
      }

      let adminLookupFailedOffline = false;
      try {
        const adminSnap = await getDoc(doc(db, 'admins', user.uid));
        if (!active) return;
        if (adminSnap.exists()) {
          setIsCloudAdmin(true);
          setIsMsaFsaCloudDelegate(false);
          setCloudAccessStatus('ADMIN');
          if (appliedAuthUidRef.current !== user.uid) {
            appliedAuthUidRef.current = user.uid;
            let memberData: CloudApprovedMemberDoc | null = null;
            try {
              const memberSnap = await getDoc(
                doc(db, 'approvedMembers', user.uid)
              );
              if (memberSnap.exists()) {
                memberData = memberSnap.data() as CloudApprovedMemberDoc;
              }
            } catch {
              // ignore if no member profile or offline cache miss
            }
            if (!active) return;
            const adminName =
              memberData?.name ||
              user.displayName?.toUpperCase() ||
              'ADMIN CABANG';
            const adminNik = memberData?.nik || '-';
            const adminPos = memberData?.position || 'ADMIN CABANG';
            setProfile((prev) => ({
              ...prev,
              name: adminName,
              nik: adminNik,
              position: adminPos,
              idTitle:
                adminNik && adminNik !== '-'
                  ? `${adminNik} · ${adminPos}`
                  : adminPos,
              role: adminPos,
              accessMode: 'FULL',
              assignedStaff: adminName,
            }));
          }
          finishInitialCheck();
          return;
        }
      } catch (err) {
        if (typeof navigator !== 'undefined' && !navigator.onLine) {
          adminLookupFailedOffline = true;
        } else {
          console.warn('Pemeriksaan role admin dilewati:', err);
        }
      }

      if (!active) return;
      if (!adminLookupFailedOffline) {
        setIsCloudAdmin(false);
      }
      finishInitialCheck();
    });

    const unsubToken = onIdTokenChanged(auth, async (user) => {
      if (!active) return;
      if (!user) {
        setFirebaseIdToken('');
        return;
      }
      if (typeof navigator !== 'undefined' && !navigator.onLine) {
        return;
      }
      try {
        const token = await user.getIdToken();
        if (active) setFirebaseIdToken(token);
      } catch {
        if (active) setFirebaseIdToken('');
      }
    });

    return () => {
      active = false;
      window.clearTimeout(settleTimer);
      unsubAuth();
      unsubToken();
    };
  }, []);

  // Sync Background Report Sync configuration into IndexedDB + active Service Worker
  useEffect(() => {
    const canBgCheck =
      Boolean(cloudUser) &&
      Boolean(firebaseIdToken) &&
      !isLoggedOut &&
      !isTamuProfile(profile) &&
      (cloudAccessStatus === 'ADMIN' || cloudAccessStatus === 'APPROVED');

    if (!canBgCheck || !cloudUser) {
      void clearBackgroundSyncConfig();
      return;
    }

    const browserPermissionGranted =
      typeof window !== 'undefined' &&
      'Notification' in window &&
      Notification.permission === 'granted';

    void saveBackgroundSyncConfig({
      projectId: firebaseConfig.projectId,
      firestoreDatabaseId: firebaseConfig.firestoreDatabaseId,
      idToken: firebaseIdToken,
      uid: cloudUser.uid,
      staffFilterName: getStaffAccessFilter(profile),
      userDisplayName: profile.name || profile.assignedStaff || '',
      notifyDueReminder: notificationSettings.notifyDueReminder,
      browserPermissionGranted,
      lastShareRevision: excelData.shareRevision ?? 0,
      lastUploadedAt: excelData.uploadedAt || '',
    }).then(() => {
      if (notificationSettings.notifyDueReminder && browserPermissionGranted) {
        void registerBackgroundReportSync();
      }
    });
  }, [
    cloudUser,
    firebaseIdToken,
    isLoggedOut,
    profile,
    cloudAccessStatus,
    notificationSettings.notifyDueReminder,
    excelData.shareRevision,
    excelData.uploadedAt,
  ]);

  // 2. Staff Access Verification Listener (Non-Admin Signed-In Users)
  useEffect(() => {
    if (!cloudUser || isCloudAdmin) return;

    let hasApproved = false;
    let latestRequest: CloudAccessRequestDoc | null = null;

    const tryAutoBindFromDirectory = async () => {
      if (autoBoundDirUidRef.current === cloudUser.uid) return;
      autoBoundDirUidRef.current = cloudUser.uid;
      try {
        let dirEntry: CloudStaffDirectoryDoc | null = null;
        if (cloudUser.email) {
          dirEntry = await findStaffDirectoryByEmailInCloud(cloudUser.email);
        }
        if (
          !dirEntry &&
          !isLoggedOutRef.current &&
          profileRef.current.nik &&
          profileRef.current.nik !== '-'
        ) {
          const nikLookup = await fetchStaffDirectoryByNikInCloud(
            profileRef.current.nik
          );
          if (nikLookup.status === 'FOUND') {
            const candidate = nikLookup.entry;
            const dirEmail = (candidate.email || '').trim().toLowerCase();
            const userEmail = (cloudUser.email || '').trim().toLowerCase();
            const hasMatchingIndex = userEmail
              ? await hasGoogleEmailIndexForStaffInCloud(userEmail, candidate.id)
              : false;
            if (
              (dirEmail && dirEmail === userEmail) ||
              (!dirEmail && hasMatchingIndex)
            ) {
              dirEntry = candidate;
            }
          }
        }
        if (
          dirEntry &&
          !dirEntry.isOwner &&
          (!dirEntry.boundUid || dirEntry.boundUid === cloudUser.uid)
        ) {
          const deviceLabel = navigator.userAgent.includes('Android')
            ? 'Android App / Browser'
            : /iPhone|iPad/i.test(navigator.userAgent)
            ? 'iPhone / iPad PWA'
            : 'Browser Desktop';
          await registerStaffWithDirectoryInCloud({
            uid: cloudUser.uid,
            email: cloudUser.email || dirEntry.email || '',
            dirEntry,
            lastLoginLabel: formatNowShort(),
            deviceLabel,
          });
        }
      } catch (err) {
        console.warn('Auto-binding staffDirectory dilewati:', err);
      }
    };

    const recomputeStatus = () => {
      if (hasApproved) {
        setCloudAccessStatus('APPROVED');
      } else {
        if (latestRequest?.status === 'REJECTED') {
          setCloudAccessStatus('REJECTED');
        } else {
          setCloudAccessStatus('PENDING');
        }

        const hasLocalStaffIdentity =
          !isLoggedOutRef.current &&
          Boolean(profileRef.current.nik && profileRef.current.nik !== '-');

        if (hasLocalStaffIdentity) {
          return;
        }

        const pendingName =
          latestRequest?.name ||
          cloudUser.displayName?.toUpperCase() ||
          cloudUser.email ||
          'STAF';
        const pendingNik = latestRequest?.nik || '-';
        setProfile((prev) => ({
          ...prev,
          name: pendingName,
          nik: pendingNik,
          position: 'STAF LAPANG',
          idTitle:
            pendingNik && pendingNik !== '-'
              ? `${pendingNik} · Menunggu Persetujuan`
              : 'Menunggu Persetujuan',
          role: 'Staf Lapangan',
          accessMode: 'SELECTED',
          assignedStaff: pendingName,
        }));
      }
    };

    const unsubMember = onSnapshot(
      doc(db, 'approvedMembers', cloudUser.uid),
      (snap) => {
        if (snap.exists()) {
          const data = snap.data() as CloudApprovedMemberDoc;
          if (data.active) {
            hasApproved = true;
            const tamuMember = isTamuPosition(data.position);
            const msaFsaDelegate =
              !tamuMember &&
              (isMsaOrFsaPosition(data.position) ||
                isAsmenPosition(data.position));
            const managerTitleMember =
              !tamuMember && isManagerTitlePosition(data.position);
            setIsMsaFsaCloudDelegate(msaFsaDelegate);
            setIsBranchManagerCloudMember(managerTitleMember);
            const isExplicitFullAccess =
              !tamuMember && data.accessMode === 'FULL';
            setIsFullAccessCloudMember(isExplicitFullAccess);
            const accessMode: 'FULL' | 'SELECTED' =
              msaFsaDelegate ||
              tamuMember ||
              managerTitleMember ||
              isExplicitFullAccess
                ? 'FULL'
                : 'SELECTED';
            const cleanDataAssigned = String(data.assignedStaff || '').trim();
            const assignedStaff =
              accessMode === 'FULL'
                ? 'ALL'
                : cleanDataAssigned && cleanDataAssigned.toUpperCase() !== 'ALL'
                ? cleanDataAssigned
                : data.name;
            const roleLabel = tamuMember
              ? 'TAMU (Hanya Lihat)'
              : accessMode === 'FULL'
              ? `${data.position || 'STAF'} (Akses Full)`
              : data.position || 'STAF LAPANG';

            if (profileRef.current.isLocalPreview) {
              setPreviewReturnProfile((prev) => ({
                ...(prev || profileRef.current),
                name: data.name || prev?.name || profileRef.current.name,
                nik: data.nik || '-',
                position: data.position || 'STAF LAPANG',
                idTitle: `${data.nik || '-'} · ${data.position || 'STAF LAPANG'}`,
                role: roleLabel,
                accessMode,
                assignedStaff,
                saveSession: data.savedSession !== false,
                isLocalPreview: undefined,
              }));
            } else {
              setProfile((prev) => ({
                ...prev,
                name: data.name || prev.name,
                nik: data.nik || '-',
                position: data.position || 'STAF LAPANG',
                idTitle: `${data.nik || '-'} · ${data.position || 'STAF LAPANG'}`,
                role: roleLabel,
                accessMode,
                assignedStaff,
                saveSession: data.savedSession !== false,
                isLocalPreview: undefined,
              }));
            }

            if (touchedLoginUidRef.current !== cloudUser.uid) {
              touchedLoginUidRef.current = cloudUser.uid;
              void updateDoc(doc(db, 'approvedMembers', cloudUser.uid), {
                lastLogin: formatNowShort(),
                device: navigator.userAgent.includes('Android')
                  ? 'Android App / Browser'
                  : /iPhone|iPad/i.test(navigator.userAgent)
                  ? 'iPhone / iPad PWA'
                  : 'Browser Desktop',
                updatedAt: serverTimestamp(),
              }).catch((err) =>
                console.warn('Gagal memperbarui timestamp login:', err)
              );
            }
          } else {
            hasApproved = false;
            setIsMsaFsaCloudDelegate(false);
            setIsBranchManagerCloudMember(false);
            setIsFullAccessCloudMember(false);
            void tryAutoBindFromDirectory();
          }
        } else {
          hasApproved = false;
          setIsMsaFsaCloudDelegate(false);
          setIsBranchManagerCloudMember(false);
          setIsFullAccessCloudMember(false);
          void tryAutoBindFromDirectory();
        }
        recomputeStatus();
      },
      (error) => {
        handleFirestoreError(
          error,
          OperationType.GET,
          `approvedMembers/${cloudUser.uid}`
        );
      }
    );

    const unsubReq = onSnapshot(
      doc(db, 'accessRequests', cloudUser.uid),
      (snap) => {
        if (snap.exists()) {
          latestRequest = snap.data() as CloudAccessRequestDoc;
        } else {
          latestRequest = null;
        }
        recomputeStatus();
      },
      (error) => {
        handleFirestoreError(
          error,
          OperationType.GET,
          `accessRequests/${cloudUser.uid}`
        );
      }
    );

    return () => {
      unsubMember();
      unsubReq();
    };
  }, [cloudUser, isCloudAdmin]);

  const isPrimaryBootstrapAdmin = Boolean(
    cloudUser &&
      cloudUser.email?.trim().toLowerCase() ===
        BOOTSTRAP_ADMIN_EMAIL.toLowerCase() &&
      cloudUser.emailVerified === true
  );
  const isCloudManagerCapable = Boolean(
    cloudUser &&
      !isTamuProfile(profile) &&
      (cloudAccessStatus === 'ADMIN' ||
        (cloudAccessStatus === 'APPROVED' &&
          (isMsaFsaCloudDelegate || isBranchManagerCloudMember)))
  );
  const isTamuCloudMember = Boolean(
    cloudUser &&
      cloudAccessStatus === 'APPROVED' &&
      isTamuProfile(profile)
  );
  const isPrimaryOwner = cloudUser
    ? isPrimaryBootstrapAdmin
    : !isTamuProfile(profile) &&
      !isMsaOrFsaProfile(profile) &&
      !isAsmenProfile(profile) &&
      normalizeNikText(profile.nik) === normalizeNikText(ownerConfig.nik);

  // 3. Branch Data Real-Time Sync (Admin, MSA/FSA Delegate & Approved Members)
  useEffect(() => {
    const canReadBranch =
      cloudUser &&
      (cloudAccessStatus === 'ADMIN' || cloudAccessStatus === 'APPROVED');
    if (!canReadBranch) return;

    const unsubs: (() => void)[] = [];

    // a. branchConfig/main dikelola oleh listener real-time terpadu bersama admState/checklist & completionLogs di bawah (mendukung Google Auth + Kode Akses + Force Pull & reconnect)

    // b. branchSheets/* (all 7 sheets via explicit get listeners)
    (
      Object.entries(SHEET_DOC_ID_MAP) as [keyof ExcelSheetsMap, string][]
    ).forEach(([sheetKey, docId]) => {
      unsubs.push(
        onSnapshot(
          doc(db, 'branchSheets', docId),
          (snap) => {
            if (
              hasUnsharedExcelDraftRef.current &&
              canKeepLocalDraftRef.current
            ) {
              return;
            }
            if (!snap.exists()) {
              setExcelData((prev) => {
                const nextSheets: ExcelSheetsMap = {
                  ...prev.sheets,
                  [sheetKey]: [],
                };
                const allEmpty = Object.values(nextSheets).every(
                  (arr) => !Array.isArray(arr) || arr.length === 0
                );
                return {
                  ...prev,
                  ...(allEmpty
                    ? {
                        fileName: '',
                        uploadedAt: '',
                        shareRevision: 0,
                        sharedAtLabel: '',
                        sharedByName: '',
                      }
                    : {}),
                  sheets: nextSheets,
                };
              });
              return;
            }
            const data = snap.data();
            const rows = Array.isArray(data.rows) ? data.rows : [];
            setExcelData((prev) => ({
              ...prev,
              fileName:
                typeof data.fileName === 'string' && data.fileName
                  ? data.fileName
                  : prev.fileName,
              uploadedAt:
                typeof data.uploadedAtLabel === 'string' &&
                data.uploadedAtLabel
                  ? data.uploadedAtLabel
                  : prev.uploadedAt,
              sheets: {
                ...prev.sheets,
                [sheetKey]:
                  sheetKey === 'BULANAN' || sheetKey === 'TAHUNAN'
                    ? (rows as RekapRow[])
                    : (rows as GenericSheetRow[]),
              },
            }));
          },
          (error) => {
            handleFirestoreError(
              error,
              OperationType.GET,
              `branchSheets/${docId}`
            );
          }
        )
      );
    });

    // c. admState/checklist & d. completionLogs dikelola oleh listener real-time khusus di bawah (mendukung Google Auth + Kode Akses + auto-reconnect PWA)

    // e. Manager & MSA/FSA collections: approvedMembers, accessRequests, staffDirectory, branchAccess, staffEmailClaims
    if (isCloudManagerCapable) {
      unsubs.push(
        onSnapshot(
          query(
            collection(db, 'approvedMembers'),
            where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
          ),
          (snap) => {
            const list = snap.docs.map(
              (d) => d.data() as CloudApprovedMemberDoc
            );
            list.sort((a, b) => a.name.localeCompare(b.name));

            const isRealLogin = (val?: string) => {
              const v = String(val || '').trim();
              return Boolean(
                v &&
                  v !== '-' &&
                  v !== 'Baru Disetujui' &&
                  !v.startsWith('Terdaftar')
              );
            };

            if (cloudMembersInitializedRef.current) {
              list.forEach((m) => {
                const prevLogin = prevCloudLoginsRef.current[m.uid];
                if (isRealLogin(m.lastLogin) && prevLogin !== m.lastLogin) {
                  showToast(
                    'NIK Staf Sudah Login',
                    `${m.name} (NIK: ${m.nik || '-'}) sudah login pada ${m.lastLogin}.`,
                    'info'
                  );
                }
              });
            }

            const nextLoginMap: Record<string, string> = {};
            list.forEach((m) => {
              nextLoginMap[m.uid] = m.lastLogin || '';
            });
            prevCloudLoginsRef.current = nextLoginMap;
            cloudMembersInitializedRef.current = true;

            setCloudMembers(list);
          },
          (error) => {
            handleFirestoreError(error, OperationType.LIST, 'approvedMembers');
          }
        )
      );

      unsubs.push(
        onSnapshot(
          query(
            collection(db, 'accessRequests'),
            where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
          ),
          (snap) => {
            const list = snap.docs.map(
              (d) => d.data() as CloudAccessRequestDoc
            );
            list.sort(
              (a, b) => timestampToMs(b.createdAt) - timestampToMs(a.createdAt)
            );
            setCloudRequests(list);
          },
          (error) => {
            handleFirestoreError(error, OperationType.LIST, 'accessRequests');
          }
        )
      );

      unsubs.push(
        onSnapshot(
          query(
            collection(db, 'staffDirectory'),
            where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
          ),
          (snap) => {
            const dirList = snap.docs.map(
              (d) => d.data() as CloudStaffDirectoryDoc
            );
            const activeOwner = ownerConfigRef.current;
            const ownerNorm = normalizeNikText(activeOwner.nik);
            const cloudNonOwner = dirList.filter(
              (d) => !d.isOwner && normalizeNikText(d.nik) !== ownerNorm
            );
            setCloudBoundDirNiks(
              cloudNonOwner
                .filter((d) => Boolean(String(d.boundUid || '').trim()))
                .map((d) => normalizeNikText(d.nik))
                .filter(Boolean)
            );

            if (!staffDirectoryBootstrappedRef.current) {
              staffDirectoryBootstrappedRef.current = true;
              const cloudNikSet = new Set(
                cloudNonOwner.map((d) => normalizeNikText(d.nik))
              );
              const toUpload = staffListRef.current.filter((st) => {
                const norm = normalizeNikText(st.nik);
                return (
                  norm &&
                  !st.isOwner &&
                  norm !== ownerNorm &&
                  !cloudNikSet.has(norm)
                );
              });
              toUpload.forEach((st) => {
                void upsertStaffDirectoryInCloud({
                  nik: st.nik,
                  name: st.name,
                  position: st.position,
                  accessMode: st.accessMode || 'SELECTED',
                  assignedStaff: st.assignedStaff || st.name,
                  savedSession: st.savedSession !== false,
                  isOwner: false,
                  email: st.email || '',
                }).catch((err) => console.error(err));
              });
              if (cloudNonOwner.length === 0 && toUpload.length > 0) {
                return;
              }
            }

            setStaffList((prev) => {
              const existingOwner = prev.find(
                (st) => st.isOwner || normalizeNikText(st.nik) === ownerNorm
              );
              const ownerRow: StaffMember = existingOwner || {
                nik: activeOwner.nik,
                name: activeOwner.name.toUpperCase(),
                position: 'MANAGER CABANG',
                team: 'MANAGER CABANG',
                isOwner: true,
                accessMode: 'FULL',
                assignedStaff: 'ALL',
                savedSession: true,
                passwordResetAt: '-',
                device: 'Perangkat Manajer / Cabang',
                lastLogin: 'Terdaftar (Belum Login)',
              };

              const prevByNik = new Map<string, StaffMember>();
              prev.forEach((st) => {
                const norm = normalizeNikText(st.nik);
                if (norm) prevByNik.set(norm, st);
              });

              const sortedCloud = [...cloudNonOwner].sort((a, b) =>
                a.name.localeCompare(b.name)
              );
              const mergedNonOwner: StaffMember[] = sortedCloud.map((d) => {
                const prevRow = prevByNik.get(normalizeNikText(d.nik));
                return {
                  nik: d.nik,
                  name: d.name,
                  position: d.position || 'STAF LAPANG',
                  team: d.position || 'STAF LAPANG',
                  accessMode: d.accessMode || 'SELECTED',
                  assignedStaff:
                    d.accessMode === 'FULL'
                      ? 'ALL'
                      : d.assignedStaff || d.name,
                  savedSession: d.savedSession !== false,
                  passwordResetAt: prevRow?.passwordResetAt ?? '-',
                  device:
                    prevRow?.device ||
                    (d.email
                      ? 'Perangkat Terdaftar'
                      : 'Menunggu Pendaftaran Staf'),
                  lastLogin: prevRow?.lastLogin || 'Terdaftar (Belum Login)',
                  email: d.email || prevRow?.email || '',
                  notifyAppUpdates: prevRow?.notifyAppUpdates,
                };
              });

              return [ownerRow, ...mergedNonOwner];
            });
          },
          (error) => {
            handleFirestoreError(error, OperationType.LIST, 'staffDirectory');
          }
        )
      );

      // branchAccess/secret (Kode Akses aktif)
      unsubs.push(
        onSnapshot(
          doc(db, 'branchAccess', 'secret'),
          (snap) => {
            if (snap.exists()) {
              const code = normalizeAccessCode(
                String(snap.data()?.accessCode || '')
              );
              if (code.length >= 3) {
                setBranchAccessCode(code);
              }
              return;
            }
            if (isPrimaryBootstrapAdmin && !accessCodeBootstrappedRef.current) {
              accessCodeBootstrappedRef.current = true;
              void saveAccessCodeToCloud({
                uid: cloudUser.uid,
                nextCode: branchAccessCodeRef.current || DEFAULT_ACCESS_CODE,
                ownerEmail: BOOTSTRAP_ADMIN_EMAIL,
              }).catch((err) => console.error(err));
            }
          },
          (error) => {
            handleFirestoreError(error, OperationType.GET, 'branchAccess/secret');
          }
        )
      );

      // Ensure active Owner is indexed in staffDirectory & staffLoginIndex (Bootstrap Admin only)
      if (isPrimaryBootstrapAdmin && !ownerDirectoryBootstrappedRef.current) {
        ownerDirectoryBootstrappedRef.current = true;
        const activeOwner = ownerConfigRef.current;
        void upsertStaffDirectoryInCloud({
          nik: activeOwner.nik,
          name: activeOwner.name,
          position: 'MANAGER CABANG',
          accessMode: 'FULL',
          assignedStaff: 'ALL',
          savedSession: true,
          isOwner: true,
          email: BOOTSTRAP_ADMIN_EMAIL,
          ownerEmail: BOOTSTRAP_ADMIN_EMAIL,
        }).catch((err) => console.error(err));
      }

      // staffEmailClaims (simpan email staf yang login via Kode Akses ke profil staf)
      unsubs.push(
        onSnapshot(
          query(
            collection(db, 'staffEmailClaims'),
            where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
          ),
          (snap) => {
            snap.docs.forEach((d) => {
              const claim = d.data() as CloudStaffEmailClaimDoc;
              if (!claim?.staffDirId || !claim?.email) return;
              if (
                claim.email.trim().toLowerCase() ===
                BOOTSTRAP_ADMIN_EMAIL.toLowerCase()
              ) {
                return;
              }

              void updateStaffDirectoryEmailByAdmin({
                staffDirId: claim.staffDirId,
                email: claim.email,
              }).then(() => deleteStaffEmailClaimInCloud(d.id));

              setStaffList((prev) =>
                prev.map((st) => {
                  if (!st.nik) return st;
                  if (getStaffDirectoryDocId(st.nik) === claim.staffDirId) {
                    return {
                      ...st,
                      email: claim.email,
                      device: claim.device || st.device,
                      lastLogin: claim.lastLogin || st.lastLogin,
                    };
                  }
                  return st;
                })
              );
            });
          },
          (error) => {
            handleFirestoreError(error, OperationType.LIST, 'staffEmailClaims');
          }
        )
      );
    }

    // f. staffTargets (Drafts milik sendiri + Terkirim ke Manajer)
    let ownTargetsCache: StaffTargetReport[] = [];
    let sentTargetsCache: StaffTargetReport[] = [];

    const mergeAndSetTargets = () => {
      const byId = new Map<string, StaffTargetReport>();
      for (const item of sentTargetsCache) byId.set(item.id, item);
      for (const item of ownTargetsCache) byId.set(item.id, item);
      const merged = Array.from(byId.values());
      merged.sort((a, b) => (b.createdAtMs || 0) - (a.createdAtMs || 0));
      setStaffTargets(merged);
    };

    const sanitizeParItems = (
      items: unknown
    ): ParEstimationEntry[] | undefined => {
      if (!Array.isArray(items)) return undefined;
      const cleaned: ParEstimationEntry[] = [];
      for (const item of items) {
        if (!item || typeof item !== 'object') continue;
        const obj = item as Record<string, unknown>;
        cleaned.push({
          namaAnggota: String(obj.namaAnggota ?? ''),
          center: String(obj.center ?? ''),
          outstanding: String(obj.outstanding ?? ''),
          keterangan: String(obj.keterangan ?? ''),
        });
      }
      return cleaned;
    };

    const mapTargetDoc = (d: {
      id: string;
      data: () => Record<string, unknown>;
    }): StaffTargetReport => {
      const raw = d.data();
      let ms = timestampToMs(raw.createdAt);
      if (!ms) {
        const idMatch = String(raw.id || d.id).match(/^tgt_(\d+)_/);
        if (idMatch) ms = Number(idMatch[1]) || Date.now();
      }
      const createdAtLabel = ms
        ? new Date(ms).toLocaleDateString('id-ID', {
            day: '2-digit',
            month: 'short',
            year: 'numeric',
          }) +
          ', ' +
          new Date(ms).toLocaleTimeString('id-ID', {
            hour: '2-digit',
            minute: '2-digit',
          })
        : '-';
      const parNaikItems = sanitizeParItems(raw.parNaikItems);
      const parTurunItems = sanitizeParItems(raw.parTurunItems);
      return {
        id: String(raw.id || d.id),
        createdByUid: String(raw.createdByUid || ''),
        staffName: String(raw.staffName || 'STAF'),
        staffNik: String(raw.staffNik || '-'),
        am: String(raw.am || '0'),
        ak: String(raw.ak || '0'),
        monitoring: String(raw.monitoring || '0'),
        tpk: String(raw.tpk || '0'),
        tpkOs: String(raw.tpkOs || '0'),
        parNaikAgt: String(raw.parNaikAgt || '0'),
        parNaikOs: String(raw.parNaikOs || '0'),
        ...(parNaikItems ? { parNaikItems } : {}),
        parTurunAgt: String(raw.parTurunAgt || '0'),
        parTurunOs: String(raw.parTurunOs || '0'),
        ...(parTurunItems ? { parTurunItems } : {}),
        netParAgt: String(raw.netParAgt || '0'),
        netParOs: String(raw.netParOs || '0'),
        hiddenFromStaff: Boolean(raw.hiddenFromStaff),
        ...(parseValidWeekSlot(raw.weekSlot)
          ? { weekSlot: parseValidWeekSlot(raw.weekSlot)! }
          : {}),
        ...(typeof raw.weekMonthKey === 'string' && raw.weekMonthKey.trim()
          ? { weekMonthKey: raw.weekMonthKey.trim() }
          : {}),
        ...(typeof raw.weekRangeLabel === 'string' && raw.weekRangeLabel.trim()
          ? { weekRangeLabel: raw.weekRangeLabel.trim() }
          : {}),
        ...(typeof raw.targetDate === 'string' &&
        /^\d{4}-\d{2}-\d{2}$/.test(raw.targetDate.trim())
          ? { targetDate: raw.targetDate.trim() }
          : {}),
        rencanaTarget: String(raw.rencanaTarget || '-'),
        status: raw.status === 'SENT' ? 'SENT' : 'DRAFT',
        sentAtLabel: String(raw.sentAtLabel || ''),
        createdAtLabel,
        createdAtMs: ms,
      };
    };

    unsubs.push(
      onSnapshot(
        query(
          collection(db, 'staffTargets'),
          where('createdByUid', '==', cloudUser.uid)
        ),
        (snap) => {
          ownTargetsCache = snap.docs.map(mapTargetDoc);
          mergeAndSetTargets();
        },
        (error) => {
          handleFirestoreError(error, OperationType.LIST, 'staffTargets');
        }
      )
    );

    if (isCloudManagerCapable || isTamuCloudMember || isFullAccessCloudMember) {
      unsubs.push(
        onSnapshot(
          query(
            collection(db, 'staffTargets'),
            where('sentToAdminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
          ),
          (snap) => {
            sentTargetsCache = snap.docs.map(mapTargetDoc);
            mergeAndSetTargets();
          },
          (error) => {
            handleFirestoreError(error, OperationType.LIST, 'staffTargets');
          }
        )
      );
    }

    // g. staffMissions (Misi & Arahan Khusus Manajer Tab Tahunan)
    unsubs.push(
      onSnapshot(
        collection(db, 'staffMissions'),
        (snap) => {
          const nextMap: Record<string, StaffMissionBoard> = {};
          snap.docs.forEach((d) => {
            const raw = d.data();
            const staffName = String(raw.staffName || '').trim();
            if (!staffName) return;
            const docId = String(raw.id || d.id);
            const rawList = Array.isArray(raw.missions) ? raw.missions : [];
            const missions: StaffMissionItem[] = rawList.map(
              (m: Record<string, unknown>, idx: number) => ({
                id: String(m?.id || `m_${idx}`),
                text: String(m?.text || ''),
                completed: Boolean(m?.completed),
                createdAtLabel: String(m?.createdAtLabel || '-'),
              })
            );
            nextMap[docId] = {
              id: docId,
              staffName,
              missions,
              updatedAtMs: timestampToMs(raw.updatedAt) || Date.now(),
            };
          });
          setStaffMissions(nextMap);
        },
        (error) => {
          handleFirestoreError(error, OperationType.LIST, 'staffMissions');
        }
      )
    );

    return () => {
      cloudMembersInitializedRef.current = false;
      staffDirectoryBootstrappedRef.current = false;
      accessCodeBootstrappedRef.current = false;
      ownerDirectoryBootstrappedRef.current = false;
      prevCloudLoginsRef.current = {};
      unsubs.forEach((fn) => fn());
    };
  }, [
    cloudUser,
    cloudAccessStatus,
    isCloudManagerCapable,
    isTamuCloudMember,
    isFullAccessCloudMember,
    isPrimaryBootstrapAdmin,
    showToast,
  ]);

  const isManagerOrAdminForAdmSync = useMemo(
    () =>
      isCloudManagerCapable ||
      isManagerOrAdminProfile(profile, cloudAccessStatus),
    [isCloudManagerCapable, profile, cloudAccessStatus]
  );

  // 3a. Ensure Firebase Auth session for logged-in Kode Akses users & clean up debounce timers
  useEffect(() => {
    if (isLoggedOut || activeSyncAuthUid) return;
    let cancelled = false;
    void ensureFirebaseAuth().then((u) => {
      if (!cancelled && u?.uid) {
        setActiveSyncAuthUid(u.uid);
      }
    });
    return () => {
      cancelled = true;
    };
  }, [isLoggedOut, activeSyncAuthUid]);

  useEffect(() => {
    const timersRef = admNoteDebounceTimersRef;
    return () => {
      Object.values(timersRef.current).forEach((id) => window.clearTimeout(id));
      timersRef.current = {};
    };
  }, []);

  const applyBranchConfigData = useCallback(
    (data: Record<string, unknown>, currentUid?: string | null) => {
      if (Array.isArray(data.branchNotes)) {
        setBranchNotes(data.branchNotes as string[]);
      }
      if (data.marginTables && typeof data.marginTables === 'object') {
        setMarginTables(data.marginTables as MarginTables);
      }
      if (typeof data.notificationSound === 'string') {
        const syncedSound = normalizeNotificationSound(data.notificationSound);
        setNotificationSettings((prev) =>
          prev.sound === syncedSound ? prev : { ...prev, sound: syncedSound }
        );
      }
      if (data.parThresholds && typeof data.parThresholds === 'object') {
        setParThresholds(
          sanitizeParThresholds(
            data.parThresholds as Partial<ParThresholdsConfig>
          )
        );
      }
      if (
        data.tableCustomizations &&
        typeof data.tableCustomizations === 'object'
      ) {
        setTableCustomizations(
          sanitizeTableCustomizations(
            data.tableCustomizations as Record<
              string,
              Partial<TableCustomizationEntry>
            >
          )
        );
      }
      if (
        data.customObrolanScripts &&
        typeof data.customObrolanScripts === 'object' &&
        !hasPendingCustomObrolanScriptsSync()
      ) {
        const syncedScripts = sanitizeCustomObrolanScripts(
          data.customObrolanScripts as Record<string, unknown>
        );
        customObrolanScriptsRef.current = syncedScripts;
        setCustomObrolanScripts(syncedScripts);
        try {
          localStorage.setItem(
            CUSTOM_OBROLAN_SCRIPTS_STORAGE_KEY,
            JSON.stringify(syncedScripts)
          );
        } catch {
          // ignore localStorage write error
        }
      }
      if (
        data.staffAccessOverrides &&
        typeof data.staffAccessOverrides === 'object'
      ) {
        const syncedOverrides = sanitizeStaffAccessOverrides(
          data.staffAccessOverrides as Record<string, unknown>
        );
        staffAccessOverridesRef.current = syncedOverrides;
        setStaffAccessOverrides(syncedOverrides);
        try {
          localStorage.setItem(
            STAFF_ACCESS_OVERRIDES_STORAGE_KEY,
            JSON.stringify(syncedOverrides)
          );
        } catch {
          // ignore localStorage write error
        }
        const ownerNorm = normalizeNikText(ownerConfigRef.current.nik);
        setStaffList((prev) =>
          prev.map((st) => {
            const isAutoFull =
              Boolean(st.isOwner) ||
              (st.nik && normalizeNikText(st.nik) === ownerNorm) ||
              isManagerTitlePosition(st.position) ||
              isAsmenPosition(st.position) ||
              isMsaOrFsaPosition(st.position) ||
              isTamuPosition(st.position);
            if (isAutoFull) return st;
            const overrideMode = resolveStaffAccessOverride(
              syncedOverrides,
              st.nik,
              st.name
            );
            if (!overrideMode || overrideMode === st.accessMode) return st;
            return {
              ...st,
              accessMode: overrideMode,
              assignedStaff: overrideMode === 'FULL' ? 'ALL' : st.name,
            };
          })
        );
        const curProf = profileRef.current;
        if (
          !isLoggedOutRef.current &&
          !curProf.isLocalPreview &&
          !isAutoFullRoleOrOwnerProfile(curProf, ownerConfigRef.current.nik)
        ) {
          const overrideMode = resolveStaffAccessOverride(
            syncedOverrides,
            curProf.nik,
            curProf.name
          );
          if (overrideMode) {
            const nextAssigned =
              overrideMode === 'FULL' ? 'ALL' : curProf.name;
            const basePos = curProf.position || 'STAF LAPANG';
            const nextRole =
              overrideMode === 'FULL' ? `${basePos} (Akses Full)` : basePos;
            if (
              curProf.accessMode !== overrideMode ||
              curProf.assignedStaff !== nextAssigned
            ) {
              setProfile((prev) => ({
                ...prev,
                accessMode: overrideMode,
                assignedStaff: nextAssigned,
                role: nextRole,
              }));
            }
          }
        }
      }
      const incomingShareRev =
        typeof data.shareRevision === 'number'
          ? data.shareRevision
          : undefined;
      const incomingSharedAt =
        typeof data.sharedAtLabel === 'string'
          ? data.sharedAtLabel
          : undefined;
      const incomingSharedBy =
        typeof data.sharedByName === 'string' ? data.sharedByName : undefined;

      const incomingFileName =
        typeof data.fileName === 'string' ? data.fileName : undefined;
      const isFileCleared = incomingFileName === '';

      lastPublishedExcelMetaRef.current = {
        fileName: isFileCleared
          ? ''
          : incomingFileName ?? lastPublishedExcelMetaRef.current.fileName,
        uploadedAt: isFileCleared
          ? ''
          : typeof data.uploadedAt === 'string'
          ? data.uploadedAt
          : lastPublishedExcelMetaRef.current.uploadedAt,
        shareRevision: isFileCleared
          ? 0
          : incomingShareRev ?? lastPublishedExcelMetaRef.current.shareRevision,
        sharedAtLabel: isFileCleared
          ? ''
          : incomingSharedAt ?? lastPublishedExcelMetaRef.current.sharedAtLabel,
        sharedByName: isFileCleared
          ? ''
          : incomingSharedBy ?? lastPublishedExcelMetaRef.current.sharedByName,
        lastUpdate: isFileCleared
          ? ''
          : typeof data.lastUpdate === 'string'
          ? data.lastUpdate
          : lastPublishedExcelMetaRef.current.lastUpdate,
      };

      const preserveLocalDraft =
        hasUnsharedExcelDraftRef.current && canKeepLocalDraftRef.current;

      if (!canKeepLocalDraftRef.current && hasUnsharedExcelDraftRef.current) {
        hasUnsharedExcelDraftRef.current = false;
        try {
          localStorage.removeItem(UNSHARED_EXCEL_DRAFT_STORAGE_KEY);
        } catch {
          // ignore storage errors
        }
      }

      if (preserveLocalDraft) {
        setProfile((prev) => ({
          ...prev,
          motivation:
            typeof data.motivation === 'string'
              ? data.motivation
              : prev.motivation,
        }));
        return;
      }

      if (data.lainLainRange && typeof data.lainLainRange === 'object') {
        setLainLainRange(
          sanitizeLainLainRange(
            data.lainLainRange as Partial<LainLainRangeConfig>
          )
        );
      }

      if (
        data.monitoringColumns &&
        typeof data.monitoringColumns === 'object'
      ) {
        setMonitoringColumns(
          sanitizeMonitoringColumns(
            data.monitoringColumns as Partial<MonitoringColumnsConfig>
          )
        );
      }

      if (data.parColumns && typeof data.parColumns === 'object') {
        setParColumns(
          sanitizeParColumns(data.parColumns as Partial<ParColumnsConfig>)
        );
      }

      if (data.pencairanColumns && typeof data.pencairanColumns === 'object') {
        setPencairanColumns(
          sanitizePencairanColumns(
            data.pencairanColumns as Partial<PencairanColumnsConfig>
          )
        );
      }

      if (data.bulananConfig && typeof data.bulananConfig === 'object') {
        setBulananConfig(
          sanitizeRekapSheetConfig(
            data.bulananConfig as Partial<RekapSheetConfig>
          )
        );
      }

      if (data.tahunanConfig && typeof data.tahunanConfig === 'object') {
        setTahunanConfig(
          sanitizeRekapSheetConfig(
            data.tahunanConfig as Partial<RekapSheetConfig>
          )
        );
      }

      setExcelData((prev) => ({
        ...prev,
        fileName:
          incomingFileName !== undefined ? incomingFileName : prev.fileName,
        uploadedAt: isFileCleared
          ? ''
          : typeof data.uploadedAt === 'string'
          ? data.uploadedAt
          : prev.uploadedAt,
        shareRevision: isFileCleared
          ? 0
          : incomingShareRev ?? prev.shareRevision,
        sharedAtLabel: isFileCleared
          ? ''
          : incomingSharedAt ?? prev.sharedAtLabel,
        sharedByName: isFileCleared
          ? ''
          : incomingSharedBy ?? prev.sharedByName,
      }));
      setProfile((prev) => ({
        ...prev,
        motivation:
          typeof data.motivation === 'string'
            ? data.motivation
            : prev.motivation,
        lastUpdate:
          typeof data.lastUpdate === 'string'
            ? data.lastUpdate
            : prev.lastUpdate,
      }));

      if (
        typeof incomingShareRev === 'number' &&
        incomingShareRev > 0 &&
        incomingShareRev > lastSeenShareRevisionRef.current &&
        typeof data.fileName === 'string' &&
        data.fileName.trim() !== ''
      ) {
        lastSeenShareRevisionRef.current = incomingShareRev;
        reminderKeyShownRef.current = '';
        try {
          localStorage.setItem(
            LAST_SHARE_REV_STORAGE_KEY,
            String(incomingShareRev)
          );
        } catch {
          // ignore storage quota errors
        }
        if (currentUid && data.updatedByUid !== currentUid) {
          const fileLabel = data.fileName;
          const timeLabel =
            incomingSharedAt ||
            (typeof data.uploadedAt === 'string' && data.uploadedAt
              ? data.uploadedAt
              : 'baru saja');
          emitRichNotificationRef.current({
            kind: 'info',
            badge: 'PEMBARUAN DATA',
            title: 'Hasil Laporan Baru dari Manajer',
            message: `${fileLabel} dibagikan ${timeLabel}.`,
            tag: `mybranch-share-${incomingShareRev}`,
            actionLabel: 'Lihat Progres',
            targetView: 'progres',
          });
        }
      }
    },
    []
  );

  // 3a-ii. Real-Time Sync Terpadu: Konfigurasi Cabang, ADM, Monitoring & Notifikasi (mendukung Google Auth + Kode Akses + Force Reconnect)
  useEffect(() => {
    if (isLoggedOut || !activeSyncAuthUid) return;

    // Flush any queued offline writes as soon as auth & listener are active
    void flushAdmSyncQueue().then((res) => {
      setPendingAdmSyncCount(res.remainingCount);
      if (res.flushedCount > 0) {
        recordLastSyncTime();
      }
    });

    const unsubBranchConfig = onSnapshot(
      doc(db, 'branchConfig', 'main'),
      (snap) => {
        if (!snap.exists()) return;
        applyBranchConfigData(
          snap.data() as Record<string, unknown>,
          activeSyncAuthUid
        );
      },
      (error) => {
        console.warn('[BranchConfig Real-Time Sync Error]', error);
      }
    );

    const unsubAdm = onSnapshot(
      doc(db, 'admState', 'checklist'),
      (snap) => {
        const pendingLocal = getPendingAdmEntriesMap();
        const serverItems =
          snap.exists() &&
          snap.data().items &&
          typeof snap.data().items === 'object'
            ? (snap.data().items as AdmChecklistMap)
            : {};
        setAdmChecklist((prev) => {
          const merged: AdmChecklistMap = {
            ...serverItems,
            ...pendingLocal,
          };
          // Pertahankan catatan ketikan lokal yang belum di-upload agar tidak terhapus saat sinkron
          for (const [k, prevEntry] of Object.entries(prev)) {
            const hasLocalDraft = Boolean(admLocalDraftsRef.current[k]);
            if (
              !merged[k] &&
              (hasLocalDraft || (!prevEntry.done && prevEntry.note.trim() !== ''))
            ) {
              merged[k] = prevEntry;
            }
          }
          return merged;
        });
      },
      (error) => {
        console.warn('[ADM Real-Time Sync Error]', error);
      }
    );

    const logsQuery = isManagerOrAdminForAdmSync
      ? query(
          collection(db, 'completionLogs'),
          where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL),
          limit(250)
        )
      : query(
          collection(db, 'completionLogs'),
          where('createdByUid', '==', activeSyncAuthUid),
          limit(200)
        );

    const unsubLogs = onSnapshot(
      logsQuery,
      (snap) => {
        const parsed: CloudCompletionLogEntry[] = snap.docs.map((d, idx) => {
          const raw = d.data();
          const createdAtMs = timestampToMs(raw.createdAt);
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
        parsed.sort((a, b) => b.createdAtMs - a.createdAtMs);
        setCloudLogsMeta(parsed);
        setAdminNotifications(parsed.map((p) => p.notification));
      },
      (error) => {
        console.warn('[CompletionLogs Real-Time Sync Error]', error);
      }
    );

    // Hydrate ringan riwayat penyelesaian monitoring (1x baca per sesi) untuk Auto-Carryover
    void fetchMonitoringCompletedRegistryFromCloud().then((remoteRegistry) => {
      if (Object.keys(remoteRegistry).length > 0) {
        setMonitoringCompletedMap((prev) => ({ ...prev, ...remoteRegistry }));
      }
    });

    return () => {
      unsubBranchConfig();
      unsubAdm();
      unsubLogs();
    };
  }, [
    isLoggedOut,
    activeSyncAuthUid,
    isManagerOrAdminForAdmSync,
    admSyncEpoch,
    applyBranchConfigData,
    recordLastSyncTime,
  ]);

  // 3a-iii. Auto-Reconnect Listener & Flush Retry Queue saat aplikasi kembali aktif (visibilitychange / online)
  useEffect(() => {
    if (isLoggedOut) return;

    const handleReconnect = async (reason: 'visibility' | 'online') => {
      if (reason === 'visibility' && document.visibilityState !== 'visible') {
        return;
      }
      if (typeof navigator !== 'undefined' && !navigator.onLine) {
        return;
      }
      const now = Date.now();
      if (reason !== 'online' && now - lastAutoReconnectAtRef.current < 3000) {
        return;
      }
      lastAutoReconnectAtRef.current = now;

      try {
        const authUser = await ensureFirebaseAuth({
          forceRefreshToken: reason === 'online',
        });
        if (authUser?.uid) {
          setActiveSyncAuthUid((prev) =>
            prev === authUser.uid ? prev : authUser.uid
          );
        }
        const flushRes = await flushAdmSyncQueue();
        setPendingAdmSyncCount(flushRes.remainingCount);
        if (flushRes.flushedCount > 0) {
          recordLastSyncTime();
          showToast(
            'Sinkronisasi Berhasil',
            `${flushRes.flushedCount} perubahan tertunda berhasil dikirim ke server.`,
            'success'
          );
        }
      } catch (err) {
        console.warn('[Auto-Reconnect Sync]', err);
      } finally {
        setAdmSyncEpoch((prev) => prev + 1);
      }
    };

    const onVisibilityChange = () => {
      void handleReconnect('visibility');
    };
    const onOnline = () => {
      void handleReconnect('online');
    };

    document.addEventListener('visibilitychange', onVisibilityChange);
    window.addEventListener('online', onOnline);
    return () => {
      document.removeEventListener('visibilitychange', onVisibilityChange);
      window.removeEventListener('online', onOnline);
    };
  }, [isLoggedOut, showToast, recordLastSyncTime]);

  const handleManualAdmSync = useCallback(async () => {
    if (isManualAdmSyncing) return;

    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      showToast(
        'Singkronisasi Gagal',
        'Singkronisasi gagal. Pastikan koneksi internet stabil lalu coba lagi.',
        'warning'
      );
      return;
    }

    setIsManualAdmSyncing(true);
    try {
      // Langkah 1 — Segarkan Sesi Firebase Auth Tanpa Logout (getIdToken(true) / signInAnonymously)
      const authUser = await ensureFirebaseAuth({
        forceRefreshToken: true,
        allowAnonymous: true,
      });
      if (!authUser?.uid) {
        throw Object.assign(
          new Error('Sesi Firebase Auth belum aktif.'),
          { code: 'auth/unauthenticated' }
        );
      }
      setActiveSyncAuthUid(authUser.uid);

      // Langkah 2 — Kirim Ulang Data Lokal Tertunda (Push) dengan deep sanitize & setDoc merge: true
      const flushRes = await flushAdmSyncQueue();
      setPendingAdmSyncCount(flushRes.remainingCount);

      // Langkah 3 — Tarik Paksa Data Terbaru dari Server (Force Pull: ADM, Monitoring, Konfigurasi Cabang, Notifikasi)
      // Draf lokal di admLocalDrafts TIDAK dihapus atau ditimpa saat Segarkan ditekan
      const latest = await fetchLatestAdmAndLogsFromCloud({
        isManagerOrAdmin: isManagerOrAdminForAdmSync,
      });
      const pendingLocal = getPendingAdmEntriesMap();
      if (latest.admItems) {
        setAdmChecklist((prev) => {
          const merged: AdmChecklistMap = {
            ...latest.admItems!,
            ...pendingLocal,
          };
          for (const [k, prevEntry] of Object.entries(prev)) {
            const hasLocalDraft = Boolean(admLocalDraftsRef.current[k]);
            if (
              !merged[k] &&
              (hasLocalDraft || (!prevEntry.done && prevEntry.note.trim() !== ''))
            ) {
              merged[k] = prevEntry;
            }
          }
          return merged;
        });
      }
      if (latest.branchConfigData) {
        applyBranchConfigData(latest.branchConfigData, authUser.uid);
      }
      setCloudLogsMeta(latest.logs);
      setAdminNotifications(latest.logs.map((entry) => entry.notification));

      // Sambungkan ulang listener onSnapshot agar pembaruan real-time kembali aktif
      setAdmSyncEpoch((prev) => prev + 1);

      if (flushRes.remainingCount > 0 && flushRes.lastErrorSummary) {
        showToast(
          'Singkronisasi Gagal',
          'Singkronisasi gagal. Pastikan koneksi internet stabil lalu coba lagi.',
          'warning'
        );
        return;
      }

      recordLastSyncTime();
      showToast(
        'Singkronisasi Selesai',
        'Singkronisasi selesai · Data & notifikasi terbaru sudah dimuat',
        'success'
      );
    } catch (err) {
      const details = extractFirebaseErrorDetails(err);
      console.error('[Singkronisasi Error]', details, err);
      showToast(
        'Singkronisasi Gagal',
        'Singkronisasi gagal. Pastikan koneksi internet stabil lalu coba lagi.',
        'warning'
      );
    } finally {
      setIsManualAdmSyncing(false);
    }
  }, [
    isManualAdmSyncing,
    isManagerOrAdminForAdmSync,
    applyBranchConfigData,
    recordLastSyncTime,
    showToast,
  ]);

  // 3b. Real-Time Sync: managerAssignedTargets (Manajer/Asmen/Akses Full lihat semua; Staf lihat milik NIK sendiri)
  useEffect(() => {
    const canReadBranch =
      cloudUser &&
      (cloudAccessStatus === 'ADMIN' || cloudAccessStatus === 'APPROVED');
    if (!canReadBranch) return;
    if (!isCloudManagerCapable && isTamuCloudMember) return;

    const canReadAllAssignedTargets =
      isCloudManagerCapable || isFullAccessCloudMember;
    const myNormNik = normalizeNikText(profile.nik);
    if (!canReadAllAssignedTargets && (!myNormNik || myNormNik === '-')) return;

    const targetsQuery = canReadAllAssignedTargets
      ? query(
          collection(db, 'managerAssignedTargets'),
          where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
        )
      : query(
          collection(db, 'managerAssignedTargets'),
          where('normalizedNik', '==', myNormNik)
        );

    const unsub = onSnapshot(
      targetsQuery,
      (snap) => {
        const mapped: ManagerAssignedTarget[] = snap.docs.map((d) => {
          const raw = d.data();
          return {
            id: String(raw.id || d.id),
            staffName: String(raw.staffName || 'STAF'),
            staffNik: String(raw.staffNik || '-'),
            normalizedNik: String(raw.normalizedNik || ''),
            netAnggota: Number(raw.netAnggota) || 0,
            monitoring: Number(raw.monitoring) || 0,
            jumlahTpk: Number(raw.jumlahTpk) || 0,
            nominalTpk: Number(raw.nominalTpk) || 0,
            pu: Number(raw.pu) || 0,
            outstandingPar: Number(raw.outstandingPar) || 0,
            assignedBy: String(raw.assignedBy || 'MANAJER'),
            assignedRole: raw.assignedRole === 'ASMEN' ? 'ASMEN' : 'MANAJER',
            assignedByUid: String(raw.assignedByUid || ''),
            updatedAtLabel: String(raw.updatedAtLabel || ''),
            updatedAtMs: timestampToMs(raw.updatedAt) || Date.now(),
          };
        });
        mapped.sort((a, b) => a.staffName.localeCompare(b.staffName, 'id'));
        setManagerAssignedTargets(mapped);
      },
      (error) => {
        handleFirestoreError(
          error,
          OperationType.LIST,
          'managerAssignedTargets'
        );
      }
    );

    return () => unsub();
  }, [
    cloudUser,
    cloudAccessStatus,
    isCloudManagerCapable,
    isTamuCloudMember,
    isFullAccessCloudMember,
    profile.nik,
  ]);

  // 3c. Reconcile active non-manager staff session with latest staffAccessOverrides / staffList (real-time & reload without logout)
  useEffect(() => {
    if (isLoggedOut) return;
    const curProf = profileRef.current;
    if (curProf.isLocalPreview) return;
    if (isAutoFullRoleOrOwnerProfile(curProf, ownerConfig.nik)) return;

    const overrideMode = resolveStaffAccessOverride(
      staffAccessOverrides,
      curProf.nik,
      curProf.name
    );

    const normProfNik = normalizeNikText(curProf.nik);
    const normProfName = curProf.name.trim().toUpperCase();
    const matchedStaff = staffList.find((st) => {
      if (st.isOwner) return false;
      const sameNik =
        Boolean(normProfNik && normProfNik !== '-') &&
        normalizeNikText(st.nik) === normProfNik;
      const sameName =
        Boolean(normProfName && normProfName !== '-') &&
        st.name.trim().toUpperCase() === normProfName;
      return sameNik || sameName;
    });

    const desiredAccess: 'FULL' | 'SELECTED' | null =
      overrideMode ??
      (matchedStaff
        ? matchedStaff.accessMode === 'FULL'
          ? 'FULL'
          : 'SELECTED'
        : null);

    if (!desiredAccess) return;
    const desiredAssigned = desiredAccess === 'FULL' ? 'ALL' : curProf.name;
    const basePos = curProf.position || 'STAF LAPANG';
    const desiredRole =
      desiredAccess === 'FULL' ? `${basePos} (Akses Full)` : basePos;

    if (
      curProf.accessMode !== desiredAccess ||
      curProf.assignedStaff !== desiredAssigned
    ) {
      setProfile((prev) => ({
        ...prev,
        accessMode: desiredAccess,
        assignedStaff: desiredAssigned,
        role: desiredRole,
      }));
    }
  }, [staffList, staffAccessOverrides, isLoggedOut, ownerConfig.nik]);

  const handleConnectGoogleForLogin = async () => {
    try {
      await signInWithPopup(auth, googleProvider);
      showToast(
        'Akun Google Terhubung',
        'Akun Google terverifikasi. Lengkapi data lainnya dan klik Masuk.'
      );
    } catch (err) {
      console.error('Google Sign-In error:', err);
      showToast(
        'Gagal Menghubungkan Google',
        'Pastikan popup login tidak diblokir browser dan coba lagi.',
        'error'
      );
    }
  };

  const handleLogout = async () => {
    isLoggedOutRef.current = true;
    try {
      localStorage.removeItem(SESSION_STORAGE_KEY);
      localStorage.setItem(LOGGED_OUT_STORAGE_KEY, '1');
      const rawApp = localStorage.getItem(APP_STORAGE_KEY);
      if (rawApp) {
        const parsedApp = JSON.parse(rawApp) as Partial<PersistedState>;
        localStorage.setItem(
          APP_STORAGE_KEY,
          JSON.stringify({
            ...parsedApp,
            profile: { ...DEFAULT_PROFILE, saveSession: false },
          })
        );
      }
    } catch (err) {
      console.warn('Gagal menghapus sesi di localStorage:', err);
    }

    try {
      sessionStorage.clear();
    } catch (err) {
      console.warn('Gagal menghapus sessionStorage:', err);
    }

    try {
      await signOut(auth);
    } catch (err) {
      console.error('Logout signOut error:', err);
    }

    void clearBackgroundSyncConfig();
    reminderKeyShownRef.current = '';
    touchedLoginUidRef.current = null;
    appliedAuthUidRef.current = null;
    autoBoundDirUidRef.current = null;
    setCloudUser(null);
    setFirebaseIdToken('');
    setIsCloudAdmin(false);
    setIsMsaFsaCloudDelegate(false);
    setIsBranchManagerCloudMember(false);
    setIsFullAccessCloudMember(false);
    setPreviewReturnProfile(null);
    previewReturnProfileRef.current = null;
    setCloudAccessStatus('GUEST');
    setProfile({ ...DEFAULT_PROFILE, saveSession: false, isLocalPreview: undefined });
    const freshRoot: AppHistoryState = { ...ROOT_NAV_STATE };
    navStackRef.current = [freshRoot];
    window.history.replaceState(freshRoot, '');
    applyNavState(freshRoot);
    setIsLoggedOut(true);
    showToast(
      'Logout Berhasil',
      'Silakan login kembali untuk masuk ke aplikasi.',
      'info'
    );
  };

  const handleCheckAppUpdate = async () => {
    const activeReg = registeredAccounts.find(
      (acc) => normalizeNikText(acc.nik) === normalizeNikText(profile.nik)
    );
    const notifEmail = activeReg?.email || cloudUser?.email || '';

    if (!navigator.onLine) {
      emitRichNotification({
        kind: 'update',
        badge: 'MODE OFFLINE',
        title: `MY BRANCH Versi ${APP_VERSION}`,
        message:
          'Aplikasi berjalan offline dengan data tersimpan. Sambungkan internet untuk memeriksa pembaruan terbaru.',
        tag: 'mybranch-update-offline',
      });
      return;
    }

    let hasWaitingUpdate = false;
    try {
      if ('serviceWorker' in navigator) {
        const regs = await navigator.serviceWorker.getRegistrations();
        await Promise.all(regs.map((r) => r.update()));
        hasWaitingUpdate = regs.some((r) => Boolean(r.waiting));
      }
      if (!hasWaitingUpdate) {
        const res = await fetch(`/version.json?t=${Date.now()}`, {
          cache: 'no-store',
        });
        if (res.ok) {
          const data = (await res.json()) as { buildId?: string };
          const currentBuildId =
            typeof __APP_BUILD_ID__ !== 'undefined' ? __APP_BUILD_ID__ : '';
          if (data?.buildId && currentBuildId && data.buildId !== currentBuildId) {
            hasWaitingUpdate = true;
            window.dispatchEvent(new Event('pwa-need-refresh'));
          }
        }
      }
    } catch {
      // ignore SW/version update check errors in unsupported previews
    }

    if (hasWaitingUpdate) {
      emitRichNotification({
        kind: 'update',
        badge: 'UPDATE TERSEDIA',
        title: `Pembaruan MY BRANCH v${APP_VERSION}`,
        message: 'Versi terbaru telah tersedia dengan peningkatan performa aplikasi.',
        tag: 'mybranch-sw-update',
        actionLabel: 'Perbarui',
        isUpdateAction: true,
      });
      return;
    }

    emitRichNotification({
      kind: 'update',
      badge: 'UPDATE APLIKASI',
      title: `MY BRANCH Versi ${APP_VERSION} (Terbaru)`,
      message: notifEmail
        ? `Aplikasi sudah versi terbaru (${APP_VERSION}). Notifikasi update aktif ke ${notifEmail}.`
        : `Aplikasi sudah menggunakan versi terbaru (${APP_VERSION}).`,
      tag: 'mybranch-update-check',
    });
  };

  const syncBranchConfigIfAdmin = useCallback(
    async (overrides?: {
      profile?: UserProfile;
      excelData?: ExcelDataState;
      branchNotes?: string[];
      marginTables?: MarginTables;
      notificationSound?: NotificationSettings['sound'];
      lainLainRange?: LainLainRangeConfig;
      monitoringColumns?: MonitoringColumnsConfig;
      parColumns?: ParColumnsConfig;
      pencairanColumns?: PencairanColumnsConfig;
      bulananConfig?: RekapSheetConfig;
      tahunanConfig?: RekapSheetConfig;
      parThresholds?: ParThresholdsConfig;
      tableCustomizations?: TableCustomizationsMap;
      staffAccessOverrides?: StaffAccessOverridesMap;
    }): Promise<{ ok: boolean; localOnly?: boolean; errorSummary?: string }> => {
      if (!cloudUser || !isCloudManagerCapable) {
        return { ok: true, localOnly: true };
      }
      try {
        if (typeof auth.authStateReady === 'function') {
          await auth.authStateReady();
        }
      } catch {
        // ignore authStateReady errors
      }
      const activeAuthUser = auth.currentUser;
      if (!activeAuthUser) {
        return { ok: true, localOnly: true };
      }
      const baseProfile = overrides?.profile || profile;
      const usePublishedMeta =
        hasUnsharedExcelDraftRef.current && !overrides?.excelData;
      const publishedMeta = lastPublishedExcelMetaRef.current;
      const effectiveProfile: UserProfile = usePublishedMeta
        ? { ...baseProfile, lastUpdate: publishedMeta.lastUpdate }
        : baseProfile;
      const effectiveExcelData: ExcelDataState = usePublishedMeta
        ? {
            ...excelData,
            fileName: publishedMeta.fileName,
            uploadedAt: publishedMeta.uploadedAt,
            shareRevision: publishedMeta.shareRevision,
            sharedAtLabel: publishedMeta.sharedAtLabel,
            sharedByName: publishedMeta.sharedByName,
          }
        : overrides?.excelData || excelData;
      const branchProfile: UserProfile = isPrimaryBootstrapAdmin
        ? effectiveProfile
        : {
            ...effectiveProfile,
            name: ownerConfig.name.toUpperCase(),
            idTitle: `${ownerConfig.nik} · Manager Cabang`,
          };
      try {
        await saveBranchConfigToCloud({
          uid: activeAuthUser.uid,
          profile: branchProfile,
          excelData: effectiveExcelData,
          branchNotes: overrides?.branchNotes || branchNotes,
          marginTables: overrides?.marginTables || marginTables,
          notificationSound:
            overrides?.notificationSound ?? notificationSettings.sound,
          lainLainRange: overrides?.lainLainRange || lainLainRange,
          monitoringColumns:
            overrides?.monitoringColumns || monitoringColumns,
          parColumns: overrides?.parColumns || parColumns,
          pencairanColumns: overrides?.pencairanColumns || pencairanColumns,
          bulananConfig: overrides?.bulananConfig || bulananConfig,
          tahunanConfig: overrides?.tahunanConfig || tahunanConfig,
          parThresholds: overrides?.parThresholds || parThresholds,
          tableCustomizations:
            overrides?.tableCustomizations ?? tableCustomizationsRef.current,
          customObrolanScripts: customObrolanScriptsRef.current,
          staffAccessOverrides:
            overrides?.staffAccessOverrides ?? staffAccessOverridesRef.current,
        });
        return { ok: true };
      } catch (err) {
        const details = extractFirebaseErrorDetails(err);
        console.error('[BranchConfig Sync Error]', {
          code: details.code || 'unknown',
          message: details.message,
          path: details.path || 'branchConfig/main',
          uid: activeAuthUser.uid,
          email: activeAuthUser.email,
          error: err,
        });
        const shortDetail =
          details.summary.length > 140
            ? `${details.summary.slice(0, 137)}...`
            : details.summary;
        showToast(
          'Sinkron Cloud Tertunda',
          `Perubahan tersimpan lokal, namun gagal diunggah ke cloud. ${shortDetail}`,
          'warning'
        );
        return { ok: false, errorSummary: shortDetail };
      }
    },
    [
      cloudUser,
      isCloudManagerCapable,
      isPrimaryBootstrapAdmin,
      ownerConfig.name,
      ownerConfig.nik,
      profile,
      excelData,
      branchNotes,
      marginTables,
      notificationSettings.sound,
      lainLainRange,
      monitoringColumns,
      parColumns,
      pencairanColumns,
      bulananConfig,
      tahunanConfig,
      parThresholds,
      tableCustomizations,
      showToast,
    ]
  );

  const handleSaveCustomObrolanScripts = useCallback(
    async (
      nextScripts: CustomObrolanScriptsMap
    ): Promise<{ ok: boolean }> => {
      const sanitized = sanitizeCustomObrolanScripts(nextScripts);
      customObrolanScriptsRef.current = sanitized;
      setCustomObrolanScripts(sanitized);
      try {
        localStorage.setItem(
          CUSTOM_OBROLAN_SCRIPTS_STORAGE_KEY,
          JSON.stringify(sanitized)
        );
      } catch {
        // ignore localStorage write error
      }

      const syncRes = await syncCustomObrolanScriptsWithRetry(sanitized);
      setPendingAdmSyncCount(syncRes.queuedCount);

      if (syncRes.ok) {
        recordLastSyncTime();
        showToast(
          'Berhasil Disimpan',
          'Contoh obrolan berhasil diperbarui',
          'success'
        );
        return { ok: true };
      }

      if (syncRes.offlineQueued) {
        showToast(
          'Tersimpan Lokal (Offline)',
          'Contoh obrolan tersimpan di perangkat dan akan tersinkron otomatis saat koneksi internet kembali.',
          'info'
        );
        return { ok: true };
      }

      const detail = syncRes.errorSummary || 'Menunggu koneksi stabil.';
      const shortDetail =
        detail.length > 140 ? `${detail.slice(0, 137)}...` : detail;
      showToast(
        'Masuk Antrean Sinkron',
        `Contoh obrolan tersimpan lokal & akan otomatis dikirim saat online. ${shortDetail}`,
        'warning'
      );
      return { ok: true };
    },
    [showToast, recordLastSyncTime]
  );

  // Automatic daily Monitoring & ADM reminder popup & sound
  useEffect(() => {
    if (
      isLoggedOut ||
      !notificationSettings.notifyDueReminder ||
      isTamuProfile(profile)
    ) {
      return;
    }
    if (!excelData.fileName) return;

    const hasManagerOrFullAccess =
      isManagerOrAdminProfile(profile, cloudAccessStatus) ||
      profile.accessMode === 'FULL';

    if (
      !hasManagerOrFullAccess &&
      typeof window !== 'undefined' &&
      'Notification' in window &&
      Notification.permission !== 'granted'
    ) {
      return;
    }

    const dailyAlert = getDailyMonitoringAndAdmAlert(
      excelData.sheets,
      admChecklist,
      profile,
      new Date(),
      monitoringColumns,
      parColumns
    );
    if (!dailyAlert.hasItems) return;

    const sessionKey = `${dailyAlert.todayDateKey}|${profile.nik}|${excelData.fileName}|${excelData.uploadedAt}|${excelData.shareRevision || 0}|${dailyAlert.monCount}|${dailyAlert.admCount}`;
    if (reminderKeyShownRef.current === sessionKey) return;

    reminderKeyShownRef.current = sessionKey;
    emitRichNotification({
      kind: 'reminder',
      badge: 'INFO HARIAN',
      title: dailyAlert.title,
      message: dailyAlert.body,
      tag: `mybranch-daily-mon-adm-${dailyAlert.todayDateKey}`,
      actionLabel: 'Cek Sekarang',
      targetView: 'adm',
    });
  }, [
    isLoggedOut,
    notificationSettings.notifyDueReminder,
    excelData.fileName,
    excelData.uploadedAt,
    excelData.shareRevision,
    excelData.sheets,
    admChecklist,
    profile,
    cloudAccessStatus,
    monitoringColumns,
    parColumns,
    emitRichNotification,
  ]);

  // Real-time follow-up notification when Admin returns a monitoring item from bottom verification table
  useEffect(() => {
    if (isLoggedOut || isTamuProfile(profile)) return;
    const monRows = getSheetRowsCaseInsensitive(
      excelData.sheets,
      'DETAIL MONITORING'
    );
    if (monRows.length === 0) return;

    const returnedEntries = Object.entries(admChecklist).filter(
      ([key, val]) =>
        key.startsWith('MON_') &&
        Boolean(val?.returnedByAdmin) &&
        Number(val?.returnedAtMs || 0) > 0
    );
    if (returnedEntries.length === 0) return;

    const rowMap = new Map<
      string,
      { namaAnggota: string; center: string; namaStaf: string }
    >();
    monRows.forEach((r, idx) => {
      const { namaAnggota, center, namaStaf } = getMonitoringRowFields(
        r,
        monitoringColumns
      );
      if (isSummaryRow(namaAnggota)) return;
      const rowKey = `MON_${idx}_${namaAnggota}_${center}`.replace(
        /[^a-zA-Z0-9_]/g,
        '_'
      );
      rowMap.set(rowKey, { namaAnggota, center, namaStaf });
    });

    const staffFilter = getStaffAccessFilter(profile);
    let addedSeen = false;

    returnedEntries.forEach(([rowKey, checkVal]) => {
      const eventKey = `${rowKey}:${checkVal.returnedAtMs}`;
      if (seenMonReturnsRef.current.has(eventKey)) return;
      const rowInfo = rowMap.get(rowKey);
      if (!rowInfo) return;

      seenMonReturnsRef.current.add(eventKey);
      addedSeen = true;

      if (
        staffFilter !== null &&
        matchesStaffFilter(rowInfo.namaStaf, staffFilter)
      ) {
        emitRichNotification({
          kind: 'reminder',
          badge: 'REVISI MONITORING',
          title: `Tindak Lanjut Monitoring — ${rowInfo.namaAnggota}`,
          message: `Ctr ${rowInfo.center || '-'} dikembalikan oleh ${
            checkVal.returnedByName || 'Admin'
          }. Catatan: ${checkVal.adminNote || 'Perlu dilengkapi kembali.'}`,
          tag: `mybranch-mon-return-${rowKey}-${checkVal.returnedAtMs}`,
          actionLabel: 'Buka ADM & Mon',
          targetView: 'adm',
        });
      }
    });

    if (addedSeen) {
      try {
        const recentKeys = Array.from(seenMonReturnsRef.current).slice(-250);
        localStorage.setItem(
          SEEN_MON_RETURNS_STORAGE_KEY,
          JSON.stringify(recentKeys)
        );
      } catch {
        // ignore storage quota errors
      }
    }
  }, [admChecklist, excelData.sheets, profile, isLoggedOut, monitoringColumns, emitRichNotification]);

  const handleNavigate = (view: ViewId) => {
    if (isTamuProfile(profile) && view === 'lainlain') return;
    const curr = navStateRef.current;
    if (view === 'home') {
      if (
        curr.depth > 0 &&
        navStackRef.current[0]?.view === 'home' &&
        !navStackRef.current[0]?.settingsOpen &&
        !navStackRef.current[0]?.progresFullscreen
      ) {
        window.history.go(-curr.depth);
        window.scrollTo({ top: 0, behavior: 'smooth' });
        return;
      }
      if (curr.depth === 0 && curr.view === 'home') {
        if (curr.settingsOpen || curr.progresFullscreen) {
          const cleanRoot: AppHistoryState = { ...ROOT_NAV_STATE };
          navStackRef.current[0] = cleanRoot;
          window.history.replaceState(cleanRoot, '');
          applyNavState(cleanRoot);
        }
        window.scrollTo({ top: 0, behavior: 'smooth' });
        return;
      }
    }

    pushNavState({
      view,
      settingsOpen: false,
      settingsSection: 'menu',
      progresFullscreen: false,
    });
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleOpenSettingsSection = (sec: SettingsSection) => {
    if (isTamuProfile(profile) && !isCloudManagerCapable) return;
    const canOpenRestricted =
      isManagerOrAdminProfile(profile, cloudAccessStatus) ||
      isCloudManagerCapable;
    const nextSection =
      !canOpenRestricted && (sec === 'notif' || sec === 'account')
        ? 'menu'
        : sec;
    pushNavState({
      settingsOpen: true,
      settingsSection: nextSection,
    });
  };

  const handleChangeSettingsSection = (sec: SettingsSection) => {
    const curr = navStateRef.current;
    if (sec === 'menu' && curr.depth > 0) {
      const prev = navStackRef.current[curr.depth - 1];
      if (prev && prev.settingsOpen && prev.settingsSection === 'menu') {
        window.history.back();
        return;
      }
      const replaced: AppHistoryState = {
        ...curr,
        settingsOpen: true,
        settingsSection: 'menu',
      };
      navStackRef.current[curr.depth] = replaced;
      window.history.replaceState(replaced, '');
      applyNavState(replaced);
      return;
    }

    pushNavState({
      settingsOpen: true,
      settingsSection: sec,
    });
  };

  const handleCloseSettings = () => {
    const curr = navStateRef.current;
    if (!curr.settingsOpen) return;

    let targetIdx = -1;
    for (let i = curr.depth - 1; i >= 0; i--) {
      if (navStackRef.current[i] && !navStackRef.current[i].settingsOpen) {
        targetIdx = i;
        break;
      }
    }

    if (targetIdx >= 0) {
      window.history.go(targetIdx - curr.depth);
    } else {
      const fallback: AppHistoryState = {
        ...curr,
        depth: 0,
        settingsOpen: false,
        settingsSection: 'menu',
      };
      navStackRef.current = [fallback];
      window.history.replaceState(fallback, '');
      applyNavState(fallback);
    }
  };

  const handleSetProgresFullscreen = (open: boolean) => {
    const curr = navStateRef.current;
    if (open) {
      pushNavState({ progresFullscreen: true });
      return;
    }

    if (!curr.progresFullscreen) return;
    let targetIdx = -1;
    for (let i = curr.depth - 1; i >= 0; i--) {
      if (navStackRef.current[i] && !navStackRef.current[i].progresFullscreen) {
        targetIdx = i;
        break;
      }
    }

    if (targetIdx >= 0) {
      window.history.go(targetIdx - curr.depth);
    } else {
      const fallback: AppHistoryState = {
        ...curr,
        progresFullscreen: false,
      };
      navStackRef.current[curr.depth] = fallback;
      window.history.replaceState(fallback, '');
      applyNavState(fallback);
    }
  };

  const handleUploadExcelFile = (file: File) => {
    if (isTamuProfile(profile)) return;
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const buffer = e.target?.result as ArrayBuffer;
        if (!buffer) return;
        const { sheets, sheetCount } = parseWorkbookArrayBuffer(buffer);
        const timeStr = formatUploadDateTime();

        if (!hasUnsharedExcelDraftRef.current && excelData.sharedAtLabel) {
          lastPublishedExcelMetaRef.current = {
            fileName: excelData.fileName,
            uploadedAt: excelData.uploadedAt,
            shareRevision: excelData.shareRevision ?? 0,
            sharedAtLabel: excelData.sharedAtLabel || '',
            sharedByName: excelData.sharedByName || '',
            lastUpdate: profile.lastUpdate || '',
          };
        }

        // Auto-Carryover Monitoring: baca riwayat penyelesaian ringan dari Firebase (jika online) + cache lokal
        let mergedRegistry: MonitoringCompletedMap = {
          ...monitoringCompletedMapRef.current,
        };
        if (typeof navigator === 'undefined' || navigator.onLine) {
          const remoteRegistry = await fetchMonitoringCompletedRegistryFromCloud();
          if (Object.keys(remoteRegistry).length > 0) {
            mergedRegistry = { ...mergedRegistry, ...remoteRegistry };
            setMonitoringCompletedMap(mergedRegistry);
          }
        }

        const monRows = getSheetRowsCaseInsensitive(sheets, 'DETAIL MONITORING');
        const carryover = applyMonitoringAutoCarryover({
          monitoringRows: monRows,
          completedRegistry: mergedRegistry,
          existingChecklist: admChecklist,
          monitoringColumns,
        });

        const nextExcel: ExcelDataState = {
          fileName: file.name,
          uploadedAt: timeStr,
          shareRevision: 0,
          sharedAtLabel: '',
          sharedByName: '',
          sheets,
        };
        const nextProfile: UserProfile = {
          ...profile,
          lastUpdate: `Pratinjau Lokal ${timeStr}`,
        };

        hasUnsharedExcelDraftRef.current = true;
        try {
          localStorage.setItem(
            UNSHARED_EXCEL_DRAFT_STORAGE_KEY,
            JSON.stringify({
              pending: true,
              publishedMeta: lastPublishedExcelMetaRef.current,
            })
          );
        } catch {
          // ignore storage quota errors
        }

        // Tahap 1: simpan hanya di localStorage perangkat Pemilik/Manajer (0 KB tulis ke Firebase)
        setBroadcastError(null);
        setExcelData(nextExcel);
        setAdmChecklist(carryover.nextChecklist);
        setProfile(nextProfile);

        const carryoverInfo =
          carryover.carriedOverCount > 0
            ? ` Auto-Carryover mempertahankan ${carryover.carriedOverCount} item monitoring OKE${
                carryover.restoredNotesCount > 0
                  ? ` (${carryover.restoredNotesCount} catatan dipulihkan)`
                  : ''
              }.`
            : '';

        showToast(
          'Pratinjau Lokal Tersimpan',
          `File "${file.name}" (${sheetCount} sheet) siap diperiksa di perangkat Anda.${carryoverInfo} Klik "Bagikan ke Staf" untuk mengirim ke semua staf.`
        );
      } catch (err) {
        console.error(err);
        showToast(
          'Gagal Membaca File',
          'Pastikan format file adalah .xlsx, .xls, atau .csv yang valid.',
          'error'
        );
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleBroadcastResultsToStaff = async () => {
    if (isTamuProfile(profile)) return;
    if (!excelData.fileName) {
      showToast(
        'Belum Ada Data Laporan',
        'Unggah file Excel terlebih dahulu sebelum membagikan hasil ke staf.',
        'warning'
      );
      return;
    }

    if (!cloudUser || !isCloudManagerCapable) {
      showToast(
        'Hubungkan Akun Google Manajer / MSA / FSA',
        'Masuk dengan akun Google Manajer, MSA, atau FSA terlebih dahulu agar data tersinkron real-time ke semua staf.',
        'warning'
      );
      return;
    }

    if (!navigator.onLine) {
      showToast(
        'Koneksi Internet Diperlukan',
        'Aktifkan koneksi internet Anda untuk membagikan pembaruan data ke seluruh staf.',
        'warning'
      );
      return;
    }

    setBroadcastError(null);
    setIsBroadcastingResults(true);
    try {
      const sharedAtLabel = formatUploadDateTime();
      const shareRevision = Date.now();
      const sharedByName = profile.name || ownerConfig.name;

      const nextExcel: ExcelDataState = {
        ...excelData,
        shareRevision,
        sharedAtLabel,
        sharedByName,
      };
      const nextProfile: UserProfile = {
        ...profile,
        lastUpdate: `Dibagikan ${sharedAtLabel}`,
      };

      const cloudConfigProfile: UserProfile = isPrimaryBootstrapAdmin
        ? nextProfile
        : {
            ...nextProfile,
            name: ownerConfig.name.toUpperCase(),
            idTitle: `${ownerConfig.nik} · Manager Cabang`,
          };

      // Pastikan Auto-Carryover terbaru (termasuk upload staf terbaru) ikut tersinkron saat dibagikan
      const remoteRegistry = await fetchMonitoringCompletedRegistryFromCloud();
      const latestRegistry: MonitoringCompletedMap = {
        ...monitoringCompletedMapRef.current,
        ...remoteRegistry,
      };
      const monRowsForCarryover = getSheetRowsCaseInsensitive(
        nextExcel.sheets,
        'DETAIL MONITORING'
      );
      const finalCarryover = applyMonitoringAutoCarryover({
        monitoringRows: monRowsForCarryover,
        completedRegistry: latestRegistry,
        existingChecklist: admChecklist,
        monitoringColumns,
      });

      const broadcastTasks: Promise<unknown>[] = [
        saveBranchConfigToCloud({
          uid: cloudUser.uid,
          profile: cloudConfigProfile,
          excelData: nextExcel,
          branchNotes,
          marginTables,
          notificationSound: notificationSettings.sound,
          lainLainRange,
          monitoringColumns,
          parColumns,
          pencairanColumns,
          bulananConfig,
          tahunanConfig,
          parThresholds,
          tableCustomizations,
          shareRevision,
          sharedAtLabel,
          sharedByName,
        }),
        saveBranchSheetsToCloud({
          uid: cloudUser.uid,
          excelData: nextExcel,
        }),
      ];

      if (
        finalCarryover.carriedOverCount > 0 ||
        finalCarryover.excelOkeCount > 0
      ) {
        broadcastTasks.push(
          saveAdmChecklistToCloud({
            uid: cloudUser.uid,
            items: finalCarryover.nextChecklist,
          })
        );
      }
      if (Object.keys(finalCarryover.registryUpserts).length > 0) {
        broadcastTasks.push(
          saveMonitoringCompletedUpsertsToCloud({
            uid: cloudUser.uid,
            upserts: finalCarryover.registryUpserts,
          })
        );
      }

      await Promise.all(broadcastTasks);

      hasUnsharedExcelDraftRef.current = false;
      lastSeenShareRevisionRef.current = shareRevision;
      lastPublishedExcelMetaRef.current = {
        fileName: nextExcel.fileName,
        uploadedAt: nextExcel.uploadedAt,
        shareRevision,
        sharedAtLabel,
        sharedByName,
        lastUpdate: nextProfile.lastUpdate,
      };
      try {
        localStorage.removeItem(UNSHARED_EXCEL_DRAFT_STORAGE_KEY);
        localStorage.setItem(LAST_SHARE_REV_STORAGE_KEY, String(shareRevision));
      } catch {
        // ignore storage quota errors
      }

      setBroadcastError(null);
      setExcelData(nextExcel);
      setAdmChecklist(finalCarryover.nextChecklist);
      if (
        Object.keys(remoteRegistry).length > 0 ||
        Object.keys(finalCarryover.registryUpserts).length > 0
      ) {
        setMonitoringCompletedMap({
          ...latestRegistry,
          ...finalCarryover.registryUpserts,
        });
      }
      setProfile(nextProfile);

      const carryoverMsg =
        finalCarryover.carriedOverCount > 0
          ? ` ${finalCarryover.carriedOverCount} item monitoring OKE & catatannya otomatis dipertahankan.`
          : '';

      showToast(
        'Hasil Dibagikan ke Semua Staf',
        `Pembaruan laporan "${excelData.fileName}" (${sharedAtLabel}) telah dikirim ke aplikasi seluruh staf.${carryoverMsg}`
      );
    } catch (err) {
      console.error(err);
      const detailMessage = formatFirebaseErrorForDisplay(err);
      setBroadcastError(detailMessage);
      showToast('Gagal Membagikan Hasil', detailMessage, 'error');
    } finally {
      setIsBroadcastingResults(false);
    }
  };

  const buildOwnerOnlyStaffList = useCallback((): StaffMember[] => {
    const ownerNorm = normalizeNikText(ownerConfig.nik);
    const existingOwner = staffList.find(
      (st) => st.isOwner || normalizeNikText(st.nik) === ownerNorm
    );
    return [
      {
        nik: ownerConfig.nik,
        name: ownerConfig.name.toUpperCase(),
        position: 'MANAGER CABANG',
        team: 'MANAGER CABANG',
        isOwner: true,
        accessMode: 'FULL',
        assignedStaff: 'ALL',
        savedSession: existingOwner?.savedSession ?? true,
        passwordResetAt: existingOwner?.passwordResetAt ?? '-',
        device: existingOwner?.device ?? 'Perangkat Manajer / Cabang',
        lastLogin: existingOwner?.lastLogin ?? 'Terdaftar (Belum Login)',
        email: existingOwner?.email,
        notifyAppUpdates: existingOwner?.notifyAppUpdates,
      },
    ];
  }, [ownerConfig.nik, ownerConfig.name, staffList]);

  const handleResetStaffList = async () => {
    const ownerNorm = normalizeNikText(ownerConfig.nik);
    setStaffList(buildOwnerOnlyStaffList());
    setRegisteredAccounts((prev) =>
      prev.filter((acc) => normalizeNikText(acc.nik) === ownerNorm)
    );

    if (
      isPrimaryOwner &&
      normalizeNikText(profile.nik) !== ownerNorm
    ) {
      setProfile((prev) => ({
        ...prev,
        name: ownerConfig.name.toUpperCase(),
        nik: ownerConfig.nik,
        position: 'MANAGER CABANG',
        idTitle: `${ownerConfig.nik} · Manager Cabang`,
        role: 'Manager Cabang',
        accessMode: 'FULL',
        assignedStaff: 'ALL',
      }));
    }

    if (cloudUser && isCloudManagerCapable) {
      staffList
        .filter(
          (st) =>
            !st.isOwner &&
            Boolean(st.nik) &&
            normalizeNikText(st.nik) !== ownerNorm &&
            st.email?.trim().toLowerCase() !==
              BOOTSTRAP_ADMIN_EMAIL.toLowerCase()
        )
        .forEach((st) => {
          void deleteStaffDirectoryInCloud(
            st.nik,
            st.name,
            st.email
          ).catch((err) => console.error(err));
        });
      cloudMembers
        .filter(
          (m) =>
            m.uid !== cloudUser.uid &&
            m.email?.trim().toLowerCase() !==
              BOOTSTRAP_ADMIN_EMAIL.toLowerCase() &&
            normalizeNikText(m.nik) !== ownerNorm
        )
        .forEach((m) => {
          void deleteApprovedMemberInCloud(m.uid).catch((err) =>
            console.error(err)
          );
          if (m.email) {
            void deleteGoogleEmailIndexByEmail(m.email).catch((err) =>
              console.error(err)
            );
          }
        });
    }

    showToast(
      'Daftar Staf Dikosongkan',
      'Seluruh daftar staf non-pemilik dan akun terdaftar telah dihapus.',
      'info'
    );
  };

  const handleClearExcelData = async () => {
    if (isTamuProfile(profile)) return;
    setBroadcastError(null);
    const ownerNorm = normalizeNikText(ownerConfig.nik);
    const nextExcel: ExcelDataState = {
      fileName: '',
      uploadedAt: '',
      shareRevision: 0,
      sharedAtLabel: '',
      sharedByName: '',
      sheets: JSON.parse(JSON.stringify(EMPTY_SHEETS)),
    };
    const nextProfile: UserProfile = {
      ...profile,
      ...(isPrimaryOwner && normalizeNikText(profile.nik) !== ownerNorm
        ? {
            name: ownerConfig.name.toUpperCase(),
            nik: ownerConfig.nik,
            position: 'MANAGER CABANG',
            idTitle: `${ownerConfig.nik} · Manager Cabang`,
            role: 'Manager Cabang',
            accessMode: 'FULL' as const,
            assignedStaff: 'ALL',
          }
        : {}),
      lastUpdate: '',
    };

    reminderKeyShownRef.current = '';
    lastSeenShareRevisionRef.current = 0;
    hasUnsharedExcelDraftRef.current = false;
    lastPublishedExcelMetaRef.current = { ...EMPTY_PUBLISHED_EXCEL_META };
    setExcelData(nextExcel);
    setProfile(nextProfile);
    setAdmChecklist({});
    setAdmLocalDrafts({});
    setAdminNotifications([]);

    seenMonReturnsRef.current.clear();
    try {
      localStorage.removeItem(LAST_SHARE_REV_STORAGE_KEY);
      localStorage.removeItem(UNSHARED_EXCEL_DRAFT_STORAGE_KEY);
      localStorage.removeItem(SEEN_MON_RETURNS_STORAGE_KEY);
      localStorage.removeItem('mybranch_adm_local_drafts_v1');
    } catch {
      // ignore storage errors
    }

    if (cloudUser && isCloudManagerCapable) {
      const cloudConfigProfile: UserProfile = isPrimaryBootstrapAdmin
        ? nextProfile
        : {
            ...nextProfile,
            name: ownerConfig.name.toUpperCase(),
            idTitle: `${ownerConfig.nik} · Manager Cabang`,
          };
      const memberUidsToRemove = cloudMembers
        .filter(
          (m) =>
            m.uid !== cloudUser.uid &&
            m.email?.trim().toLowerCase() !==
              BOOTSTRAP_ADMIN_EMAIL.toLowerCase() &&
            normalizeNikText(m.nik) !== ownerNorm
        )
        .map((m) => m.uid);

      const clearPromises: Promise<unknown>[] = [
        clearExcelUploadMetadataInCloud(cloudUser.uid).then((updated) => {
          if (!updated) {
            return saveBranchConfigToCloud({
              uid: cloudUser.uid,
              profile: cloudConfigProfile,
              excelData: nextExcel,
              branchNotes,
              marginTables,
              notificationSound: notificationSettings.sound,
              lainLainRange,
              monitoringColumns,
              parColumns,
              pencairanColumns,
              bulananConfig,
              tahunanConfig,
              parThresholds,
              tableCustomizations,
              shareRevision: 0,
              sharedAtLabel: '',
              sharedByName: '',
            });
          }
          return undefined;
        }),
        clearOperationalReportDataInCloud({
          uid: cloudUser.uid,
          logDocIds: cloudLogsMeta.map((entry) => entry.docId),
          memberUidsToRemove,
        }),
      ];

      const batchPromise = Promise.allSettled(clearPromises);
      if (!navigator.onLine) {
        void batchPromise;
      } else {
        try {
          await batchPromise;
        } catch (err) {
          console.error(err);
        }
      }
    }

    showToast(
      'Data Laporan Dihapus',
      'File Excel/CSV, sheet cabang, status checklist ADM/Monitoring, dan log penyelesaian telah dibersihkan. Data inputan menu Target, Daftar Staf, email, kode akses, dan sesi login tetap aman.',
      'info'
    );
  };

  const handleToggleAdmDone = (
    rowKey: string,
    isChecked: boolean,
    category: string,
    anggota: string,
    center: string,
    staffName: string,
    systemNote: string,
    manualNoteOverride?: string,
    legacyKey?: string,
    monitoringKey?: string,
    adminNoteOverride?: string
  ) => {
    if (isTamuProfile(profile)) return;
    if (admNoteDebounceTimersRef.current[rowKey]) {
      window.clearTimeout(admNoteDebounceTimersRef.current[rowKey]);
      delete admNoteDebounceTimersRef.current[rowKey];
    }

    const existingUploaded =
      admChecklist[rowKey] || (legacyKey ? admChecklist[legacyKey] : undefined);
    const resolvedNote = String(
      manualNoteOverride !== undefined
        ? manualNoteOverride
        : admLocalDraftsRef.current[rowKey]?.manualNote ??
            existingUploaded?.note ??
            ''
    );
    const resolvedAdminNote = String(
      adminNoteOverride !== undefined
        ? adminNoteOverride
        : admLocalDraftsRef.current[rowKey]?.adminNote ??
            existingUploaded?.adminNote ??
            ''
    ).trim();

    if (isChecked) {
      // Simpan dulu sebagai Draf Lokal (localStorage) — JANGAN langsung menulis ke Firestore per klik
      const normalizedCategory: 'Kekurangan Adm' | 'Monitoring' =
        category.toLowerCase().includes('adm') ? 'Kekurangan Adm' : 'Monitoring';
      setAdmLocalDrafts((prev) => ({
        ...prev,
        [rowKey]: {
          rowKey,
          ...(legacyKey ? { legacyKey } : {}),
          ...(monitoringKey ? { monitoringKey } : {}),
          category: normalizedCategory,
          anggota: anggota || '-',
          center: center || '-',
          staffName: staffName || profile.name,
          systemNote: systemNote || '',
          manualNote: resolvedNote,
          ...(resolvedAdminNote ? { adminNote: resolvedAdminNote } : {}),
          completedAt: new Date().toISOString(),
          checkedBy: profile.name || 'STAF',
          createdAtMs: Date.now(),
        },
      }));
      // Cerminkan catatan lokal agar tetap tersimpan bila centang dilepas
      setAdmChecklist((prev) => ({
        ...prev,
        [rowKey]: {
          ...(prev[rowKey] || { done: false, note: '' }),
          note: resolvedNote,
        },
      }));
      return;
    }

    // Jika baris sedang berada di draf lokal, cukup lepas dari draf tanpa menulis ke Firestore
    if (admLocalDraftsRef.current[rowKey]) {
      setAdmLocalDrafts((prev) => {
        const next = { ...prev };
        delete next[rowKey];
        return next;
      });
      return;
    }

    // Jika baris sudah pernah terupload (contoh: ADM terupload yang dibatalkan statusnya)
    const activeTargetKey =
      admChecklist[rowKey]?.done || !legacyKey ? rowKey : legacyKey;
    const current = admChecklist[activeTargetKey] || { done: false, note: '' };
    const updatedEntry: AdmChecklistMap[string] = {
      ...current,
      note: resolvedNote,
      done: false,
      completedAt: '',
      returnedByAdmin: Boolean(current.returnedByAdmin),
    };
    setAdmChecklist((prev) => ({
      ...prev,
      [activeTargetKey]: updatedEntry,
    }));
    void syncAdmCompletionAndNotifWithRetry({
      rowKey: activeTargetKey,
      entry: updatedEntry,
    }).then((res) => {
      setPendingAdmSyncCount(res.queuedCount);
    });
  };

  const handleUpdateAdmManualNote = (rowKey: string, noteVal: string) => {
    if (isTamuProfile(profile)) return;
    const safeNote = String(noteVal ?? '');
    if (admNoteDebounceTimersRef.current[rowKey]) {
      window.clearTimeout(admNoteDebounceTimersRef.current[rowKey]);
      delete admNoteDebounceTimersRef.current[rowKey];
    }

    // Simpan perubahan catatan secara lokal & perbarui draf jika baris berada di draf
    setAdmChecklist((prev) => ({
      ...prev,
      [rowKey]: {
        ...(prev[rowKey] || { done: false, note: '' }),
        note: safeNote,
      },
    }));

    if (admLocalDraftsRef.current[rowKey]) {
      setAdmLocalDrafts((prev) => {
        const existingDraft = prev[rowKey];
        if (!existingDraft) return prev;
        return {
          ...prev,
          [rowKey]: {
            ...existingDraft,
            manualNote: safeNote,
          },
        };
      });
    }
  };

  const handleUploadAdmDrafts = useCallback(async () => {
    if (isTamuProfile(profile) || isUploadingAdmDrafts) return;
    const draftList = Object.values(admLocalDraftsRef.current);
    if (draftList.length === 0) return;

    // Cek jaringan offline terlebih dahulu — jangan hapus draf lokal
    if (typeof navigator !== 'undefined' && !navigator.onLine) {
      showToast(
        'Jaringan Offline',
        'Jaringan offline. Draf aman tersimpan di HP, tekan Upload lagi saat ada sinyal.',
        'warning'
      );
      return;
    }

    // Pastikan setiap item draf masih memiliki catatan keterangan sebelum di-upload
    const missingNoteItem = draftList.find((d) => !String(d.manualNote || '').trim());
    if (missingNoteItem) {
      showToast(
        'Keterangan Wajib Diisi',
        `Lengkapi keterangan untuk ${missingNoteItem.anggota} (Ctr ${missingNoteItem.center}) sebelum meng-upload.`,
        'warning'
      );
      return;
    }

    setIsUploadingAdmDrafts(true);
    try {
      // Lengkapi monitoringKey (No. Pinjaman / ID Anggota + Tgl Cair) & adminNote pada draf Monitoring bila belum terisi
      const monRowsForLookup = getSheetRowsCaseInsensitive(
        excelData.sheets,
        'DETAIL MONITORING'
      );
      const monRowMetaByStableKey = new Map<
        string,
        { monitoringKey: string; excelAdminNote: string }
      >();
      monRowsForLookup.forEach((r) => {
        const fields = getMonitoringRowFields(r, monitoringColumns);
        if (!fields.namaAnggota || isSummaryRow(fields.namaAnggota)) return;
        const sKey = buildStableAdmChecklistKey(
          'Monitoring',
          fields.namaAnggota,
          fields.center
        );
        if (!monRowMetaByStableKey.has(sKey)) {
          monRowMetaByStableKey.set(sKey, {
            monitoringKey: buildMonitoringCarryoverKey(r, monitoringColumns),
            excelAdminNote: getMonitoringAdminNoteExcel(
              r,
              monitoringColumns.catatanAdmin
            ),
          });
        }
      });

      const enrichedDrafts = draftList.map((d) => {
        if (d.category !== 'Monitoring') return d;
        const sKey = buildStableAdmChecklistKey(
          'Monitoring',
          d.anggota,
          d.center
        );
        const meta = monRowMetaByStableKey.get(sKey);
        const existingItem = admChecklist[sKey] || admChecklist[d.rowKey];
        const resolvedAdminNote = String(
          d.adminNote || existingItem?.adminNote || meta?.excelAdminNote || ''
        ).trim();
        return {
          ...d,
          monitoringKey: d.monitoringKey || meta?.monitoringKey || '',
          ...(resolvedAdminNote ? { adminNote: resolvedAdminNote } : {}),
        };
      });

      const result = await uploadAdmDraftBatchToCloud({
        drafts: enrichedDrafts,
        fallbackCheckedBy: profile.name || 'STAF',
      });

      if (result.count > 0) {
        setAdmChecklist((prev) => ({
          ...prev,
          ...result.uploadedEntries,
        }));
        if (Object.keys(result.monitoringCompletedUpserts).length > 0) {
          setMonitoringCompletedMap((prev) => ({
            ...prev,
            ...result.monitoringCompletedUpserts,
          }));
        }
        setAdminNotifications((prev) => [
          ...result.createdNotifications,
          ...prev,
        ]);
        setAdmLocalDrafts({});
        recordLastSyncTime();

        const isMgrOrAdm = isManagerOrAdminProfile(profile, cloudAccessStatus);
        if (notificationSettings.notifyStaffCompletion) {
          emitRichNotification({
            kind: 'staff',
            badge: isMgrOrAdm ? 'UPLOAD BATCH' : 'TERUPLOAD',
            title: `Berhasil meng-upload ${result.count} data penyelesaian`,
            message: `${result.count} data penyelesaian Monitoring/ADM telah tersinkron ke server & tercatat di riwayat laporan.`,
            tag: `mybranch-batch-upload-${Date.now()}`,
            actionLabel: isMgrOrAdm ? 'Lihat Log' : undefined,
            targetSection: isMgrOrAdm ? 'notif' : undefined,
          });
        } else {
          showToast(
            'Upload Berhasil',
            `Berhasil meng-upload ${result.count} data penyelesaian.`,
            'success'
          );
        }
      }
    } catch (err) {
      const details = extractFirebaseErrorDetails(err);
      console.error('[Batch Upload ADM/Monitoring Failed]', details, err);
      const isOfflineErr =
        (typeof navigator !== 'undefined' && !navigator.onLine) ||
        details.code === 'unavailable' ||
        /offline|network/i.test(details.message);
      showToast(
        isOfflineErr ? 'Jaringan Offline' : 'Upload Gagal',
        isOfflineErr
          ? 'Jaringan offline. Draf aman tersimpan di HP, tekan Upload lagi saat ada sinyal.'
          : `Draf tetap aman tersimpan di perangkat. Gagal mengirim ke server: ${
              details.summary.length > 130
                ? `${details.summary.slice(0, 127)}...`
                : details.summary
            }`,
        'warning'
      );
    } finally {
      setIsUploadingAdmDrafts(false);
    }
  }, [
    profile,
    isUploadingAdmDrafts,
    cloudAccessStatus,
    excelData.sheets,
    monitoringColumns,
    admChecklist,
    notificationSettings.notifyStaffCompletion,
    emitRichNotification,
    recordLastSyncTime,
    showToast,
  ]);

  const handleVerifyReturnMonitoring = (
    rowKey: string,
    adminNote: string,
    anggota: string,
    center: string,
    staffName: string
  ) => {
    if (isTamuProfile(profile)) return;
    if (!isManagerOrAdminProfile(profile, cloudAccessStatus)) return;
    const cleanNote = adminNote.trim();
    if (!cleanNote) return;

    if (admNoteDebounceTimersRef.current[rowKey]) {
      window.clearTimeout(admNoteDebounceTimersRef.current[rowKey]);
      delete admNoteDebounceTimersRef.current[rowKey];
    }

    const returnedAtMs = Date.now();
    const returnedByName = (profile.name || 'ADMIN').trim();
    const eventKey = `${rowKey}:${returnedAtMs}`;
    seenMonReturnsRef.current.add(eventKey);
    try {
      const recentKeys = Array.from(seenMonReturnsRef.current).slice(-250);
      localStorage.setItem(
        SEEN_MON_RETURNS_STORAGE_KEY,
        JSON.stringify(recentKeys)
      );
    } catch {
      // ignore storage errors
    }

    const current = admChecklist[rowKey] || { done: false, note: '' };
    const updatedEntry: AdmChecklistMap[string] = {
      ...current,
      note: String(current.note || ''),
      done: false,
      completedAt: '',
      adminNote: cleanNote,
      returnedByAdmin: true,
      returnedAtMs,
      returnedByName,
    };
    const nextChecklist: AdmChecklistMap = {
      ...admChecklist,
      [rowKey]: updatedEntry,
    };
    setAdmChecklist(nextChecklist);

    showToast(
      'Dikembalikan ke Rincian Monitoring',
      `${anggota} (Ctr ${center || '-'}) dikembalikan ke ${staffName} dengan catatan: "${cleanNote}"`,
      'info'
    );

    // Jika item yang dikembalikan tercatat di riwayat Auto-Carryover, hapus dari monitoring_completed agar tidak otomatis OKE lagi
    const monRowsForReturn = getSheetRowsCaseInsensitive(
      excelData.sheets,
      'DETAIL MONITORING'
    );
    let returnMonKey = current.monitoringKey || '';
    if (!returnMonKey) {
      const matchedRow = monRowsForReturn.find((r) => {
        const f = getMonitoringRowFields(r, monitoringColumns);
        return (
          buildStableAdmChecklistKey('Monitoring', f.namaAnggota, f.center) ===
          rowKey
        );
      });
      if (matchedRow) {
        returnMonKey = buildMonitoringCarryoverKey(
          matchedRow,
          monitoringColumns
        );
      }
    }
    if (returnMonKey) {
      setMonitoringCompletedMap((prev) => {
        if (!(returnMonKey in prev)) return prev;
        const next = { ...prev };
        delete next[returnMonKey];
        return next;
      });
      void removeMonitoringCompletedKeyFromCloud({
        uid: activeSyncAuthUid || cloudUser?.uid,
        monitoringKey: returnMonKey,
      });
    }

    void syncAdmCompletionAndNotifWithRetry({
      rowKey,
      entry: updatedEntry,
    }).then((res) => {
      setPendingAdmSyncCount(res.queuedCount);
      if (!res.ok) {
        console.error('[Verifikasi Return Sync Failed]', {
          rowKey,
          errorSummary: res.errorSummary,
          queuedCount: res.queuedCount,
        });
        showToast(
          'Sinkronisasi Verifikasi Tertunda',
          `Catatan revisi tersimpan lokal & masuk antrean kirim otomatis. ${
            res.errorSummary || ''
          }`.trim(),
          'warning'
        );
      }
    });
  };

  const handleSyncOrResetMonitoring = useCallback(
    async (mode: MonitoringSyncResetMode) => {
      if (isTamuProfile(profile) || profile.isLocalPreview || isForceSyncingMonExcel) {
        return;
      }
      if (!isManagerOrAdminProfile(profile, cloudAccessStatus)) return;

      const monRows = getSheetRowsCaseInsensitive(
        excelData.sheets,
        'DETAIL MONITORING'
      );
      if (mode === 'follow_excel' && monRows.length === 0) {
        showToast(
          'Belum Ada Data Monitoring',
          'Unggah file Excel terlebih dahulu sebelum menyamakan status ke file mentahan Excel.',
          'warning'
        );
        return;
      }

      setIsForceSyncingMonExcel(true);
      try {
        let latestRegistry: MonitoringCompletedMap = {
          ...monitoringCompletedMapRef.current,
        };
        if (typeof navigator === 'undefined' || navigator.onLine) {
          const remote = await fetchMonitoringCompletedRegistryFromCloud();
          latestRegistry = { ...latestRegistry, ...remote };
        }

        const forceResult = buildForceSyncMonitoringToExcel({
          mode,
          monitoringRows: monRows,
          existingChecklist: admChecklist,
          existingRegistry: latestRegistry,
          monitoringColumns,
        });

        // Bersihkan draf lokal kategori Monitoring agar tidak menimpa status baru,
        // namun pertahankan 100% draf lokal Kekurangan ADM.
        setAdmLocalDrafts((prev) => {
          const next: AdmLocalDraftMap = {};
          for (const [k, v] of Object.entries(prev)) {
            if (v.category !== 'Monitoring') {
              next[k] = v;
            }
          }
          return next;
        });

        setAdmChecklist(forceResult.nextChecklist);
        if (mode === 'reset_saved') {
          setMonitoringCompletedMap({});
        } else {
          setMonitoringCompletedMap(forceResult.nextRegistry);
        }

        if (typeof navigator === 'undefined' || navigator.onLine) {
          const writeUid = activeSyncAuthUid || cloudUser?.uid;
          if (mode === 'reset_saved') {
            await Promise.all([
              saveAdmChecklistToCloud({
                uid: writeUid,
                items: forceResult.nextChecklist,
              }),
              replaceMonitoringCompletedRegistryInCloud({
                uid: writeUid,
                items: {},
              }),
            ]);
          } else {
            await saveAdmChecklistToCloud({
              uid: writeUid,
              items: forceResult.nextChecklist,
            });
          }
          recordLastSyncTime();
        }

        if (mode === 'reset_saved') {
          showToast(
            'Riwayat Monitoring Direset',
            `${forceResult.clearedHistoryCount} riwayat tersimpan dihapus di Firebase · ${forceResult.okeCount} item OKE aktif mengikuti Excel mentah saat ini.`,
            'success'
          );
        } else {
          showToast(
            'Daftar Aktif Mengikuti Excel Mentah',
            `${forceResult.okeCount} item OKE dan ${forceResult.resetToPendingCount} item disesuaikan ke Excel mentah · Riwayat periode sebelumnya tetap aman.`,
            'success'
          );
        }
      } catch (err) {
        const details = extractFirebaseErrorDetails(err);
        console.error('[Sync/Reset Monitoring Failed]', mode, details, err);
        showToast(
          mode === 'reset_saved'
            ? 'Gagal Mereset Riwayat Monitoring'
            : 'Gagal Menyamakan ke Excel',
          details.summary || 'Terjadi kendala saat memperbarui status monitoring.',
          'error'
        );
      } finally {
        setIsForceSyncingMonExcel(false);
      }
    },
    [
      profile,
      isForceSyncingMonExcel,
      cloudAccessStatus,
      excelData.sheets,
      admChecklist,
      monitoringColumns,
      activeSyncAuthUid,
      cloudUser?.uid,
      recordLastSyncTime,
      showToast,
    ]
  );

  const handleMarkAllNotifRead = useCallback(() => {
    const isManagerOrAdmin = isManagerOrAdminProfile(
      profile,
      cloudAccessStatus
    );
    if (!isManagerOrAdmin) return;

    setAdminNotifications((prev) => {
      if (!prev.some((n) => !n.readByAdmin)) return prev;
      return prev.map((n) => ({ ...n, readByAdmin: true }));
    });

    if (activeSyncAuthUid && isManagerOrAdminForAdmSync) {
      cloudLogsMeta
        .filter((entry) => !entry.notification.readByAdmin)
        .forEach((entry) => {
          void markCompletionLogReadInCloud(entry.docId).catch((err) =>
            console.error(err)
          );
        });
    }
  }, [
    profile,
    cloudAccessStatus,
    activeSyncAuthUid,
    isManagerOrAdminForAdmSync,
    cloudLogsMeta,
  ]);

  const handleSwitchAccountRole = (
    name: string,
    idTitle: string,
    role: string,
    nik: string,
    accessMode: 'FULL' | 'SELECTED',
    assignedStaff: string,
    saveSession: boolean,
    position?: string,
    localPreviewMode = false
  ) => {
    const nowStr = formatNowShort();
    const resolvedPosition =
      String(position || '').trim() ||
      (isTamuPosition(role)
        ? 'TAMU'
        : isManagerTitlePosition(role)
        ? 'MANAGER CABANG'
        : isAsmenPosition(role)
        ? 'ASMEN'
        : isMsaOrFsaPosition(role)
        ? 'MSA/FSA'
        : 'STAF LAPANG');
    const isFullRolePos =
      isManagerTitlePosition(resolvedPosition) ||
      isAsmenPosition(resolvedPosition) ||
      isMsaOrFsaPosition(resolvedPosition) ||
      isTamuPosition(resolvedPosition);
    const effectiveAccessMode: 'FULL' | 'SELECTED' = localPreviewMode
      ? isFullRolePos
        ? 'FULL'
        : 'SELECTED'
      : isFullRolePos || accessMode === 'FULL'
      ? 'FULL'
      : 'SELECTED';
    const cleanAssigned = String(assignedStaff || '').trim();
    const effectiveAssigned = localPreviewMode
      ? isFullRolePos
        ? 'ALL'
        : name
      : effectiveAccessMode === 'FULL'
      ? 'ALL'
      : cleanAssigned && cleanAssigned.toUpperCase() !== 'ALL'
      ? cleanAssigned
      : name;

    if (!localPreviewMode) {
      setPreviewReturnProfile(null);
      previewReturnProfileRef.current = null;
      try {
        sessionStorage.removeItem(PREVIEW_RETURN_PROFILE_STORAGE_KEY);
      } catch {
        // ignore sessionStorage error
      }
    }

    setProfile((prev) => ({
      ...prev,
      name,
      nik: nik || prev.nik || '-',
      position: resolvedPosition,
      idTitle,
      role,
      accessMode: effectiveAccessMode,
      assignedStaff: effectiveAssigned,
      saveSession,
      isLocalPreview: localPreviewMode ? true : undefined,
    }));

    setStaffList((prev) =>
      prev.map((st) => {
        const cleanNik = String(nik || '').trim().toUpperCase();
        const sameNik =
          Boolean(cleanNik && cleanNik !== '-') &&
          String(st.nik || '').trim().toUpperCase() === cleanNik;
        const sameName =
          st.name.trim().toUpperCase() === name.trim().toUpperCase();
        return sameNik || sameName ? { ...st, lastLogin: nowStr } : st;
      })
    );

    handleCloseSettings();

    const switchedIsManager = isManagerOrAdminProfile(
      {
        ...profile,
        name,
        nik: nik || profile.nik || '-',
        position: resolvedPosition,
        role,
        accessMode: effectiveAccessMode,
        assignedStaff: effectiveAssigned,
        isLocalPreview: localPreviewMode ? true : undefined,
      },
      cloudAccessStatus
    );
    const unread = adminNotifications.filter((n) => !n.readByAdmin);
    if (localPreviewMode) {
      if (isTamuPosition(resolvedPosition)) {
        showToast(
          `Mode Pratinjau Tamu: ${name}`,
          `Menampilkan tampilan hanya-lihat cabang untuk peran ${resolvedPosition}.`,
          'info'
        );
      } else if (isFullRolePos) {
        showToast(
          `Mode Pratinjau ${resolvedPosition}: ${name}`,
          `Menampilkan tampilan lengkap cabang sesuai peran ${resolvedPosition}.`,
          'info'
        );
      } else {
        showToast(
          `Mode Pratinjau Staf: ${name}`,
          `Seluruh data kini disaring khusus untuk capaian milik ${name}.`,
          'info'
        );
      }
    } else if (switchedIsManager && unread.length > 0) {
      const latest = unread[0];
      const ket = latest.manualNote || latest.systemNote || 'Sudah dikerjakan';
      showToast(
        `Ada ${unread.length} Laporan Selesai dari Staf`,
        `Terbaru: ${latest.anggota} (${latest.category}) oleh ${latest.staffName} — Ket: ${ket}`,
        'success'
      );
    } else {
      const accDesc =
        effectiveAccessMode === 'FULL'
          ? isTamuPosition(resolvedPosition)
            ? 'Tamu (Hanya Lihat)'
            : 'Akses Full'
          : `Data Pribadi (${effectiveAssigned})`;
      showToast('Sesi Aktif', `Masuk sebagai ${name} · ${accDesc}.`);
    }
  };

  const handleUpdateOwner = ({
    nik,
    name,
    email,
  }: {
    nik: string;
    name: string;
    email?: string;
  }): boolean => {
    if (!isPrimaryOwner || (cloudUser && !isPrimaryBootstrapAdmin)) {
      showToast(
        'Akses Pemilik Terkunci',
        `Hak kepemilikan utama hanya dapat diubah oleh akun Google Manajer (${BOOTSTRAP_ADMIN_EMAIL}).`,
        'error'
      );
      return false;
    }

    const cleanNik = nik.trim();
    const cleanName = name.trim();
    const cleanEmail = (email || '').trim().toLowerCase();
    if (!cleanNik || !cleanName) {
      showToast(
        'Data Pemilik Tidak Lengkap',
        'NIK dan Nama Pemilik tidak boleh kosong.',
        'warning'
      );
      return false;
    }

    const prevOwnerNorm = normalizeNikText(ownerConfig.nik);
    const nextOwnerNorm = normalizeNikText(cleanNik);
    const upperName = cleanName.toUpperCase();
    const resolvedOwnerEmail =
      cleanEmail ||
      ownerConfig.email ||
      cloudUser?.email?.toLowerCase() ||
      BOOTSTRAP_ADMIN_EMAIL;

    setOwnerConfig({
      nik: cleanNik,
      name: cleanName,
      email: resolvedOwnerEmail,
    });

    setStaffList((prev) => {
      const existingNewOwner = prev.find(
        (st) => normalizeNikText(st.nik) === nextOwnerNorm
      );

      const newOwnerEntry: StaffMember = {
        nik: cleanNik,
        name: upperName,
        position: 'MANAGER CABANG',
        team: 'MANAGER CABANG',
        isOwner: true,
        accessMode: 'FULL',
        assignedStaff: 'ALL',
        savedSession: existingNewOwner?.savedSession ?? true,
        passwordResetAt: existingNewOwner?.passwordResetAt ?? '-',
        device: existingNewOwner?.device ?? 'Perangkat Manajer / Cabang',
        lastLogin: existingNewOwner?.lastLogin ?? 'Terdaftar (Belum Login)',
        email: resolvedOwnerEmail,
        notifyAppUpdates: existingNewOwner?.notifyAppUpdates,
      };

      const others = prev
        .filter((st) => normalizeNikText(st.nik) !== nextOwnerNorm)
        .map((st) => {
          const isPrevOwner =
            st.isOwner ||
            (prevOwnerNorm !== '' &&
              normalizeNikText(st.nik) === prevOwnerNorm);
          if (!isPrevOwner) return st;
          return {
            ...st,
            isOwner: false,
            position:
              st.position === 'MANAGER CABANG' ? 'ASMEN' : st.position,
            team: st.team === 'MANAGER CABANG' ? 'ASMEN' : st.team,
          };
        });

      return [newOwnerEntry, ...others];
    });

    setRegisteredAccounts((prev) =>
      prev.map((acc) => {
        const accNorm = normalizeNikText(acc.nik);
        if (accNorm === nextOwnerNorm) {
          return {
            ...acc,
            nik: cleanNik,
            name: upperName,
            email: resolvedOwnerEmail,
            position: 'MANAGER CABANG',
          };
        }
        if (accNorm === prevOwnerNorm && prevOwnerNorm !== nextOwnerNorm) {
          return {
            ...acc,
            position:
              acc.position === 'MANAGER CABANG' ? 'ASMEN' : acc.position,
          };
        }
        return acc;
      })
    );

    const activeProfileNorm = normalizeNikText(profile.nik);
    if (
      activeProfileNorm === prevOwnerNorm ||
      activeProfileNorm === nextOwnerNorm
    ) {
      setProfile((prev) => ({
        ...prev,
        name: upperName,
        nik: cleanNik,
        position: 'MANAGER CABANG',
        idTitle: `${cleanNik} · Manager Cabang`,
        role: 'Manager Cabang',
        accessMode: 'FULL',
        assignedStaff: 'ALL',
      }));
    }

    if (cloudUser && cloudAccessStatus === 'ADMIN') {
      void upsertStaffDirectoryInCloud({
        nik: cleanNik,
        name: upperName,
        position: 'MANAGER CABANG',
        accessMode: 'FULL',
        assignedStaff: 'ALL',
        savedSession: true,
        isOwner: true,
        email: resolvedOwnerEmail,
        ownerEmail: resolvedOwnerEmail,
      }).catch((err) => console.error(err));

      void saveAccessCodeToCloud({
        uid: cloudUser.uid,
        nextCode: branchAccessCode,
        ownerEmail: resolvedOwnerEmail,
      }).catch((err) => console.error(err));
    }

    showToast(
      'Data Pemilik Diperbarui',
      `Pemilik aktif sekarang: ${cleanName} (NIK: ${cleanNik}) sebagai Manager Cabang.`
    );
    return true;
  };

  const handleUpdateAccessCode = async (
    nextCode: string,
    isReset = false
  ): Promise<boolean> => {
    const cleanCode = normalizeAccessCode(nextCode);
    if (cleanCode.length < 3) {
      showToast(
        'Kode Akses Tidak Valid',
        'Kode Akses minimal 3 karakter huruf atau angka.',
        'warning'
      );
      return false;
    }

    const prevCode = branchAccessCode;
    setBranchAccessCode(cleanCode);

    if (cloudUser && isCloudManagerCapable) {
      try {
        await saveAccessCodeToCloud({
          uid: cloudUser.uid,
          nextCode: cleanCode,
          prevCode,
          ownerEmail: BOOTSTRAP_ADMIN_EMAIL,
          preserveExistingOwnerHash: !isPrimaryBootstrapAdmin,
        });
      } catch (err) {
        console.error(err);
        showToast(
          'Kode Tersimpan Lokal',
          `Kode Akses "${cleanCode}" tersimpan di perangkat, tetapi sinkronisasi cloud gagal.`,
          'warning'
        );
        return true;
      }
    }

    showToast(
      isReset ? 'Kode Akses Direset' : 'Kode Akses Diperbarui',
      `Kode Akses aktif sekarang: ${cleanCode}`
    );
    return true;
  };

  const handleRepairLoginIndexes = async (): Promise<RebuildLoginIndexesResult | null> => {
    const activeUid = cloudUser?.uid || auth.currentUser?.uid || '';
    const activeEmail = (cloudUser?.email || auth.currentUser?.email || '')
      .trim()
      .toLowerCase();
    const isBootstrapConnected =
      Boolean(activeUid) && activeEmail === BOOTSTRAP_ADMIN_EMAIL.toLowerCase();

    if (!isBootstrapConnected) {
      showToast(
        'Khusus Akun Google Manajer Utama',
        `Masuk dengan akun Google Admin Utama (${BOOTSTRAP_ADMIN_EMAIL}) untuk memperbaiki indeks login.`,
        'warning'
      );
      return null;
    }

    try {
      const result = await rebuildLoginIndexesInCloud({
        uid: activeUid,
        ownerNikFallback: ownerConfig.nik,
        ownerNameFallback: ownerConfig.name,
        accessCodeFallback: branchAccessCode,
        localStaffList: staffList,
      });

      if (result.accessCode && result.accessCode.length >= 3) {
        setBranchAccessCode(result.accessCode);
      }
      const nextOwnerConfig: OwnerConfig = {
        nik: result.ownerNik || ownerConfig.nik,
        name: result.ownerName || ownerConfig.name,
        email: result.ownerEmail || BOOTSTRAP_ADMIN_EMAIL,
      };
      ownerConfigRef.current = nextOwnerConfig;
      setOwnerConfig(nextOwnerConfig);

      showToast(
        'Indeks Login Diperbaiki',
        `${result.staffLoginIndexCount} staffLoginIndex, ${result.googleEmailIndexCount} googleEmailIndex, dan ${result.accessCodeIndexCount} accessCodeIndex selesai dibangun ulang (Email Pemilik: ${result.ownerEmail}).`
      );
      return result;
    } catch (err) {
      console.error('Perbaikan indeks login gagal:', err);
      showToast(
        'Gagal Memperbaiki Indeks Login',
        'Terjadi kendala saat membangun ulang indeks di Firestore. Periksa koneksi internet Anda lalu coba lagi.',
        'error'
      );
      throw err;
    }
  };

  const handleExitLocalPreview = useCallback(() => {
    const savedReturn = previewReturnProfileRef.current;
    const restoredProfile: UserProfile = savedReturn
      ? { ...savedReturn, isLocalPreview: undefined }
      : {
          ...profileRef.current,
          name: ownerConfigRef.current.name.toUpperCase(),
          nik: ownerConfigRef.current.nik,
          position: 'MANAGER CABANG',
          idTitle: `${ownerConfigRef.current.nik} · Manager Cabang`,
          role: 'Manager Cabang',
          accessMode: 'FULL',
          assignedStaff: 'ALL',
          saveSession: true,
          isLocalPreview: undefined,
        };
    setPreviewReturnProfile(null);
    previewReturnProfileRef.current = null;
    try {
      sessionStorage.removeItem(PREVIEW_RETURN_PROFILE_STORAGE_KEY);
    } catch {
      // ignore sessionStorage error
    }
    setProfile(restoredProfile);
    showToast(
      'Kembali ke Akun Manajer',
      `Anda kembali masuk sebagai ${restoredProfile.name} dengan tampilan penuh cabang.`,
      'success'
    );
  }, [showToast]);

  const handleLoginAsStaff = (idx: number) => {
    const st = staffList[idx];
    if (!st) return;
    const isOwnerStaff =
      Boolean(st.isOwner) ||
      normalizeNikText(st.nik) === normalizeNikText(ownerConfig.nik);
    const nowStr = formatNowShort();
    setStaffList((prev) =>
      prev.map((item, i) =>
        i === idx
          ? {
              ...item,
              lastLogin: nowStr,
              device:
                item.device && !item.device.includes('Direset')
                  ? item.device
                  : 'Perangkat Aktif',
            }
          : item
      )
    );

    if (isOwnerStaff) {
      const idTitleLabel = `${st.nik || ownerConfig.nik} · Manager Cabang`;
      handleSwitchAccountRole(
        st.name,
        idTitleLabel,
        'Manager Cabang',
        st.nik || ownerConfig.nik,
        'FULL',
        'ALL',
        st.savedSession !== false,
        'MANAGER CABANG',
        false
      );
      return;
    }

    // Simpan profil Manajer aktif sebelum masuk ke Mode Pratinjau Lokal
    if (!profileRef.current.isLocalPreview) {
      const snapshot: UserProfile = {
        ...profileRef.current,
        isLocalPreview: undefined,
      };
      setPreviewReturnProfile(snapshot);
      previewReturnProfileRef.current = snapshot;
      try {
        sessionStorage.setItem(
          PREVIEW_RETURN_PROFILE_STORAGE_KEY,
          JSON.stringify(snapshot)
        );
      } catch {
        // ignore sessionStorage error
      }
    }

    const isTamuStaff = isTamuPosition(st.position);
    const resolvedPos = isTamuStaff ? 'TAMU' : st.position || 'STAF LAPANG';
    const isFullRoleStaff =
      isTamuStaff ||
      isAsmenPosition(resolvedPos) ||
      isMsaOrFsaPosition(resolvedPos);
    const roleLabel = `${resolvedPos} (Pratinjau)`;
    const idTitleLabel = `${st.nik || '-'} · ${resolvedPos}`;

    // Mode Pratinjau Lokal:
    // - Untuk ASMEN / MSA-FSA / TAMU: tampilkan struktur & cakupan cabang sesuai perannya.
    // - Untuk STAF LAPANG: kunci & saring data khusus milik staf yang dipratinjau.
    handleSwitchAccountRole(
      st.name,
      idTitleLabel,
      roleLabel,
      st.nik || '-',
      isFullRoleStaff ? 'FULL' : 'SELECTED',
      isFullRoleStaff ? 'ALL' : st.name,
      st.savedSession !== false,
      resolvedPos,
      true
    );
  };

  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile, cloudAccessStatus),
    [profile, cloudAccessStatus]
  );
  const isTamuGuest = sessionFilter.isReadOnlyGuest;
  const isManagerOrAdmin = sessionFilter.canEditBranchConfig;
  const hasFullAccessOrManager = sessionFilter.canEditBranchConfig;
  const canManageParThresholds =
    !isTamuGuest &&
    (sessionFilter.roleScope === 'MANAJER' ||
      sessionFilter.roleScope === 'ASMEN');
  const canCustomizeTables =
    !isTamuGuest && sessionFilter.roleScope === 'MANAJER';
  const handleSaveTableCustomization = useCallback(
    async (
      tableId: string,
      entry: TableCustomizationEntry,
      extraConfig?: TableCustomizationBranchOverrides
    ) => {
      if (!canCustomizeTables) return;
      const safeId = String(tableId || '')
        .replace(/[^a-zA-Z0-9_-]/g, '')
        .slice(0, 64);
      if (!safeId) return;
      const cleanEntry = sanitizeTableCustomizationEntry(entry);
      const nextMap: TableCustomizationsMap = sanitizeTableCustomizations({
        ...tableCustomizationsRef.current,
        [safeId]: cleanEntry,
      });
      tableCustomizationsRef.current = nextMap;
      setTableCustomizations(nextMap);

      const syncOverrides: {
        tableCustomizations: TableCustomizationsMap;
        parColumns?: ParColumnsConfig;
        monitoringColumns?: MonitoringColumnsConfig;
        pencairanColumns?: PencairanColumnsConfig;
        bulananConfig?: RekapSheetConfig;
        tahunanConfig?: RekapSheetConfig;
        lainLainRange?: LainLainRangeConfig;
      } = { tableCustomizations: nextMap };

      if (extraConfig?.parColumns) {
        const sanitizedPar = sanitizeParColumns(extraConfig.parColumns);
        setParColumns(sanitizedPar);
        syncOverrides.parColumns = sanitizedPar;
      }
      if (extraConfig?.monitoringColumns) {
        const sanitizedMon = sanitizeMonitoringColumns(
          extraConfig.monitoringColumns
        );
        setMonitoringColumns(sanitizedMon);
        syncOverrides.monitoringColumns = sanitizedMon;
      }
      if (extraConfig?.pencairanColumns) {
        const sanitizedPenc = sanitizePencairanColumns(
          extraConfig.pencairanColumns
        );
        setPencairanColumns(sanitizedPenc);
        syncOverrides.pencairanColumns = sanitizedPenc;
      }
      if (extraConfig?.bulananConfig) {
        const sanitizedBul = sanitizeRekapSheetConfig(
          extraConfig.bulananConfig
        );
        setBulananConfig(sanitizedBul);
        syncOverrides.bulananConfig = sanitizedBul;
      }
      if (extraConfig?.tahunanConfig) {
        const sanitizedTah = sanitizeRekapSheetConfig(
          extraConfig.tahunanConfig
        );
        setTahunanConfig(sanitizedTah);
        syncOverrides.tahunanConfig = sanitizedTah;
      }
      if (extraConfig?.lainLainRange) {
        const sanitizedLL = sanitizeLainLainRange(extraConfig.lainLainRange);
        setLainLainRange(sanitizedLL);
        syncOverrides.lainLainRange = sanitizedLL;
      }

      const syncResult = await syncBranchConfigIfAdmin(syncOverrides);
      if (syncResult.ok) {
        showToast(
          'Pengaturan Tabel Disimpan',
          syncResult.localOnly
            ? 'Pengaturan kolom & judul tabel tersimpan di perangkat lokal.'
            : cleanEntry.useRangeMode
            ? `Sheet ${cleanEntry.sheet} (${cleanEntry.startCol}–${cleanEntry.endCol}) diterapkan dan disinkronkan ke semua staf.`
            : 'Kustomisasi kolom & judul tampilan diterapkan dan disinkronkan ke semua staf.',
          'success'
        );
      }
    },
    [canCustomizeTables, syncBranchConfigIfAdmin, showToast]
  );

  const handleResetTableCustomization = useCallback(
    async (
      tableId: string,
      extraConfig?: TableCustomizationBranchOverrides
    ) => {
      if (!canCustomizeTables) return;
      const nextMap: TableCustomizationsMap = {
        ...tableCustomizationsRef.current,
      };
      delete nextMap[tableId];
      const sanitizedMap = sanitizeTableCustomizations(nextMap);
      tableCustomizationsRef.current = sanitizedMap;
      setTableCustomizations(sanitizedMap);

      const syncOverrides: {
        tableCustomizations: TableCustomizationsMap;
        parColumns?: ParColumnsConfig;
        monitoringColumns?: MonitoringColumnsConfig;
        pencairanColumns?: PencairanColumnsConfig;
        bulananConfig?: RekapSheetConfig;
        tahunanConfig?: RekapSheetConfig;
        lainLainRange?: LainLainRangeConfig;
      } = { tableCustomizations: sanitizedMap };

      if (extraConfig?.parColumns) {
        const sanitizedPar = sanitizeParColumns(extraConfig.parColumns);
        setParColumns(sanitizedPar);
        syncOverrides.parColumns = sanitizedPar;
      }
      if (extraConfig?.monitoringColumns) {
        const sanitizedMon = sanitizeMonitoringColumns(
          extraConfig.monitoringColumns
        );
        setMonitoringColumns(sanitizedMon);
        syncOverrides.monitoringColumns = sanitizedMon;
      }
      if (extraConfig?.pencairanColumns) {
        const sanitizedPenc = sanitizePencairanColumns(
          extraConfig.pencairanColumns
        );
        setPencairanColumns(sanitizedPenc);
        syncOverrides.pencairanColumns = sanitizedPenc;
      }
      if (extraConfig?.bulananConfig) {
        const sanitizedBul = sanitizeRekapSheetConfig(
          extraConfig.bulananConfig
        );
        setBulananConfig(sanitizedBul);
        syncOverrides.bulananConfig = sanitizedBul;
      }
      if (extraConfig?.tahunanConfig) {
        const sanitizedTah = sanitizeRekapSheetConfig(
          extraConfig.tahunanConfig
        );
        setTahunanConfig(sanitizedTah);
        syncOverrides.tahunanConfig = sanitizedTah;
      }
      if (extraConfig?.lainLainRange) {
        const sanitizedLL = sanitizeLainLainRange(extraConfig.lainLainRange);
        setLainLainRange(sanitizedLL);
        syncOverrides.lainLainRange = sanitizedLL;
      }

      const syncResult = await syncBranchConfigIfAdmin(syncOverrides);
      if (syncResult.ok) {
        showToast(
          'Tabel Direset ke Bawaan',
          syncResult.localOnly
            ? 'Pengaturan kolom & judul tabel dikembalikan ke setelan bawaan di perangkat lokal.'
            : 'Pengaturan kolom & judul tabel kembali ke setelan bawaan dan disinkronkan ke semua staf.',
          'info'
        );
      }
    },
    [canCustomizeTables, syncBranchConfigIfAdmin, showToast]
  );

  const tableCustomizationContextValue = useMemo(
    () => ({
      sheets: excelData.sheets,
      profile,
      cloudAccessStatus,
      canCustomizeTables,
      tableCustomizations,
      saveTableCustomization: handleSaveTableCustomization,
      resetTableCustomization: handleResetTableCustomization,
      getCustomHeader: (
        tableId: string,
        colKey: string,
        defaultLabel: string
      ) => {
        const custom = tableCustomizations[tableId]?.customHeaders?.[colKey];
        return custom && custom.trim() ? custom.trim() : defaultLabel;
      },
    }),
    [
      excelData.sheets,
      profile,
      cloudAccessStatus,
      canCustomizeTables,
      tableCustomizations,
      handleSaveTableCustomization,
      handleResetTableCustomization,
    ]
  );

  const unreadNotifCount = hasFullAccessOrManager
    ? adminNotifications.filter((n) => !n.readByAdmin).length
    : 0;

  // Daftar staf eksklusif dari Daftar Staf & Kode Akses yang sudah login (bukan dari Excel)
  const eligibleTargetStaff = useMemo<EligibleTargetStaffOption[]>(() => {
    const isRealLogin = (val?: string) => {
      const v = String(val || '').trim();
      return Boolean(
        v &&
          v !== '-' &&
          v !== 'Baru Disetujui' &&
          !v.startsWith('Terdaftar')
      );
    };

    const ownerNorm = normalizeNikText(ownerConfig.nik);
    const boundNikSet = new Set(cloudBoundDirNiks);
    const mergedByNik = new Map<
      string,
      {
        nik: string;
        name: string;
        position: string;
        email: string;
        isOwner: boolean;
        hasLoggedIn: boolean;
        lastLogin: string;
      }
    >();

    staffList.forEach((st) => {
      const cleanNik = String(st.nik || '').trim();
      const normNik = normalizeNikText(cleanNik);
      const cleanName = String(st.name || '').trim().toUpperCase();
      if (!normNik || !cleanName) return;
      mergedByNik.set(normNik, {
        nik: cleanNik,
        name: cleanName,
        position: String(st.position || 'STAF LAPANG'),
        email: String(st.email || '').trim().toLowerCase(),
        isOwner: Boolean(st.isOwner) || normNik === ownerNorm,
        hasLoggedIn: isRealLogin(st.lastLogin) || boundNikSet.has(normNik),
        lastLogin: isRealLogin(st.lastLogin)
          ? String(st.lastLogin).trim()
          : boundNikSet.has(normNik)
          ? 'Terhubung'
          : '-',
      });
    });

    cloudMembers.forEach((m) => {
      if (m.active === false) return;
      const cleanNik = String(m.nik || '').trim();
      const normNik = normalizeNikText(cleanNik);
      const cleanName = String(m.name || '').trim().toUpperCase();
      if (!normNik || !cleanName) return;
      const prev = mergedByNik.get(normNik);
      const memberEmail = String(m.email || '').trim().toLowerCase();
      const loggedIn =
        isRealLogin(m.lastLogin) ||
        boundNikSet.has(normNik) ||
        Boolean(prev?.hasLoggedIn);
      const resolvedLogin = isRealLogin(m.lastLogin)
        ? String(m.lastLogin).trim()
        : prev?.lastLogin && prev.lastLogin !== '-'
        ? prev.lastLogin
        : boundNikSet.has(normNik)
        ? 'Terhubung'
        : '-';
      mergedByNik.set(normNik, {
        nik: prev?.nik || cleanNik,
        name: cleanName || prev?.name || '',
        position: String(m.position || prev?.position || 'STAF LAPANG'),
        email: memberEmail || prev?.email || '',
        isOwner:
          Boolean(prev?.isOwner) ||
          normNik === ownerNorm ||
          memberEmail === BOOTSTRAP_ADMIN_EMAIL.toLowerCase(),
        hasLoggedIn: loggedIn,
        lastLogin: resolvedLogin,
      });
    });

    const options: EligibleTargetStaffOption[] = [];
    mergedByNik.forEach((entry) => {
      if (
        entry.isOwner ||
        entry.email === BOOTSTRAP_ADMIN_EMAIL.toLowerCase()
      ) {
        return;
      }
      if (!entry.hasLoggedIn) return;
      if (
        isTamuPosition(entry.position) ||
        isManagerTitlePosition(entry.position) ||
        isAsmenPosition(entry.position)
      ) {
        return;
      }
      options.push({
        nik: entry.nik,
        name: entry.name,
        position: entry.position,
        lastLogin: entry.lastLogin,
      });
    });

    options.sort((a, b) => a.name.localeCompare(b.name, 'id'));
    return options;
  }, [staffList, cloudMembers, cloudBoundDirNiks, ownerConfig.nik]);

  // Daftar eksklusif STAF LAPANG yang sudah terdaftar dan login (untuk Rekap Progres Monitoring Staf di AdmView)
  const loggedInFieldStaffForAdm = useMemo<
    Array<{ nik: string; name: string; assignedStaff?: string; position: string }>
  >(() => {
    const fieldOnly = eligibleTargetStaff
      .filter((entry) => !isMsaOrFsaPosition(entry.position))
      .map((entry) => {
        const matchedStaff = staffList.find(
          (st) => normalizeNikText(st.nik) === normalizeNikText(entry.nik)
        );
        const matchedCloud = cloudMembers.find(
          (m) => normalizeNikText(m.nik) === normalizeNikText(entry.nik)
        );
        const assigned =
          matchedCloud?.assignedStaff || matchedStaff?.assignedStaff || '';
        return {
          nik: entry.nik,
          name: entry.name,
          assignedStaff: assigned,
          position: entry.position,
        };
      });

    if (fieldOnly.length > 0) return fieldOnly;

    if (
      !isManagerOrAdmin &&
      !isTamuGuest &&
      !isMsaOrFsaProfile(profile) &&
      !isAsmenProfile(profile) &&
      !isManagerTitlePosition(profile.position)
    ) {
      const cleanName = String(profile.name || '').trim().toUpperCase();
      if (cleanName) {
        return [
          {
            nik: String(profile.nik || '-').trim(),
            name: cleanName,
            assignedStaff: profile.assignedStaff || '',
            position: profile.position || 'STAF LAPANG',
          },
        ];
      }
    }

    return [];
  }, [
    eligibleTargetStaff,
    staffList,
    cloudMembers,
    isManagerOrAdmin,
    isTamuGuest,
    profile,
  ]);

  const handleFloatingAction = (item: FloatingNotificationItem) => {
    setFloatingNotif(null);
    if (item.isUpdateAction) {
      void applyUpdate();
      return;
    }
    if (item.targetSection) {
      handleOpenSettingsSection(item.targetSection);
      return;
    }
    if (item.targetView) {
      handleNavigate(item.targetView);
    }
  };

  if (isCheckingSession) {
    return (
      <div className="min-h-screen flex flex-col items-center justify-center bg-[#F4F6F7] px-4">
        <div className="w-full max-w-xs bg-white rounded-3xl border border-slate-200 shadow-sm p-8 text-center space-y-4 animate-view">
          <div className="w-16 h-16 mx-auto rounded-2xl bg-[#0f5c63] p-2.5 flex items-center justify-center shadow-sm">
            <img
              src="/assets/my-branch-logo-header.png"
              alt="Logo MY BRANCH"
              className="w-full h-full object-contain"
            />
          </div>
          <div className="space-y-1">
            <div className="text-lg font-extrabold tracking-tight text-slate-900">
              MY BRANCH
            </div>
            <div className="inline-flex items-center justify-center gap-2 text-xs font-semibold text-[#0f5c63]">
              <RefreshCw className="w-3.5 h-3.5 animate-spin" />
              <span>Memeriksa sesi login...</span>
            </div>
          </div>
        </div>
      </div>
    );
  }

  if (isLoggedOut) {
    return (
      <>
        {hasPendingUpdate && isAppOnline && !updateBannerDismissed && (
          <div className="max-w-7xl mx-auto px-4 pt-3">
            <AppUpdateBanner
              visible={true}
              isUpdating={isApplyingAppUpdate}
              onUpdate={() => void applyUpdate()}
              onDismiss={() => setUpdateBannerDismissed(true)}
            />
          </div>
        )}
        <OfflineIndicator />
        <FloatingNotificationBar
          notification={floatingNotif}
          onDismiss={() => setFloatingNotif(null)}
          onAction={handleFloatingAction}
        />
        <div className="fixed top-4 right-4 z-50 flex flex-col gap-2 max-w-sm w-[calc(100%-2rem)] pointer-events-none">
          {toasts.map((t) => {
            const colors = {
              success: 'bg-[#0f5c63] text-white border-cyan-600',
              warning: 'bg-amber-600 text-white border-amber-500',
              error: 'bg-rose-700 text-white border-rose-600',
              info: 'bg-slate-800 text-white border-slate-700',
            };
            return (
              <div
                key={t.id}
                className={`pointer-events-auto p-3.5 rounded-xl shadow-lg border ${colors[t.type]} animate-view`}
              >
                <div className="font-bold text-xs">{t.title}</div>
                <div className="text-xs opacity-90 mt-0.5 leading-snug">
                  {t.message}
                </div>
              </div>
            );
          })}
        </div>

        <AuthView
          ownerConfig={ownerConfig}
          staffList={staffList}
          cloudMembers={cloudMembers}
          registeredAccounts={registeredAccounts}
          branchAccessCode={branchAccessCode}
          cloudUserEmail={cloudUser?.email || null}
          onConnectGoogle={handleConnectGoogleForLogin}
          onAccessLoginSuccess={(payload: AccessLoginPayload) => {
            const normTarget = normalizeNikText(payload.nik);
            const isOwnerAccount =
              payload.isOwner || normTarget === normalizeNikText(ownerConfig.nik);
            const resolvedOwnerNik =
              payload.isOwner && payload.nik.trim()
                ? payload.nik.trim()
                : ownerConfig.nik;
            const resolvedName = isOwnerAccount
              ? (payload.isOwner && payload.name.trim()
                  ? payload.name.trim()
                  : ownerConfig.name
                ).toUpperCase()
              : payload.name.toUpperCase();
            const resolvedPos = isOwnerAccount
              ? 'MANAGER CABANG'
              : payload.position || 'STAF LAPANG';
            const isTamuLogin = !isOwnerAccount && isTamuPosition(resolvedPos);
            const overrideOnLogin = resolveStaffAccessOverride(
              staffAccessOverridesRef.current,
              payload.nik,
              resolvedName
            );
            const resolvedAccess: 'FULL' | 'SELECTED' =
              isOwnerAccount ||
              isManagerTitlePosition(resolvedPos) ||
              isMsaOrFsaPosition(resolvedPos) ||
              isAsmenPosition(resolvedPos) ||
              isTamuLogin ||
              overrideOnLogin === 'FULL' ||
              (overrideOnLogin !== 'SELECTED' && payload.accessMode === 'FULL')
                ? 'FULL'
                : 'SELECTED';
            const cleanPayloadAssigned = String(
              payload.assignedStaff || ''
            ).trim();
            const resolvedAssigned =
              resolvedAccess === 'FULL'
                ? 'ALL'
                : cleanPayloadAssigned &&
                  cleanPayloadAssigned.toUpperCase() !== 'ALL'
                ? cleanPayloadAssigned
                : resolvedName;
            const resolvedRole = isOwnerAccount
              ? 'Manager Cabang'
              : isTamuLogin
              ? 'TAMU (Hanya Lihat)'
              : resolvedAccess === 'FULL'
              ? `${resolvedPos} (Akses Full)`
              : resolvedPos;
            const resolvedIdTitle = isOwnerAccount
              ? `${resolvedOwnerNik} · Manager Cabang`
              : `${payload.nik} · ${resolvedPos}`;
            const nowStr = formatNowShort();
            const deviceLabel = navigator.userAgent.includes('Android')
              ? 'Android App / Browser'
              : /iPhone|iPad/i.test(navigator.userAgent)
              ? 'iPhone / iPad PWA'
              : 'Browser Desktop';

            setStaffList((prev) => {
              const cleanPayloadEmail = (payload.email || '').trim().toLowerCase();
              const sanitizedPrev =
                isOwnerAccount && cleanPayloadEmail
                  ? prev.map((st) =>
                      normalizeNikText(st.nik) !== normTarget &&
                      st.email?.trim().toLowerCase() === cleanPayloadEmail
                        ? { ...st, email: '' }
                        : st
                    )
                  : prev;
              const exists = sanitizedPrev.some(
                (st) => normalizeNikText(st.nik) === normTarget
              );
              if (!exists) {
                return [
                  ...(isOwnerAccount
                    ? [
                        {
                          nik: resolvedOwnerNik,
                          name: resolvedName,
                          position: 'MANAGER CABANG',
                          team: 'MANAGER CABANG',
                          isOwner: true,
                          accessMode: 'FULL' as const,
                          assignedStaff: 'ALL',
                          savedSession: true,
                          passwordResetAt: '-',
                          device: deviceLabel,
                          lastLogin: nowStr,
                          email: payload.email,
                        },
                      ]
                    : [
                        {
                          nik: payload.nik,
                          name: resolvedName,
                          position: resolvedPos,
                          team: resolvedPos,
                          isOwner: false,
                          accessMode: resolvedAccess,
                          assignedStaff: resolvedAssigned,
                          savedSession: payload.savedSession !== false,
                          passwordResetAt: '-',
                          device: deviceLabel,
                          lastLogin: nowStr,
                          email: payload.email,
                        },
                      ]),
                  ...sanitizedPrev,
                ];
              }
              return sanitizedPrev.map((st) =>
                normalizeNikText(st.nik) === normTarget
                  ? {
                      ...st,
                      name: isOwnerAccount ? resolvedName : st.name,
                      email: payload.email,
                      position: resolvedPos,
                      team: resolvedPos,
                      isOwner: isOwnerAccount ? true : st.isOwner,
                      accessMode: resolvedAccess,
                      assignedStaff: resolvedAssigned,
                      lastLogin: nowStr,
                      device: deviceLabel,
                    }
                  : st
              );
            });

            if (isOwnerAccount) {
              const nextOwnerConfig: OwnerConfig = {
                nik: resolvedOwnerNik,
                name: resolvedName,
                email: payload.email || ownerConfig.email,
              };
              ownerConfigRef.current = nextOwnerConfig;
              setOwnerConfig(nextOwnerConfig);
            }

            setPreviewReturnProfile(null);
            previewReturnProfileRef.current = null;
            try {
              sessionStorage.removeItem(PREVIEW_RETURN_PROFILE_STORAGE_KEY);
            } catch {
              // ignore sessionStorage error
            }

            const nextLoggedInProfile: UserProfile = {
              ...profile,
              name: resolvedName,
              nik: isOwnerAccount ? resolvedOwnerNik : payload.nik,
              position: resolvedPos,
              idTitle: resolvedIdTitle,
              role: resolvedRole,
              accessMode: resolvedAccess,
              assignedStaff: resolvedAssigned,
              saveSession: payload.savedSession !== false,
              isLocalPreview: undefined,
            };
            setProfile(nextLoggedInProfile);

            try {
              localStorage.removeItem(LOGGED_OUT_STORAGE_KEY);
              sessionStorage.setItem(TAB_SESSION_STORAGE_KEY, '1');
              if (nextLoggedInProfile.saveSession !== false) {
                localStorage.setItem(
                  SESSION_STORAGE_KEY,
                  JSON.stringify({
                    profile: nextLoggedInProfile,
                    savedAt: new Date().toISOString(),
                  })
                );
              } else {
                localStorage.removeItem(SESSION_STORAGE_KEY);
              }
            } catch {
              // ignore storage errors
            }

            const freshRoot: AppHistoryState = { ...ROOT_NAV_STATE };
            navStackRef.current = [freshRoot];
            window.history.replaceState(freshRoot, '');
            applyNavState(freshRoot);
            isLoggedOutRef.current = false;
            setIsLoggedOut(false);

            if (!isOwnerAccount && auth.currentUser) {
              const activeCloudUser = auth.currentUser;
              void (async () => {
                try {
                  const memberSnap = await getDoc(
                    doc(db, 'approvedMembers', activeCloudUser.uid)
                  );
                  if (
                    !memberSnap.exists() ||
                    memberSnap.data()?.active !== true
                  ) {
                    const nikLookup = await fetchStaffDirectoryByNikInCloud(
                      payload.nik
                    );
                    if (
                      nikLookup.status === 'FOUND' &&
                      !nikLookup.entry.isOwner &&
                      (!nikLookup.entry.boundUid ||
                        nikLookup.entry.boundUid === activeCloudUser.uid) &&
                      (!nikLookup.entry.email ||
                        nikLookup.entry.email.toLowerCase() ===
                          (activeCloudUser.email || '').toLowerCase())
                    ) {
                      await registerStaffWithDirectoryInCloud({
                        uid: activeCloudUser.uid,
                        email: activeCloudUser.email || payload.email,
                        dirEntry: nikLookup.entry,
                        lastLoginLabel: nowStr,
                        deviceLabel,
                      });
                    }
                  }
                } catch (err) {
                  console.warn(
                    'Auto-aktivasi sinkronisasi cloud staf dilewati:',
                    err
                  );
                }
              })();
            }

            showToast(
              'Login Berhasil',
              isOwnerAccount
                ? `Selamat datang, ${resolvedName} (NIK: ${resolvedOwnerNik}) — Manager Cabang.`
                : `Selamat datang, ${resolvedName} (NIK: ${payload.nik}).`
            );
          }}
        />
      </>
    );
  }

  return (
    <TableCustomizationContext.Provider value={tableCustomizationContextValue}>
    <div className="min-h-screen flex flex-col bg-[#F4F6F7] text-slate-900">
      <FloatingNotificationBar
        notification={floatingNotif}
        onDismiss={() => setFloatingNotif(null)}
        onAction={handleFloatingAction}
      />

      {/* Toast Stack */}
      <div className="fixed top-4 right-4 z-50 flex flex-col gap-2 max-w-sm w-[calc(100%-2rem)] pointer-events-none">
        {toasts.map((t) => {
          const colors = {
            success: 'bg-[#0f5c63] text-white border-cyan-600',
            warning: 'bg-amber-600 text-white border-amber-500',
            error: 'bg-rose-700 text-white border-rose-600',
            info: 'bg-slate-800 text-white border-slate-700',
          };
          return (
            <div
              key={t.id}
              className={`pointer-events-auto p-3.5 rounded-xl shadow-lg border ${colors[t.type]} animate-view`}
            >
              <div className="font-bold text-xs">{t.title}</div>
              <div className="text-xs opacity-90 mt-0.5 leading-snug">
                {t.message}
              </div>
            </div>
          );
        })}
      </div>

      {/* Top Navigation Bar */}
      <TopBar
        currentView={currentView}
        unreadNotifCount={unreadNotifCount}
        isReadOnlyGuest={isTamuGuest}
        onNavigate={handleNavigate}
        onOpenSettings={() => handleOpenSettingsSection('menu')}
        onLogout={handleLogout}
      />

      {/* Banner Mode Pratinjau Peran / Staf (Pratinjau Lokal oleh Manajer) */}
      {profile.isLocalPreview && (
        <div className="sticky top-0 z-40 bg-amber-50 border-b border-amber-300/90 text-amber-950 px-3 sm:px-4 py-2.5 shadow-sm">
          <div className="max-w-7xl mx-auto flex flex-wrap items-center justify-between gap-2 sm:gap-3">
            <div className="flex items-center gap-2 min-w-0">
              <span className="inline-flex items-center justify-center w-6 h-6 rounded-md bg-amber-200/80 text-amber-900 shrink-0">
                <Eye className="w-3.5 h-3.5" />
              </span>
              <div className="min-w-0">
                <div className="text-xs sm:text-sm font-extrabold tracking-tight text-amber-950 truncate">
                  {sessionFilter.isStaffRestricted
                    ? `Mode Pratinjau Staf: ${profile.name}`
                    : `Mode Pratinjau ${profile.position || 'Peran'}: ${profile.name}`}
                </div>
                <div className="text-[11px] text-amber-800 hidden sm:block">
                  {sessionFilter.isStaffRestricted
                    ? `Data di semua menu sedang dikunci khusus untuk capaian milik ${profile.name}.`
                    : sessionFilter.isReadOnlyGuest
                    ? `Menampilkan pratinjau mode hanya-lihat cabang untuk ${profile.name}.`
                    : `Menampilkan tata letak penuh cabang sesuai peran ${profile.position || 'Peran'} untuk ${profile.name}.`}
                </div>
              </div>
            </div>
            <button
              type="button"
              onClick={handleExitLocalPreview}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b464b] text-white text-xs font-extrabold shrink-0 cursor-pointer transition-colors shadow-xs"
            >
              <ArrowLeft className="w-3.5 h-3.5 shrink-0" />
              <span>Kembali ke Akun Manajer</span>
            </button>
          </div>
        </div>
      )}

      {/* Main Content */}
      <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 py-6 sm:py-8 space-y-6">
        {currentView === 'home' && (
          <>
            <AppUpdateBanner
              visible={
                hasPendingUpdate && isAppOnline && !updateBannerDismissed
              }
              isUpdating={isApplyingAppUpdate}
              onUpdate={() => void applyUpdate()}
              onDismiss={() => setUpdateBannerDismissed(true)}
            />
            <HomeView
              profile={profile}
              excelData={excelData}
              admChecklist={admChecklist}
              adminNotifications={adminNotifications}
              cloudAccessStatus={cloudAccessStatus}
              managerAssignedTargets={managerAssignedTargets}
              monitoringColumns={monitoringColumns}
              parColumns={parColumns}
              pencairanColumns={pencairanColumns}
              onNavigate={handleNavigate}
              onOpenSettingsSection={handleOpenSettingsSection}
            />
          </>
        )}

        {currentView === 'kalkulator' && (
          <CalculatorView marginTables={marginTables} />
        )}

        {currentView === 'progres' && (
          <ProgresView
            sheets={excelData.sheets}
            profile={profile}
            isManagerOrAdmin={isManagerOrAdmin}
            readOnly={isTamuGuest}
            fullscreen={progresFullscreen}
            onSetFullscreen={handleSetProgresFullscreen}
            staffMissions={staffMissions}
            lainLainRange={lainLainRange}
            onApplyLainLainRange={(nextRange) => {
              const sanitized = sanitizeLainLainRange(nextRange);
              setLainLainRange(sanitized);
              void syncBranchConfigIfAdmin({ lainLainRange: sanitized });
              showToast(
                'Rentang Laporan Lain-lain Diperbarui',
                `Kolom ${sanitized.startCol}–${sanitized.endCol}, Header baris ${sanitized.headerRow}, Data baris ${sanitized.dataStartRow}–${sanitized.dataEndRow > 0 ? sanitized.dataEndRow : 'Akhir'} diterapkan.`
              );
            }}
            onResetLainLainRange={() => {
              const resetCfg = { ...DEFAULT_LAIN_LAIN_RANGE };
              setLainLainRange(resetCfg);
              void syncBranchConfigIfAdmin({ lainLainRange: resetCfg });
              showToast(
                'Rentang Direset ke Default A–Q',
                'Laporan Lain-lain kembali ke rentang bawaan Kolom A–Q (Header baris 1, Data baris 2–Akhir).',
                'info'
              );
            }}
            bulananConfig={bulananConfig}
            onApplyBulananConfig={(nextCfg) => {
              const sanitized = sanitizeRekapSheetConfig(nextCfg);
              setBulananConfig(sanitized);
              void syncBranchConfigIfAdmin({ bulananConfig: sanitized });
              showToast(
                'Pengaturan Sheet BULANAN Diperbarui',
                `Rentang ${sanitized.startCol}–${sanitized.endCol} (Header ${sanitized.headerRow}, Data ${sanitized.dataStartRow}+) & kolom kunci disimpan.`
              );
            }}
            onResetBulananConfig={() => {
              const resetCfg = { ...DEFAULT_REKAP_SHEET_CONFIG };
              setBulananConfig(resetCfg);
              void syncBranchConfigIfAdmin({ bulananConfig: resetCfg });
              showToast(
                'Pengaturan BULANAN Direset',
                'Rentang & kolom kunci sheet BULANAN kembali ke setelan bawaan (A–Y, Header 1, Data 2+).',
                'info'
              );
            }}
            tahunanConfig={tahunanConfig}
            onApplyTahunanConfig={(nextCfg) => {
              const sanitized = sanitizeRekapSheetConfig(nextCfg);
              setTahunanConfig(sanitized);
              void syncBranchConfigIfAdmin({ tahunanConfig: sanitized });
              showToast(
                'Pengaturan Sheet TAHUNAN Diperbarui',
                `Rentang ${sanitized.startCol}–${sanitized.endCol} (Header ${sanitized.headerRow}, Data ${sanitized.dataStartRow}+) & kolom kunci disimpan.`
              );
            }}
            onResetTahunanConfig={() => {
              const resetCfg = { ...DEFAULT_REKAP_SHEET_CONFIG };
              setTahunanConfig(resetCfg);
              void syncBranchConfigIfAdmin({ tahunanConfig: resetCfg });
              showToast(
                'Pengaturan TAHUNAN Direset',
                'Rentang & kolom kunci sheet TAHUNAN kembali ke setelan bawaan (A–Y, Header 1, Data 2+).',
                'info'
              );
            }}
            onAddStaffMission={async (staffName, text) => {
              if (isTamuGuest) return;
              const cleanText = text.trim();
              const cleanStaff = staffName.replace(/\s+/g, ' ').trim();
              if (!cleanText || !cleanStaff) return;
              const docId = getStaffMissionDocId(cleanStaff);
              const existing = staffMissions[docId]?.missions || [];
              const newItem: StaffMissionItem = {
                id: `mis_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
                text: cleanText.slice(0, 500),
                completed: false,
                createdAtLabel: formatNowShort(),
              };
              const nextMissions = [newItem, ...existing];
              setStaffMissions((prev) => ({
                ...prev,
                [docId]: {
                  id: docId,
                  staffName: cleanStaff,
                  missions: nextMissions,
                  updatedAtMs: Date.now(),
                },
              }));
              if (cloudUser && cloudAccessStatus === 'ADMIN') {
                void saveStaffMissionBoardToCloud({
                  uid: cloudUser.uid,
                  staffName: cleanStaff,
                  missions: nextMissions,
                }).catch((err) => console.error(err));
              }
              showToast(
                'Misi Disimpan',
                `Arahan khusus untuk ${cleanStaff} telah ditambahkan.`
              );
            }}
            onDeleteStaffMission={async (staffName, missionId) => {
              if (isTamuGuest) return;
              const cleanStaff = staffName.replace(/\s+/g, ' ').trim();
              if (!cleanStaff) return;
              const docId = getStaffMissionDocId(cleanStaff);
              const existing = staffMissions[docId]?.missions || [];
              const nextMissions = existing.filter((m) => m.id !== missionId);
              setStaffMissions((prev) => ({
                ...prev,
                [docId]: {
                  id: docId,
                  staffName: cleanStaff,
                  missions: nextMissions,
                  updatedAtMs: Date.now(),
                },
              }));
              if (cloudUser && cloudAccessStatus === 'ADMIN') {
                void saveStaffMissionBoardToCloud({
                  uid: cloudUser.uid,
                  staffName: cleanStaff,
                  missions: nextMissions,
                }).catch((err) => console.error(err));
              }
              showToast('Misi Dihapus', `Misi untuk ${cleanStaff} dihapus.`, 'info');
            }}
            onToggleStaffMission={async (staffName, missionId) => {
              if (isTamuGuest) return;
              const cleanStaff = staffName.replace(/\s+/g, ' ').trim();
              if (!cleanStaff) return;
              const docId = getStaffMissionDocId(cleanStaff);
              const existing = staffMissions[docId]?.missions || [];
              const nextMissions = existing.map((m) =>
                m.id === missionId ? { ...m, completed: !m.completed } : m
              );
              setStaffMissions((prev) => ({
                ...prev,
                [docId]: {
                  id: docId,
                  staffName: cleanStaff,
                  missions: nextMissions,
                  updatedAtMs: Date.now(),
                },
              }));
              if (
                cloudUser &&
                (cloudAccessStatus === 'ADMIN' ||
                  cloudAccessStatus === 'APPROVED')
              ) {
                const syncFn =
                  cloudAccessStatus === 'ADMIN'
                    ? saveStaffMissionBoardToCloud
                    : updateStaffMissionCompletionInCloud;
                void syncFn({
                  uid: cloudUser.uid,
                  staffName: cleanStaff,
                  missions: nextMissions,
                }).catch((err) => console.error(err));
              }
            }}
          />
        )}

        {currentView === 'pencairan' && (
          <PencairanView
            sheets={excelData.sheets}
            profile={profile}
            canEditColumns={isManagerOrAdmin && !isTamuGuest}
            pencairanColumns={pencairanColumns}
            onApplyPencairanColumns={(nextCols) => {
              const sanitized = sanitizePencairanColumns(nextCols);
              setPencairanColumns(sanitized);
              void syncBranchConfigIfAdmin({ pencairanColumns: sanitized });
              showToast(
                'Referensi Kolom Pencairan Diperbarui',
                `Center ${sanitized.center} · Nama ${sanitized.namaAnggota} · Jenis ${sanitized.jenisPinjaman} · Top Up ${sanitized.jenisTopUp} · Status ${sanitized.statusPinjaman} · Staf ${sanitized.namaStaf} · JW ${sanitized.jangkaWaktu} · Cair ${sanitized.tanggalCair} · Jml ${sanitized.jumlahPencairan} · OS ${sanitized.outstandingPokok} · Net ${sanitized.netDisburse} · Poin ${sanitized.poin}.`
              );
            }}
            onResetPencairanColumns={() => {
              const resetCols = { ...DEFAULT_PENCAIRAN_COLUMNS };
              setPencairanColumns(resetCols);
              void syncBranchConfigIfAdmin({ pencairanColumns: resetCols });
              showToast(
                'Referensi Kolom Pencairan Direset',
                'Pengaturan kolom DETAIL PENCAIRAN dan TPK kembali ke bawaan (A, F, I, S, L, J, Q, H, T, V, W, AO).',
                'info'
              );
            }}
          />
        )}

        {currentView === 'par' && (
          <ParView
            sheets={excelData.sheets}
            profile={profile}
            canEditColumns={isManagerOrAdmin && !isTamuGuest}
            parColumns={parColumns}
            onApplyParColumns={(nextCols) => {
              const sanitized = sanitizeParColumns(nextCols);
              setParColumns(sanitized);
              void syncBranchConfigIfAdmin({ parColumns: sanitized });
              showToast(
                'Referensi Kolom PAR Diperbarui',
                `Client ${sanitized.client} · Ctr ${sanitized.center} · Produk ${sanitized.produk} · Cair ${sanitized.tanggalCair} · Loan ${sanitized.loanAmount} · Bal ${sanitized.totalBalance} · Ket ${sanitized.ketPar} · Day ${sanitized.meetingDay} · Officer ${sanitized.officerName} · Poin ${sanitized.poin} · Tgl ${sanitized.tanggal} · Alasan ${sanitized.alasanPar}.`
              );
            }}
            onResetParColumns={() => {
              const resetCols = { ...DEFAULT_PAR_COLUMNS };
              setParColumns(resetCols);
              void syncBranchConfigIfAdmin({ parColumns: resetCols });
              showToast(
                'Referensi Kolom PAR Direset',
                'Pengaturan kolom DETAIL PAR kembali ke bawaan (E, C, G, K, I, AI, AJ, AK, AM, AS, AV, AT).',
                'info'
              );
            }}
          />
        )}

        {currentView === 'adm' && (
          <AdmView
            sheets={excelData.sheets}
            profile={profile}
            admChecklist={admChecklist}
            admLocalDrafts={admLocalDrafts}
            readOnly={isTamuGuest}
            canVerifyMonitoring={isManagerOrAdmin && !isTamuGuest}
            loggedInFieldStaff={loggedInFieldStaffForAdm}
            monitoringColumns={monitoringColumns}
            onApplyMonitoringColumns={(nextCols) => {
              const sanitized = sanitizeMonitoringColumns(nextCols);
              setMonitoringColumns(sanitized);
              void syncBranchConfigIfAdmin({ monitoringColumns: sanitized });
              showToast(
                'Referensi Kolom Monitoring Diperbarui',
                `Center ${sanitized.center} · Anggota ${sanitized.namaAnggota} · Pinjaman ${sanitized.jenisPinjaman} · Cair ${sanitized.tanggalPencairan} · Staf ${sanitized.namaStaf} · Poin ${sanitized.poin} · Catatan ${sanitized.catatanAdmin} · Filter ${sanitized.statusMonitoring}.`
              );
            }}
            onResetMonitoringColumns={() => {
              const resetCols = { ...DEFAULT_MONITORING_COLUMNS };
              setMonitoringColumns(resetCols);
              void syncBranchConfigIfAdmin({ monitoringColumns: resetCols });
              showToast(
                'Referensi Kolom Monitoring Direset',
                'Pengaturan kolom DETAIL MONITORING kembali ke bawaan (F, E, I, H, N, U, W, Q).',
                'info'
              );
            }}
            onToggleDone={handleToggleAdmDone}
            onUpdateManualNote={handleUpdateAdmManualNote}
            onUploadDrafts={handleUploadAdmDrafts}
            isUploadingDrafts={isUploadingAdmDrafts}
            onVerifyReturnMonitoring={handleVerifyReturnMonitoring}
            canSyncOrResetMonitoring={
              isManagerOrAdmin && !isTamuGuest && !profile.isLocalPreview
            }
            onSyncOrResetMonitoring={handleSyncOrResetMonitoring}
            isSyncingOrResettingMonitoring={isForceSyncingMonExcel}
            savedMonitoringHistoryCount={Object.keys(monitoringCompletedMap).length}
            onSyncNow={handleManualAdmSync}
            isSyncing={isManualAdmSyncing}
            pendingSyncCount={pendingAdmSyncCount}
          />
        )}

        {currentView === 'analisa' && (
          <AnalisaView
            sheets={excelData.sheets}
            profile={profile}
            admChecklist={admChecklist}
            bulananConfig={bulananConfig}
            parColumns={parColumns}
            monitoringColumns={monitoringColumns}
            parThresholds={parThresholds}
            staffTargets={staffTargets}
            managerAssignedTargets={managerAssignedTargets}
            customObrolanScripts={customObrolanScripts}
            onSaveCustomObrolanScripts={handleSaveCustomObrolanScripts}
            isReadOnlyGuest={isTamuGuest}
            onNavigate={handleNavigate}
            onShowToast={showToast}
          />
        )}

        {currentView === 'lainlain' && !isTamuGuest && (
          <LainLainView
            profile={profile}
            isManagerOrAdmin={isManagerOrAdmin}
            canManageParThresholds={canManageParThresholds}
            parThresholds={parThresholds}
            onSaveParThresholds={async (nextThresholds) => {
              if (!canManageParThresholds) return;
              const sanitized = sanitizeParThresholds(nextThresholds);
              setParThresholds(sanitized);
              await syncBranchConfigIfAdmin({ parThresholds: sanitized });
              showToast(
                'Standar Kesehatan PAR Disimpan',
                `SEHAT < ${formatThresholdPctValue(sanitized.sehatMax)}% · WASPADA ${formatThresholdPctValue(sanitized.sehatMax)}%–${formatThresholdPctValue(sanitized.waspadaMax)}% · KRITIS > ${formatThresholdPctValue(sanitized.waspadaMax)}%.`,
                'success'
              );
            }}
            onResetParThresholds={async () => {
              if (!canManageParThresholds) return;
              const resetVal = { ...DEFAULT_PAR_THRESHOLDS };
              setParThresholds(resetVal);
              await syncBranchConfigIfAdmin({ parThresholds: resetVal });
              showToast(
                'Standar Kesehatan PAR Direset',
                'Standar kembali ke bawaan: SEHAT < 5%, WASPADA 5%–10%, KRITIS > 10%.',
                'info'
              );
            }}
            readOnly={isTamuGuest}
            cloudUserUid={cloudUser?.uid || null}
            branchNotes={branchNotes}
            sheets={excelData.sheets}
            staffTargets={staffTargets}
            eligibleTargetStaff={eligibleTargetStaff}
            managerAssignedTargets={managerAssignedTargets}
            onSaveAssignedTarget={async (input) => {
              if (isTamuGuest || !isManagerOrAdmin) return;
              const nowLabel = formatNowShort();
              const assignedRole: 'MANAJER' | 'ASMEN' =
                isPrimaryOwner || isManagerTitlePosition(profile.position)
                  ? 'MANAJER'
                  : 'ASMEN';
              const assignedBy =
                (profile.name || assignedRole).trim().toUpperCase() ||
                assignedRole;
              const docId = getManagerAssignedTargetDocId(input.staffNik);
              const normNik = normalizeNikText(input.staffNik);

              const optimisticDoc: ManagerAssignedTarget = {
                id: docId,
                staffName: input.staffName.trim().toUpperCase(),
                staffNik: input.staffNik.trim(),
                normalizedNik: normNik,
                netAnggota: input.netAnggota,
                monitoring: input.monitoring,
                jumlahTpk: input.jumlahTpk,
                nominalTpk: input.nominalTpk,
                pu: input.pu,
                outstandingPar: input.outstandingPar,
                assignedBy,
                assignedRole,
                assignedByUid: cloudUser?.uid || 'local',
                updatedAtLabel: nowLabel,
                updatedAtMs: Date.now(),
              };

              setManagerAssignedTargets((prev) => [
                optimisticDoc,
                ...prev.filter(
                  (item) =>
                    item.id !== docId &&
                    normalizeNikText(item.staffNik) !== normNik
                ),
              ]);

              if (cloudUser && isCloudManagerCapable) {
                if (!navigator.onLine) {
                  void saveManagerAssignedTargetInCloud({
                    uid: cloudUser.uid,
                    staffName: optimisticDoc.staffName,
                    staffNik: optimisticDoc.staffNik,
                    netAnggota: optimisticDoc.netAnggota,
                    monitoring: optimisticDoc.monitoring,
                    jumlahTpk: optimisticDoc.jumlahTpk,
                    nominalTpk: optimisticDoc.nominalTpk,
                    pu: optimisticDoc.pu,
                    outstandingPar: optimisticDoc.outstandingPar,
                    assignedBy,
                    assignedRole,
                    updatedAtLabel: nowLabel,
                  }).catch((err) => console.error(err));

                  showToast(
                    'Target Staf Tersimpan Offline',
                    `Target untuk ${optimisticDoc.staffName} tersimpan dan akan disinkronkan saat koneksi kembali online.`
                  );
                  return;
                }

                try {
                  await saveManagerAssignedTargetInCloud({
                    uid: cloudUser.uid,
                    staffName: optimisticDoc.staffName,
                    staffNik: optimisticDoc.staffNik,
                    netAnggota: optimisticDoc.netAnggota,
                    monitoring: optimisticDoc.monitoring,
                    jumlahTpk: optimisticDoc.jumlahTpk,
                    nominalTpk: optimisticDoc.nominalTpk,
                    pu: optimisticDoc.pu,
                    outstandingPar: optimisticDoc.outstandingPar,
                    assignedBy,
                    assignedRole,
                    updatedAtLabel: nowLabel,
                  });
                } catch (err) {
                  console.error(err);
                  showToast(
                    'Gagal Menyimpan ke Cloud',
                    'Target tersimpan di perangkat lokal, periksa koneksi atau hak akses Anda.',
                    'warning'
                  );
                  return;
                }
              }

              showToast(
                'Target Staf Disimpan & Dikirim',
                `Target untuk ${optimisticDoc.staffName} (${optimisticDoc.staffNik}) berhasil disimpan dan dikirim.`
              );
            }}
            onDeleteAssignedTarget={async (targetId) => {
              if (isTamuGuest || !isManagerOrAdmin) return;
              const existingItem = managerAssignedTargets.find(
                (t) => t.id === targetId
              );
              setManagerAssignedTargets((prev) =>
                prev.filter((item) => item.id !== targetId)
              );

              if (cloudUser && isCloudManagerCapable) {
                try {
                  await deleteManagerAssignedTargetInCloud(targetId);
                } catch (err) {
                  console.error(err);
                  showToast(
                    'Gagal Menghapus dari Cloud',
                    'Periksa koneksi internet Anda lalu coba lagi.',
                    'warning'
                  );
                  return;
                }
              }

              showToast(
                'Target Staf Dihapus',
                existingItem
                  ? `Target untuk ${existingItem.staffName} telah dihapus.`
                  : 'Target staf telah dihapus.',
                'info'
              );
            }}
            onValidationError={(msg) =>
              showToast('Kolom Formulir Belum Lengkap', msg, 'error')
            }
            onSubmitTarget={async (input) => {
              if (isTamuGuest) return;
              const id = `tgt_${Date.now()}_${Math.random()
                .toString(36)
                .slice(2, 7)}`;
              const rawTargetDate = String(input.targetDate || '').trim();
              const chosenTargetDate = /^\d{4}-\d{2}-\d{2}$/.test(rawTargetDate)
                ? rawTargetDate
                : '';
              const chosenDateLabel =
                String(input.targetDateLabel || '').trim() ||
                (chosenTargetDate
                  ? formatIndonesianFullDate(chosenTargetDate)
                  : '') ||
                formatNowShort();
              const parsedSelectedDate = chosenTargetDate
                ? parseIsoDateToLocalDate(chosenTargetDate)
                : null;
              const referenceDate = parsedSelectedDate || new Date();
              const detectedWeek = detectWorkweekForDate(referenceDate);
              const chosenWeekSlot =
                parseValidWeekSlot(input.weekSlot) ?? detectedWeek.slot;
              const chosenWeekMonthKey =
                (input.weekMonthKey || '').trim() ||
                (parsedSelectedDate
                  ? formatMonthKey(parsedSelectedDate)
                  : detectedWeek.monthKey);
              const chosenWeekRangeLabel =
                (input.weekRangeLabel || '').trim() ||
                (parsedSelectedDate
                  ? getWorkweeksForMonth(
                      parsedSelectedDate.getFullYear(),
                      parsedSelectedDate.getMonth(),
                      parsedSelectedDate
                    ).find((w) => w.slot === chosenWeekSlot)?.rangeLabel ||
                    detectedWeek.rangeLabel
                  : detectedWeek.rangeLabel);
              const newItem: StaffTargetReport = {
                id,
                createdByUid: cloudUser ? cloudUser.uid : 'local',
                staffName: profile.name || 'STAF',
                staffNik: profile.nik || '-',
                am: input.am,
                ak: input.ak,
                monitoring: input.monitoring,
                tpk: input.tpk,
                tpkOs: input.tpkOs,
                parNaikAgt: input.parNaikAgt,
                parNaikOs: input.parNaikOs,
                parNaikItems: input.parNaikItems,
                parTurunAgt: input.parTurunAgt,
                parTurunOs: input.parTurunOs,
                parTurunItems: input.parTurunItems,
                netParAgt: input.netParAgt,
                netParOs: input.netParOs,
                hiddenFromStaff: false,
                weekSlot: chosenWeekSlot,
                weekMonthKey: chosenWeekMonthKey,
                weekRangeLabel: chosenWeekRangeLabel,
                ...(chosenTargetDate ? { targetDate: chosenTargetDate } : {}),
                rencanaTarget: input.rencanaTarget,
                status: 'SENT',
                sentAtLabel: chosenDateLabel,
                createdAtLabel: chosenDateLabel,
                createdAtMs: Date.now(),
              };

              const targetNameKey = newItem.staffName.trim().toUpperCase();
              setStaffTargets((prev) => [
                newItem,
                ...prev.filter(
                  (item) =>
                    !(
                      item.staffName.trim().toUpperCase() === targetNameKey &&
                      getEffectiveWeekSlot(item) === chosenWeekSlot
                    )
                ),
              ]);

              if (
                cloudUser &&
                (cloudAccessStatus === 'ADMIN' ||
                  cloudAccessStatus === 'APPROVED')
              ) {
                if (!navigator.onLine) {
                  void submitStaffTargetInCloud({
                    uid: cloudUser.uid,
                    target: newItem,
                  }).catch((err) => console.error(err));

                  showToast(
                    'Target Tersimpan Offline',
                    `Data target ${newItem.staffName} (${formatWeekSlotLabel(chosenWeekSlot)} · ${chosenDateLabel}) tersimpan di perangkat dan akan otomatis dikirim ke Manajer saat koneksi online.`
                  );
                  return;
                }

                try {
                  await submitStaffTargetInCloud({
                    uid: cloudUser.uid,
                    target: newItem,
                  });
                } catch (err) {
                  console.error(err);
                  showToast(
                    'Tersimpan Lokal · Sinkron Cloud Tertunda',
                    'Data target tersimpan di perangkat dan akan disinkronkan saat koneksi stabil.',
                    'warning'
                  );
                  return;
                }
              }

              showToast(
                'Target Disimpan & Terkirim',
                `Data target ${newItem.staffName} masuk ke ${formatWeekSlotLabel(chosenWeekSlot)} (${chosenDateLabel}) dan terkirim ke Manajer.`
              );
            }}
            onDeleteTarget={async (targetId, scope = 'staff') => {
              if (isTamuGuest) return;
              const targetItem = staffTargets.find((t) => t.id === targetId);
              const nameKey = targetItem?.staffName.trim().toUpperCase() || '';
              const targetWeekSlot = targetItem
                ? getEffectiveWeekSlot(targetItem)
                : null;
              const isPermanentManagerDelete =
                isManagerOrAdmin && scope === 'manager';

              if (!isPermanentManagerDelete) {
                const matchedHideItems = staffTargets.filter(
                  (t) =>
                    (t.id === targetId ||
                      (nameKey &&
                        targetWeekSlot !== null &&
                        t.staffName.trim().toUpperCase() === nameKey &&
                        getEffectiveWeekSlot(t) === targetWeekSlot)) &&
                    (!cloudUser ||
                      t.createdByUid === cloudUser.uid ||
                      t.createdByUid === 'local')
                );
                const idsToHide = new Set(
                  matchedHideItems.length > 0
                    ? matchedHideItems.map((t) => t.id)
                    : [targetId]
                );
                setStaffTargets((prev) =>
                  prev.map((item) =>
                    idsToHide.has(item.id)
                      ? { ...item, hiddenFromStaff: true }
                      : item
                  )
                );

                if (
                  cloudUser &&
                  (cloudAccessStatus === 'ADMIN' ||
                    cloudAccessStatus === 'APPROVED')
                ) {
                  const cloudHides = Array.from(idsToHide)
                    .filter((id) => {
                      if (!id) return false;
                      const localDoc = staffTargets.find((t) => t.id === id);
                      return localDoc?.createdByUid !== 'local';
                    })
                    .map((id) => hideStaffTargetFromStaffInCloud(id));
                  if (!navigator.onLine) {
                    void Promise.allSettled(cloudHides);
                  } else {
                    try {
                      await Promise.allSettled(cloudHides);
                    } catch (err) {
                      console.error(err);
                    }
                  }
                }

                showToast(
                  'Tampilan Staf Dibersihkan',
                  targetWeekSlot
                    ? `Data target ${formatWeekSlotLabel(targetWeekSlot)} dihapus dari layar Anda dan tetap tersimpan di rekap cabang Manajer.`
                    : 'Data target dihapus dari layar Anda dan tetap tersimpan di rekap cabang Manajer.',
                  'info'
                );
                return;
              }

              const deletableItems = staffTargets.filter(
                (t) =>
                  t.id === targetId ||
                  (nameKey &&
                    targetWeekSlot !== null &&
                    t.staffName.trim().toUpperCase() === nameKey &&
                    getEffectiveWeekSlot(t) === targetWeekSlot)
              );
              const idsToDelete = new Set(
                deletableItems.length > 0
                  ? deletableItems.map((t) => t.id)
                  : [targetId]
              );
              setStaffTargets((prev) =>
                prev.filter((item) => !idsToDelete.has(item.id))
              );

              if (
                cloudUser &&
                (cloudAccessStatus === 'ADMIN' ||
                  cloudAccessStatus === 'APPROVED')
              ) {
                const cloudDeletes = Array.from(idsToDelete)
                  .filter(Boolean)
                  .map((id) => deleteStaffTargetInCloud(id));
                if (!navigator.onLine) {
                  void Promise.allSettled(cloudDeletes);
                } else {
                  try {
                    await Promise.allSettled(cloudDeletes);
                  } catch (err) {
                    console.error(err);
                  }
                }
              }

              showToast(
                'Target Dihapus Permanen',
                targetItem
                  ? `Data target ${targetItem.staffName} (${formatWeekSlotLabel(
                      getEffectiveWeekSlot(targetItem)
                    )}) telah dihapus dari rekap cabang.`
                  : 'Data target operasional telah dihapus.',
                'info'
              );
            }}
            onClearAllTargets={async () => {
              if (isTamuGuest || !isManagerOrAdmin) return;
              const targetsToDelete = [...staffTargets];
              setStaffTargets([]);

              if (cloudUser && isCloudManagerCapable) {
                const cloudDeletes = targetsToDelete
                  .filter((t) => Boolean(t.id))
                  .map((t) => deleteStaffTargetInCloud(t.id));
                if (!navigator.onLine) {
                  void Promise.allSettled(cloudDeletes);
                } else {
                  try {
                    await Promise.allSettled(cloudDeletes);
                  } catch (err) {
                    console.error(err);
                  }
                }
              }

              showToast(
                'Data Target Dibersihkan',
                'Seluruh data Laporan Target Operasional berhasil dihapus.',
                'info'
              );
            }}
            onAddNote={(note) => {
              if (isTamuGuest) return;
              const nextNotes = [note, ...branchNotes];
              setBranchNotes(nextNotes);
              void syncBranchConfigIfAdmin({ branchNotes: nextNotes });
              showToast(
                'Catatan Ditambahkan',
                'Pengumuman cabang baru telah disimpan.'
              );
            }}
            onDeleteNote={(idx) => {
              if (isTamuGuest) return;
              const nextNotes = branchNotes.filter((_, i) => i !== idx);
              setBranchNotes(nextNotes);
              void syncBranchConfigIfAdmin({ branchNotes: nextNotes });
            }}
          />
        )}
      </main>

      {/* Settings Modal */}
      <SettingsModal
        open={settingsOpen && !isTamuGuest}
        section={settingsSection}
        profile={profile}
        ownerConfig={ownerConfig}
        excelData={excelData}
        admChecklist={admChecklist}
        staffList={staffList}
        marginTables={marginTables}
        adminNotifications={adminNotifications}
        onSyncNow={handleManualAdmSync}
        isSyncing={isManualAdmSyncing}
        lastSyncTimeLabel={lastSyncTimeLabel}
        pendingSyncCount={pendingAdmSyncCount}
        cloudUserEmail={cloudUser?.email || null}
        cloudAccessStatus={cloudAccessStatus}
        isPrimaryOwner={isPrimaryOwner}
        canManageCloudBranch={isCloudManagerCapable}
        cloudMembers={cloudMembers}
        cloudRequests={cloudRequests}
        registeredAccounts={registeredAccounts}
        branchAccessCode={branchAccessCode}
        onUpdateAccessCode={handleUpdateAccessCode}
        onUpdateOwner={handleUpdateOwner}
        onUpdateStaffPosition={(idx, nextPosition) => {
          const targetSt = staffList[idx];
          if (!targetSt) return;
          const ownerNorm = normalizeNikText(ownerConfig.nik);
          if (
            targetSt.isOwner ||
            (targetSt.nik && normalizeNikText(targetSt.nik) === ownerNorm) ||
            targetSt.email?.trim().toLowerCase() ===
              BOOTSTRAP_ADMIN_EMAIL.toLowerCase()
          ) {
            showToast(
              'Pemilik Utama Terkunci',
              `Jabatan Pemilik Cabang (${BOOTSTRAP_ADMIN_EMAIL}) tidak dapat diubah di sini.`,
              'warning'
            );
            return;
          }
          const cleanPos = nextPosition.trim() || 'STAF LAPANG';
          const nextAccessMode: 'FULL' | 'SELECTED' =
            isMsaOrFsaPosition(cleanPos) ||
            isTamuPosition(cleanPos) ||
            isAsmenPosition(cleanPos) ||
            isManagerTitlePosition(cleanPos)
              ? 'FULL'
              : 'SELECTED';
          const nextAssigned =
            nextAccessMode === 'FULL' ? 'ALL' : targetSt.name;

          setStaffList((prev) =>
            prev.map((st, i) =>
              i === idx
                ? {
                    ...st,
                    position: cleanPos,
                    team: cleanPos,
                    accessMode: nextAccessMode,
                    assignedStaff: nextAssigned,
                  }
                : st
            )
          );

          const nextOverridesPos = mergeStaffAccessOverride(
            staffAccessOverridesRef.current,
            targetSt.nik,
            targetSt.name,
            nextAccessMode
          );
          staffAccessOverridesRef.current = nextOverridesPos;
          setStaffAccessOverrides(nextOverridesPos);

          if (
            (targetSt.nik &&
              normalizeNikText(profile.nik) === normalizeNikText(targetSt.nik)) ||
            profile.name.trim().toUpperCase() ===
              targetSt.name.trim().toUpperCase()
          ) {
            setProfile((prev) => ({
              ...prev,
              position: cleanPos,
              role:
                nextAccessMode === 'FULL'
                  ? `${cleanPos} (Akses Full)`
                  : cleanPos,
              idTitle: `${targetSt.nik} · ${cleanPos}`,
              accessMode: nextAccessMode,
              assignedStaff: nextAssigned,
            }));
          }

          void syncBranchConfigIfAdmin({
            staffAccessOverrides: nextOverridesPos,
          });

          if (cloudUser && isCloudManagerCapable && targetSt.nik) {
            void upsertStaffDirectoryInCloud({
              nik: targetSt.nik,
              name: targetSt.name,
              position: cleanPos,
              accessMode: nextAccessMode,
              assignedStaff: nextAssigned,
              savedSession: targetSt.savedSession !== false,
              isOwner: false,
            }).catch((err) => console.error(err));

            const matchedCloud = cloudMembers.find(
              (m) => normalizeNikText(m.nik) === normalizeNikText(targetSt.nik)
            );
            if (matchedCloud) {
              void updateApprovedMemberInCloud(matchedCloud, {
                position: cleanPos,
                accessMode: nextAccessMode,
                assignedStaff: nextAssigned,
              }).catch((err) => console.error(err));
            }
          }

          showToast(
            'Jabatan Staf Diperbarui',
            `Jabatan ${targetSt.name} kini diatur menjadi ${cleanPos}.`
          );
        }}
        onLogout={handleLogout}
        onCheckAppUpdate={handleCheckAppUpdate}
        onApproveCloudRequest={async (
          req,
          position,
          accessMode,
          assignedStaff
        ) => {
          try {
            const effectiveAccess: 'FULL' | 'SELECTED' =
              isMsaOrFsaPosition(position) ||
              isAsmenPosition(position) ||
              isTamuPosition(position)
                ? 'FULL'
                : accessMode;
            await approveMemberRequestInCloud({
              request: req,
              position,
              accessMode: effectiveAccess,
              assignedStaff: effectiveAccess === 'FULL' ? 'ALL' : assignedStaff,
            });
            showToast(
              'Akses Staf Disetujui',
              `${req.name} kini terhubung dan otomatis menerima data cabang.`
            );
          } catch (err) {
            console.error(err);
            showToast(
              'Gagal Menyetujui Akses',
              'Periksa koneksi dan pastikan Anda login sebagai Manajer / MSA / FSA.',
              'error'
            );
          }
        }}
        onRejectCloudRequest={async (uid) => {
          try {
            await rejectAccessRequestInCloud(uid);
            showToast(
              'Permintaan Ditolak',
              'Permintaan akses telah ditandai ditolak.',
              'info'
            );
          } catch (err) {
            console.error(err);
          }
        }}
        onUpdateCloudMember={async (member, patch) => {
          const ownerNorm = normalizeNikText(ownerConfig.nik);
          if (
            member.email?.trim().toLowerCase() ===
              BOOTSTRAP_ADMIN_EMAIL.toLowerCase() ||
            (member.nik && normalizeNikText(member.nik) === ownerNorm)
          ) {
            showToast(
              'Pemilik Utama Terkunci',
              `Akun Pemilik Utama (${BOOTSTRAP_ADMIN_EMAIL}) tidak dapat diubah atau dinonaktifkan.`,
              'warning'
            );
            return;
          }
          try {
            const nextPatch = { ...patch };
            const effectivePos = nextPatch.position || member.position;
            if (
              isMsaOrFsaPosition(effectivePos) ||
              isAsmenPosition(effectivePos) ||
              isTamuPosition(effectivePos) ||
              nextPatch.accessMode === 'FULL'
            ) {
              nextPatch.accessMode = 'FULL';
              nextPatch.assignedStaff = 'ALL';
            }
            await updateApprovedMemberInCloud(member, nextPatch);
            const resolvedMemberAccess: 'FULL' | 'SELECTED' =
              nextPatch.accessMode || member.accessMode || 'SELECTED';
            const resolvedMemberAssigned =
              resolvedMemberAccess === 'FULL'
                ? 'ALL'
                : nextPatch.assignedStaff || member.assignedStaff || member.name;
            const nextOverridesCloud = mergeStaffAccessOverride(
              staffAccessOverridesRef.current,
              member.nik,
              member.name,
              resolvedMemberAccess
            );
            staffAccessOverridesRef.current = nextOverridesCloud;
            setStaffAccessOverrides(nextOverridesCloud);
            void syncBranchConfigIfAdmin({
              staffAccessOverrides: nextOverridesCloud,
            });

            if (member.nik) {
              const normMemberNik = normalizeNikText(member.nik);
              setStaffList((prev) =>
                prev.map((st) =>
                  !st.isOwner && normalizeNikText(st.nik) === normMemberNik
                    ? {
                        ...st,
                        position: nextPatch.position || st.position,
                        team: nextPatch.position || st.team,
                        accessMode: resolvedMemberAccess,
                        assignedStaff: resolvedMemberAssigned,
                      }
                    : st
                )
              );
              const matchedLocal = staffList.find(
                (st) => normalizeNikText(st.nik) === normMemberNik
              );
              if (matchedLocal && !matchedLocal.isOwner) {
                void upsertStaffDirectoryInCloud({
                  nik: matchedLocal.nik,
                  name: matchedLocal.name,
                  position: nextPatch.position || matchedLocal.position,
                  accessMode: resolvedMemberAccess,
                  assignedStaff: resolvedMemberAssigned,
                  savedSession: matchedLocal.savedSession !== false,
                  isOwner: false,
                }).catch((err) => console.error(err));
              }
            }

            if (
              !profile.isLocalPreview &&
              ((member.nik &&
                normalizeNikText(profile.nik) ===
                  normalizeNikText(member.nik)) ||
                profile.name.trim().toUpperCase() ===
                  member.name.trim().toUpperCase())
            ) {
              const nextPosLabel = nextPatch.position || profile.position || 'STAF LAPANG';
              setProfile((prev) => ({
                ...prev,
                position: nextPosLabel,
                role:
                  resolvedMemberAccess === 'FULL'
                    ? `${nextPosLabel} (Akses Full)`
                    : nextPosLabel,
                accessMode: resolvedMemberAccess,
                assignedStaff: resolvedMemberAssigned,
              }));
            }
            showToast(
              'Akses Staf Diperbarui',
              `Hak akses online ${member.name} telah diperbarui.`
            );
          } catch (err) {
            console.error(err);
          }
        }}
        onDeleteCloudMember={async (member) => {
          const ownerNorm = normalizeNikText(ownerConfig.nik);
          if (
            member.email?.trim().toLowerCase() ===
              BOOTSTRAP_ADMIN_EMAIL.toLowerCase() ||
            (member.nik && normalizeNikText(member.nik) === ownerNorm)
          ) {
            showToast(
              'Pemilik Utama Terkunci',
              `Akun Pemilik Utama (${BOOTSTRAP_ADMIN_EMAIL}) tidak dapat dihapus.`,
              'warning'
            );
            return;
          }
          try {
            await deleteApprovedMemberInCloud(member.uid);
            if (member.email) {
              await deleteGoogleEmailIndexByEmail(member.email);
            }
            setRegisteredAccounts((prev) =>
              prev.filter(
                (acc) =>
                  normalizeNikText(acc.nik) !== normalizeNikText(member.nik)
              )
            );
            if (member.nik) {
              const matchedLocal = staffList.find(
                (st) => normalizeNikText(st.nik) === normalizeNikText(member.nik)
              );
              if (matchedLocal && !matchedLocal.isOwner) {
                await upsertStaffDirectoryInCloud({
                  nik: matchedLocal.nik,
                  name: matchedLocal.name,
                  position: matchedLocal.position,
                  accessMode: matchedLocal.accessMode || 'SELECTED',
                  assignedStaff: matchedLocal.assignedStaff || matchedLocal.name,
                  savedSession: matchedLocal.savedSession !== false,
                  isOwner: false,
                  email: '',
                  boundUid: '',
                });
              }
            }
            showToast(
              'Staf Online Dihapus',
              `${member.name} (NIK: ${member.nik || '-'}) telah dihapus dari akses online.`
            );
          } catch (err) {
            console.error(err);
            showToast(
              'Gagal Menghapus Staf',
              'Periksa koneksi dan pastikan Anda memiliki akses Manajer / MSA / FSA.',
              'error'
            );
          }
        }}
        onClose={handleCloseSettings}
        onChangeSection={handleChangeSettingsSection}
        onRepairLoginIndexes={
          isPrimaryOwner ? handleRepairLoginIndexes : undefined
        }
        onSaveHomeText={(motivation) => {
          const nextProfile: UserProfile = {
            ...profile,
            motivation: motivation.trim(),
          };
          setProfile(nextProfile);
          void syncBranchConfigIfAdmin({ profile: nextProfile });
          showToast(
            'Teks Home Disimpan',
            'Tampilan beranda telah diperbarui.'
          );
        }}
        onAddStaff={(newStaff) => {
          const cleanNik = newStaff.nik.trim();
          const cleanName = newStaff.name.trim().toUpperCase();
          if (!cleanNik || !cleanName) {
            showToast(
              'Data Belum Lengkap',
              'NIK dan Nama Staf wajib diisi.',
              'warning'
            );
            return false;
          }

          const normNik = normalizeNikText(cleanNik);
          const isRealLogin = (val?: string) => {
            const v = String(val || '').trim();
            return Boolean(
              v &&
                v !== '-' &&
                v !== 'Baru Disetujui' &&
                !v.startsWith('Terdaftar')
            );
          };

          const cloudMatch = cloudMembers.find(
            (m) => normalizeNikText(m.nik) === normNik
          );
          const localMatch = staffList.find(
            (st) => normalizeNikText(st.nik) === normNik
          );
          if (cloudMatch || localMatch) {
            const matchedName = cloudMatch?.name || localMatch?.name || 'Staf';
            const cloudLoggedIn = cloudMatch
              ? isRealLogin(cloudMatch.lastLogin)
              : false;
            const localLoggedIn = localMatch
              ? isRealLogin(localMatch.lastLogin)
              : false;
            const alreadyLoggedIn = cloudLoggedIn || localLoggedIn;
            const loginTime =
              (cloudLoggedIn
                ? cloudMatch?.lastLogin
                : localMatch?.lastLogin) || '-';

            showToast(
              alreadyLoggedIn
                ? 'NIK Sudah Terdaftar & Sudah Login'
                : 'NIK Sudah Terdaftar',
              alreadyLoggedIn
                ? `NIK ${cleanNik} (${matchedName}) sudah terdaftar dan sudah login (${loginTime}). Hapus entri lama terlebih dahulu jika ada kesalahan.`
                : `NIK ${cleanNik} (${matchedName}) sudah terdaftar. Hapus entri lama terlebih dahulu jika ingin mengganti.`,
              'warning'
            );
            return false;
          }

          const cleanEmail = (newStaff.email || '').trim().toLowerCase();
          if (cleanEmail && cleanEmail === BOOTSTRAP_ADMIN_EMAIL.toLowerCase()) {
            showToast(
              'Email Terkunci',
              `Email ${BOOTSTRAP_ADMIN_EMAIL} khusus untuk akun Manajer Utama cabang.`,
              'warning'
            );
            return false;
          }

          if (cleanEmail) {
            const emailConflictLocal = staffList.find(
              (st) =>
                normalizeNikText(st.nik) !== normNik &&
                st.email?.trim().toLowerCase() === cleanEmail
            );
            const emailConflictCloud = cloudMembers.find(
              (m) =>
                normalizeNikText(m.nik) !== normNik &&
                m.email?.trim().toLowerCase() === cleanEmail
            );
            if (emailConflictLocal || emailConflictCloud) {
              showToast(
                'Email Sudah Digunakan',
                `Email ${cleanEmail} sudah terhubung ke akun ${
                  emailConflictLocal?.name || emailConflictCloud?.name || 'lain'
                }.`,
                'warning'
              );
              return false;
            }
          }

          const resolvedAccess: 'FULL' | 'SELECTED' =
            isMsaOrFsaPosition(newStaff.position) ||
            isAsmenPosition(newStaff.position) ||
            isTamuPosition(newStaff.position)
              ? 'FULL'
              : newStaff.accessMode;
          const resolvedAssigned =
            resolvedAccess === 'FULL' ? 'ALL' : cleanName;

          setStaffList((prev) => [
            ...prev,
            {
              nik: cleanNik,
              name: cleanName,
              position: newStaff.position,
              team: newStaff.position,
              accessMode: resolvedAccess,
              assignedStaff: resolvedAssigned,
              savedSession: newStaff.savedSession,
              passwordResetAt: '-',
              device: 'Menunggu Pendaftaran Staf',
              lastLogin: 'Terdaftar (Belum Login)',
              email: cleanEmail,
            },
          ]);

          const nextOverridesAdd = mergeStaffAccessOverride(
            staffAccessOverridesRef.current,
            cleanNik,
            cleanName,
            resolvedAccess
          );
          staffAccessOverridesRef.current = nextOverridesAdd;
          setStaffAccessOverrides(nextOverridesAdd);
          void syncBranchConfigIfAdmin({
            staffAccessOverrides: nextOverridesAdd,
          });

          if (cloudUser && isCloudManagerCapable) {
            void upsertStaffDirectoryInCloud({
              nik: cleanNik,
              name: cleanName,
              position: newStaff.position,
              accessMode: resolvedAccess,
              assignedStaff: resolvedAssigned,
              savedSession: newStaff.savedSession,
              isOwner: false,
              email: cleanEmail,
              boundUid: '',
            }).catch((err) => console.error(err));
          }

          showToast(
            'Staf Terdaftar',
            `${cleanName} (NIK: ${cleanNik}) berhasil didaftarkan ke data resmi cabang.`
          );
          return true;
        }}
        onUpdateStaffAccess={(idx, accessMode, assignedStaff) => {
          const targetSt = staffList[idx];
          if (!targetSt) return;
          const ownerNorm = normalizeNikText(ownerConfig.nik);
          if (
            targetSt.isOwner ||
            (targetSt.nik && normalizeNikText(targetSt.nik) === ownerNorm)
          ) {
            return;
          }
          const effectiveAccess: 'FULL' | 'SELECTED' =
            isMsaOrFsaPosition(targetSt.position) ||
            isAsmenPosition(targetSt.position) ||
            isTamuPosition(targetSt.position)
              ? 'FULL'
              : accessMode;
          const effectiveAssigned =
            effectiveAccess === 'FULL'
              ? 'ALL'
              : assignedStaff || targetSt.name;
          setStaffList((prev) =>
            prev.map((st, i) =>
              i === idx
                ? {
                    ...st,
                    accessMode: effectiveAccess,
                    assignedStaff: effectiveAssigned,
                  }
                : st
            )
          );
          const nextOverridesAccess = mergeStaffAccessOverride(
            staffAccessOverridesRef.current,
            targetSt.nik,
            targetSt.name,
            effectiveAccess
          );
          staffAccessOverridesRef.current = nextOverridesAccess;
          setStaffAccessOverrides(nextOverridesAccess);
          void syncBranchConfigIfAdmin({
            staffAccessOverrides: nextOverridesAccess,
          });

          const isSameActiveProfile =
            (targetSt.nik &&
              normalizeNikText(profile.nik) ===
                normalizeNikText(targetSt.nik)) ||
            profile.name.trim().toUpperCase() ===
              targetSt.name.trim().toUpperCase();
          if (!profile.isLocalPreview && isSameActiveProfile) {
            const basePos = targetSt.position || profile.position || 'STAF LAPANG';
            setProfile((prev) => ({
              ...prev,
              accessMode: effectiveAccess,
              assignedStaff: effectiveAssigned,
              role:
                effectiveAccess === 'FULL'
                  ? `${basePos} (Akses Full)`
                  : basePos,
            }));
          }
          if (
            cloudUser &&
            isCloudManagerCapable &&
            !targetSt.isOwner &&
            targetSt.nik
          ) {
            void upsertStaffDirectoryInCloud({
              nik: targetSt.nik,
              name: targetSt.name,
              position: targetSt.position,
              accessMode: effectiveAccess,
              assignedStaff: effectiveAssigned,
              savedSession: targetSt.savedSession !== false,
              isOwner: false,
            }).catch((err) => console.error(err));
            const matchedCloud = cloudMembers.find(
              (m) => normalizeNikText(m.nik) === normalizeNikText(targetSt.nik)
            );
            if (matchedCloud) {
              void updateApprovedMemberInCloud(matchedCloud, {
                accessMode: effectiveAccess,
                assignedStaff: effectiveAssigned,
              }).catch((err) => console.error(err));
            }
          }
          showToast(
            'Akses Diperbarui',
            `Hak akses ${targetSt?.name || 'staf'} diatur ke ${
              effectiveAccess === 'FULL'
                ? 'Akses Semua Fitur'
                : 'Akses Standar'
            }.`
          );
        }}
        onToggleStaffSession={(idx, enabled) => {
          const targetSt = staffList[idx];
          setStaffList((prev) =>
            prev.map((st, i) =>
              i === idx ? { ...st, savedSession: enabled } : st
            )
          );
          if (
            targetSt &&
            profile.name.toUpperCase() === targetSt.name.toUpperCase()
          ) {
            setProfile((prev) => ({ ...prev, saveSession: enabled }));
          }
          if (
            cloudUser &&
            isCloudManagerCapable &&
            targetSt &&
            !targetSt.isOwner &&
            targetSt.nik
          ) {
            void upsertStaffDirectoryInCloud({
              nik: targetSt.nik,
              name: targetSt.name,
              position: targetSt.position,
              accessMode: targetSt.accessMode || 'SELECTED',
              assignedStaff: targetSt.assignedStaff || targetSt.name,
              savedSession: enabled,
              isOwner: false,
            }).catch((err) => console.error(err));
          }
          showToast(
            'Pengaturan Sesi',
            `Simpan sesi untuk ${targetSt?.name || 'staf'} ${
              enabled ? 'diaktifkan' : 'dinonaktifkan'
            }.`,
            'info'
          );
        }}
        onResetStaffDevice={(idx) => {
          setStaffList((prev) =>
            prev.map((st, i) =>
              i === idx
                ? { ...st, device: 'Device Direset (Siap Login Baru)' }
                : st
            )
          );
          const targetSt = staffList[idx];
          showToast(
            'Device Direset',
            `Perangkat untuk ${targetSt?.name || 'staf'} telah direset.`
          );
        }}
        onResetStaffEmail={async (idx) => {
          const targetSt = staffList[idx];
          if (!targetSt) return;
          const ownerNorm = normalizeNikText(ownerConfig.nik);
          if (
            targetSt.isOwner ||
            (targetSt.nik && normalizeNikText(targetSt.nik) === ownerNorm) ||
            targetSt.email?.trim().toLowerCase() ===
              BOOTSTRAP_ADMIN_EMAIL.toLowerCase()
          ) {
            showToast(
              'Tidak Diizinkan',
              'Email pemilik / Manajer Cabang terkunci dan dikelola khusus oleh Pemilik Utama.',
              'warning'
            );
            return;
          }

          const targetNorm = normalizeNikText(targetSt.nik);
          const matchedReg = targetNorm
            ? registeredAccounts.find(
                (acc) => normalizeNikText(acc.nik) === targetNorm
              )
            : undefined;
          const matchedCloud = targetNorm
            ? cloudMembers.find(
                (m) => normalizeNikText(m.nik) === targetNorm
              )
            : undefined;

          setStaffList((prev) =>
            prev.map((st, i) =>
              i === idx
                ? {
                    ...st,
                    email: '',
                    device: 'Email Direset (Siap Login Google Baru)',
                    lastLogin: 'Terdaftar (Belum Login)',
                  }
                : st
            )
          );
          if (targetNorm) {
            setRegisteredAccounts((prev) =>
              prev.filter((acc) => normalizeNikText(acc.nik) !== targetNorm)
            );
          }

          if (cloudUser && isCloudManagerCapable) {
            try {
              await resetStaffEmailBindingInCloud({
                nik: targetSt.nik,
                emailHints: [
                  targetSt.email,
                  matchedReg?.email,
                  matchedCloud?.email,
                ],
                cloudMemberUid: matchedCloud?.uid,
              });
            } catch (err) {
              console.error(err);
              showToast(
                'Reset Email Tertunda',
                'Email lokal sudah direset, namun gagal memperbarui Firebase. Periksa koneksi internet Anda.',
                'warning'
              );
              return;
            }
          }

          showToast(
            'Email Staf Direset',
            `Ikatan akun Google untuk ${targetSt.name} (NIK: ${targetSt.nik || '-'}) telah dihapus. Staf dapat login ulang menggunakan akun Google baru.`
          );
        }}
        onDeleteStaff={(idx) => {
          const targetSt = staffList[idx];
          if (!targetSt) return;
          const ownerNorm = normalizeNikText(ownerConfig.nik);
          if (
            targetSt.isOwner ||
            (targetSt.nik && normalizeNikText(targetSt.nik) === ownerNorm) ||
            targetSt.email?.trim().toLowerCase() ===
              BOOTSTRAP_ADMIN_EMAIL.toLowerCase()
          ) {
            showToast(
              'Pemilik Utama Terkunci',
              `Akun Pemilik Utama (${BOOTSTRAP_ADMIN_EMAIL}) tidak dapat dihapus.`,
              'warning'
            );
            return;
          }
          setStaffList((prev) => prev.filter((_, i) => i !== idx));
          if (targetSt?.nik) {
            const targetNorm = normalizeNikText(targetSt.nik);
            const matchedReg = registeredAccounts.find(
              (acc) => normalizeNikText(acc.nik) === targetNorm
            );
            setRegisteredAccounts((prev) =>
              prev.filter((acc) => normalizeNikText(acc.nik) !== targetNorm)
            );
            if (cloudUser && isCloudManagerCapable) {
              void deleteStaffDirectoryInCloud(
                targetSt.nik,
                targetSt.name,
                targetSt.email || matchedReg?.email
              ).catch((err) => console.error(err));
              if (matchedReg?.email && matchedReg.email !== targetSt.email) {
                void deleteGoogleEmailIndexByEmail(matchedReg.email).catch(
                  (err) => console.error(err)
                );
              }
              cloudMembers
                .filter((m) => normalizeNikText(m.nik) === targetNorm)
                .forEach((m) => {
                  void deleteApprovedMemberInCloud(m.uid).catch((err) =>
                    console.error(err)
                  );
                  if (m.email) {
                    void deleteGoogleEmailIndexByEmail(m.email).catch((err) =>
                      console.error(err)
                    );
                  }
                });
            }
          }
          showToast(
            'Staf Dihapus',
            `${targetSt?.name || 'Staf'} (NIK: ${targetSt?.nik || '-'}) telah dihapus dari daftar staf.`
          );
        }}
        onLoginAsStaff={handleLoginAsStaff}
        onSwitchAccountRole={handleSwitchAccountRole}
        onToggleSaveSession={(enabled) => {
          setProfile((prev) => ({ ...prev, saveSession: enabled }));
          showToast(
            enabled ? 'Simpan Sesi Aktif' : 'Simpan Sesi Dinonaktifkan',
            enabled
              ? 'Sesi akun staf akan tetap tersimpan otomatis saat aplikasi dibuka kembali.'
              : 'Sesi tersimpan otomatis telah dihapus.',
            'info'
          );
        }}
        onUploadExcelFile={handleUploadExcelFile}
        onBroadcastResultsToStaff={handleBroadcastResultsToStaff}
        isBroadcastingResults={isBroadcastingResults}
        broadcastError={broadcastError}
        onClearExcelData={handleClearExcelData}
        onResetStaffList={handleResetStaffList}
        notificationSettings={notificationSettings}
        onUpdateNotificationSettings={(patch) => {
          const nextSettings: NotificationSettings = {
            ...notificationSettings,
            ...patch,
            sound: normalizeNotificationSound(
              patch.sound ?? notificationSettings.sound
            ),
          };
          if (patch.notifyDueReminder === true) {
            reminderKeyShownRef.current = '';
          }
          setNotificationSettings(nextSettings);
          if (typeof BroadcastChannel !== 'undefined') {
            try {
              const bc = new BroadcastChannel(NOTIF_CHANNEL_NAME);
              bc.postMessage(nextSettings);
              bc.close();
            } catch {
              // ignore BroadcastChannel failures
            }
          }
          if (patch.sound) {
            if (cloudUser && isCloudManagerCapable) {
              void syncBranchConfigIfAdmin({
                notificationSound: nextSettings.sound,
              });
            }
            showToast(
              'Suara Notifikasi Disimpan',
              `Suara aktif: ${getNotificationSoundLabel(
                nextSettings.sound
              )}. Otomatis disamakan ke aplikasi yang terinstal.`
            );
          }
        }}
        onTestNotification={() => {
          if ('Notification' in window && Notification.permission === 'default') {
            void Notification.requestPermission().then((res) => {
              if (res === 'granted') void registerBackgroundReportSync();
            });
          }
          const dailyAlert = getDailyMonitoringAndAdmAlert(
            excelData.sheets,
            admChecklist,
            profile,
            new Date(),
            monitoringColumns
          );
          emitRichNotification({
            kind: 'info',
            badge: 'TES NOTIFIKASI',
            title: dailyAlert.title,
            message: dailyAlert.body,
            tag: 'mybranch-test-notif',
            actionLabel: 'Cek ADM & Mon',
            targetView: 'adm',
          });
          void triggerServiceWorkerReportCheck(true);
        }}
        onTestReminderNotification={() => {
          if ('Notification' in window && Notification.permission === 'default') {
            void Notification.requestPermission().then((res) => {
              if (res === 'granted') void registerBackgroundReportSync();
            });
          }
          const dailyAlert = getDailyMonitoringAndAdmAlert(
            excelData.sheets,
            admChecklist,
            profile,
            new Date(),
            monitoringColumns
          );
          emitRichNotification({
            kind: 'reminder',
            badge: 'INFO HARIAN',
            title: dailyAlert.title,
            message: dailyAlert.body,
            tag: 'mybranch-test-reminder',
            actionLabel: 'Cek Sekarang',
            targetView: 'adm',
          });
          void triggerServiceWorkerReportCheck(true);
        }}
        onTestUpdateNotification={() => {
          if ('Notification' in window && Notification.permission === 'default') {
            void Notification.requestPermission();
          }
          emitRichNotification({
            kind: 'update',
            badge: 'UPDATE APLIKASI',
            title: `Pembaruan MY BRANCH v${APP_VERSION}`,
            message:
              'Versi terbaru telah tersedia dengan peningkatan performa aplikasi.',
            tag: 'mybranch-test-update',
            actionLabel: 'Perbarui',
            isUpdateAction: true,
          });
        }}
        onClearNotifications={() => {
          setAdminNotifications([]);
          if (cloudUser && isCloudManagerCapable) {
            cloudLogsMeta.forEach((entry) => {
              void deleteCompletionLogInCloud(entry.docId).catch((err) =>
                console.error(err)
              );
            });
          }
          showToast(
            'Log Dibersihkan',
            'Riwayat notifikasi penyelesaian staf telah dikosongkan.',
            'info'
          );
        }}
        onMarkAllNotifRead={handleMarkAllNotifRead}
        onSaveMarginTables={(updated) => {
          setMarginTables(updated);
          void syncBranchConfigIfAdmin({ marginTables: updated });
          showToast(
            'Tabel Margin Disimpan',
            'Persentase margin baru langsung diterapkan ke Kalkulator Pinjaman.'
          );
        }}
      />

      {/* Centered App Version Footer */}
      <footer className="py-4 px-4 text-center text-xs text-slate-400 font-medium">
        MY BRANCH · Versi {APP_VERSION}
      </footer>
    </div>
    </TableCustomizationContext.Provider>
  );
}

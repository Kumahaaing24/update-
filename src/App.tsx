import {
  onAuthStateChanged,
  signInWithPopup,
  signOut,
  type User,
} from 'firebase/auth';
import {
  collection,
  doc,
  getDoc,
  onSnapshot,
  query,
  serverTimestamp,
  Timestamp,
  updateDoc,
  where,
} from 'firebase/firestore';
import { RefreshCw } from 'lucide-react';
import { useCallback, useEffect, useRef, useState } from 'react';
import { AdmView } from './components/AdmView';
import { AuthView, type AccessLoginPayload } from './components/AuthView';
import { CalculatorView } from './components/CalculatorView';
import { FloatingNotificationBar } from './components/FloatingNotificationBar';
import { HomeView } from './components/HomeView';
import { LainLainView } from './components/LainLainView';
import { ParView } from './components/ParView';
import { PencairanView } from './components/PencairanView';
import { ProgresView } from './components/ProgresView';
import { OfflineIndicator } from './components/PWAInstallButton';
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
  googleProvider,
  handleFirestoreError,
  OperationType,
} from './firebase';
import {
  approveMemberRequestInCloud,
  createCompletionLogInCloud,
  deleteApprovedMemberInCloud,
  deleteCompletionLogInCloud,
  deleteGoogleEmailIndexByEmail,
  deleteStaffDirectoryInCloud,
  deleteStaffEmailClaimInCloud,
  deleteStaffTargetInCloud,
  fetchStaffDirectoryByNikInCloud,
  findStaffDirectoryByEmailInCloud,
  getStaffDirectoryDocId,
  getStaffMissionDocId,
  hasGoogleEmailIndexForStaffInCloud,
  markCompletionLogReadInCloud,
  rebuildLoginIndexesInCloud,
  registerStaffWithDirectoryInCloud,
  rejectAccessRequestInCloud,
  resetStaffEmailBindingInCloud,
  saveAccessCodeToCloud,
  type RebuildLoginIndexesResult,
  saveAdmChecklistToCloud,
  saveBranchConfigToCloud,
  saveBranchSheetsToCloud,
  saveStaffMissionBoardToCloud,
  SHEET_DOC_ID_MAP,
  submitStaffTargetInCloud,
  updateApprovedMemberInCloud,
  updateStaffDirectoryEmailByAdmin,
  updateStaffMissionCompletionInCloud,
  upsertStaffDirectoryInCloud,
  type CloudAccessRequestDoc,
  type CloudApprovedMemberDoc,
  type CloudStaffDirectoryDoc,
  type CloudStaffEmailClaimDoc,
} from './services/branchSync';
import type {
  AdmChecklistMap,
  AdminNotification,
  ExcelDataState,
  ExcelSheetsMap,
  FloatingNotificationItem,
  GenericSheetRow,
  MarginTables,
  NotificationSettings,
  OwnerConfig,
  ParEstimationEntry,
  RegisteredAccount,
  RekapRow,
  SettingsSection,
  StaffMember,
  StaffMissionBoard,
  StaffMissionItem,
  StaffTargetReport,
  ToastMessage,
  UserProfile,
  ViewId,
} from './types/branch';
import { normalizeAccessCode, normalizeNikText } from './utils/authCrypto';
import {
  isManagerOrAdminProfile,
  isMsaOrFsaPosition,
  isMsaOrFsaProfile,
  normalizeRekapSheetRows,
  parseWorkbookArrayBuffer,
} from './utils/excelParser';
import { formatNowShort, formatUploadDateTime } from './utils/formatters';
import {
  getNotificationSoundLabel,
  normalizeNotificationSound,
  playNotificationSound,
  showSystemDeviceNotification,
} from './utils/notificationSound';
import { getStaffReminderSummary } from './utils/staffReminders';

const APP_STORAGE_KEY = 'my_branch_app_state_v1';
const SESSION_STORAGE_KEY = 'my_branch_saved_session_v1';
const LOGGED_OUT_STORAGE_KEY = 'my_branch_logged_out_v1';
const NOTIF_CHANNEL_NAME = 'my_branch_notif_prefs_v1';
const STAFF_MISSIONS_STORAGE_KEY = 'my_branch_staff_missions_v1';
const STAFF_TARGETS_STORAGE_KEY = 'mybranch_staff_targets_v1';
const LAST_SHARE_REV_STORAGE_KEY = 'my_branch_last_share_rev_v1';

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
  legacySeedStaffCleaned?: boolean;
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
    legacySeedStaffCleaned: true,
  };

  try {
    let wasLegacySeedCleaned = false;
    const saved = localStorage.getItem(APP_STORAGE_KEY);
    if (saved) {
      const parsed = JSON.parse(saved);
      wasLegacySeedCleaned = Boolean(parsed.legacySeedStaffCleaned);
      if (parsed.profile) {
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
    }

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
  const [profile, setProfile] = useState<UserProfile>(initial.profile);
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
    try {
      return localStorage.getItem(LOGGED_OUT_STORAGE_KEY) === '1';
    } catch {
      return false;
    }
  });
  const [branchNotes, setBranchNotes] = useState<string[]>(initial.branchNotes);
  const [admChecklist, setAdmChecklist] = useState<AdmChecklistMap>(
    initial.admChecklist
  );
  const [adminNotifications, setAdminNotifications] = useState<
    AdminNotification[]
  >(initial.adminNotifications);
  const [staffTargets, setStaffTargets] = useState<StaffTargetReport[]>(() =>
    loadInitialStaffTargets()
  );
  const [staffMissions, setStaffMissions] = useState<
    Record<string, StaffMissionBoard>
  >(() => loadInitialStaffMissions());
  const [notificationSettings, setNotificationSettings] =
    useState<NotificationSettings>(initial.notificationSettings);

  const [settingsOpen, setSettingsOpen] = useState<boolean>(false);
  const [settingsSection, setSettingsSection] =
    useState<SettingsSection>('menu');
  const [progresFullscreen, setProgresFullscreen] = useState<boolean>(false);
  const [toasts, setToasts] = useState<ToastMessage[]>([]);
  const [floatingNotif, setFloatingNotif] =
    useState<FloatingNotificationItem | null>(null);

  // Firebase Auth & Cloud Sync State
  const [cloudUser, setCloudUser] = useState<User | null>(null);
  const [isCloudAdmin, setIsCloudAdmin] = useState<boolean>(false);
  const [isMsaFsaCloudDelegate, setIsMsaFsaCloudDelegate] =
    useState<boolean>(false);
  const [cloudAccessStatus, setCloudAccessStatus] = useState<
    'GUEST' | 'ADMIN' | 'APPROVED' | 'PENDING' | 'REJECTED'
  >('GUEST');
  const [cloudMembers, setCloudMembers] = useState<CloudApprovedMemberDoc[]>(
    []
  );
  const [cloudRequests, setCloudRequests] = useState<CloudAccessRequestDoc[]>(
    []
  );
  const [cloudLogsMeta, setCloudLogsMeta] = useState<
    CloudCompletionLogEntry[]
  >([]);
  const [isBroadcastingResults, setIsBroadcastingResults] =
    useState<boolean>(false);
  const { hasPendingUpdate, applyUpdate } = usePWAOfflineStatus();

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
  const lastSeenShareRevisionRef = useRef<number>((() => {
    try {
      return Number(localStorage.getItem(LAST_SHARE_REV_STORAGE_KEY) || '0') || 0;
    } catch {
      return 0;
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
      const payload: PersistedState = {
        profile,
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
        legacySeedStaffCleaned: true,
      };
      localStorage.setItem(APP_STORAGE_KEY, JSON.stringify(payload));
      if (isLoggedOut) {
        localStorage.setItem(LOGGED_OUT_STORAGE_KEY, '1');
      } else {
        localStorage.removeItem(LOGGED_OUT_STORAGE_KEY);
      }
      if (!isLoggedOut && profile.saveSession !== false) {
        localStorage.setItem(
          SESSION_STORAGE_KEY,
          JSON.stringify({
            profile,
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
        STAFF_MISSIONS_STORAGE_KEY,
        JSON.stringify(staffMissions)
      );
    } catch {
      // ignore storage quota errors
    }
  }, [staffMissions]);

  // 1. Firebase Auth Listener
  useEffect(() => {
    const unsubAuth = onAuthStateChanged(auth, async (user) => {
      setCloudUser(user);
      if (!user) {
        setIsCloudAdmin(false);
        setIsMsaFsaCloudDelegate(false);
        setCloudAccessStatus('GUEST');
        setCloudMembers([]);
        setCloudRequests([]);
        setCloudLogsMeta([]);
        touchedLoginUidRef.current = null;
        appliedAuthUidRef.current = null;
        autoBoundDirUidRef.current = null;
        return;
      }

      const isBootstrap =
        user.email?.trim().toLowerCase() === BOOTSTRAP_ADMIN_EMAIL.toLowerCase() &&
        user.emailVerified === true;

      if (isBootstrap) {
        setIsCloudAdmin(true);
        setIsMsaFsaCloudDelegate(false);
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
        return;
      }

      try {
        const adminSnap = await getDoc(doc(db, 'admins', user.uid));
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
              // ignore if no member profile
            }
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
          return;
        }
      } catch (err) {
        console.warn('Pemeriksaan role admin dilewati:', err);
      }

      setIsCloudAdmin(false);
    });

    return () => unsubAuth();
  }, []);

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
            const msaFsaDelegate = isMsaOrFsaPosition(data.position);
            setIsMsaFsaCloudDelegate(msaFsaDelegate);
            const accessMode: 'FULL' | 'SELECTED' = msaFsaDelegate
              ? 'FULL'
              : data.accessMode || 'SELECTED';
            const assignedStaff =
              accessMode === 'FULL' ? 'ALL' : data.assignedStaff || data.name;
            const roleLabel =
              accessMode === 'FULL'
                ? `${data.position || 'STAF'} (Akses Full)`
                : data.position || 'Staf Lapangan';

            setProfile((prev) => ({
              ...prev,
              name: data.name || prev.name,
              nik: data.nik || '-',
              position: data.position || 'STAF LAPANG',
              idTitle: `${data.nik || '-'} · ${data.position || 'STAF'}`,
              role: roleLabel,
              accessMode,
              assignedStaff,
              saveSession: data.savedSession !== false,
            }));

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
            void tryAutoBindFromDirectory();
          }
        } else {
          hasApproved = false;
          setIsMsaFsaCloudDelegate(false);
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
      (cloudAccessStatus === 'ADMIN' ||
        (cloudAccessStatus === 'APPROVED' && isMsaFsaCloudDelegate))
  );
  const isPrimaryOwner = cloudUser
    ? isPrimaryBootstrapAdmin
    : !isMsaOrFsaProfile(profile) &&
      normalizeNikText(profile.nik) === normalizeNikText(ownerConfig.nik);

  // 3. Branch Data Real-Time Sync (Admin, MSA/FSA Delegate & Approved Members)
  useEffect(() => {
    const canReadBranch =
      cloudUser &&
      (cloudAccessStatus === 'ADMIN' || cloudAccessStatus === 'APPROVED');
    if (!canReadBranch) return;

    const unsubs: (() => void)[] = [];

    // a. branchConfig/main
    unsubs.push(
      onSnapshot(
        doc(db, 'branchConfig', 'main'),
        (snap) => {
          if (!snap.exists()) return;
          const data = snap.data();
          if (Array.isArray(data.branchNotes)) {
            setBranchNotes(data.branchNotes as string[]);
          }
          if (data.marginTables && typeof data.marginTables === 'object') {
            setMarginTables(data.marginTables as MarginTables);
          }
          if (typeof data.notificationSound === 'string') {
            const syncedSound = normalizeNotificationSound(
              data.notificationSound
            );
            setNotificationSettings((prev) =>
              prev.sound === syncedSound
                ? prev
                : { ...prev, sound: syncedSound }
            );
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
            typeof data.sharedByName === 'string'
              ? data.sharedByName
              : undefined;

          setExcelData((prev) => ({
            ...prev,
            fileName:
              typeof data.fileName === 'string' ? data.fileName : prev.fileName,
            uploadedAt:
              typeof data.uploadedAt === 'string'
                ? data.uploadedAt
                : prev.uploadedAt,
            shareRevision: incomingShareRev ?? prev.shareRevision,
            sharedAtLabel: incomingSharedAt ?? prev.sharedAtLabel,
            sharedByName: incomingSharedBy ?? prev.sharedByName,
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
            incomingShareRev > lastSeenShareRevisionRef.current
          ) {
            lastSeenShareRevisionRef.current = incomingShareRev;
            try {
              localStorage.setItem(
                LAST_SHARE_REV_STORAGE_KEY,
                String(incomingShareRev)
              );
            } catch {
              // ignore storage quota errors
            }
            if (data.updatedByUid !== cloudUser.uid) {
              const fileLabel =
                typeof data.fileName === 'string' && data.fileName
                  ? data.fileName
                  : 'Laporan Cabang';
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
        (error) => {
          handleFirestoreError(error, OperationType.GET, 'branchConfig/main');
        }
      )
    );

    // b. branchSheets/* (all 7 sheets via explicit get listeners)
    (
      Object.entries(SHEET_DOC_ID_MAP) as [keyof ExcelSheetsMap, string][]
    ).forEach(([sheetKey, docId]) => {
      unsubs.push(
        onSnapshot(
          doc(db, 'branchSheets', docId),
          (snap) => {
            if (!snap.exists()) return;
            const data = snap.data();
            const rows = Array.isArray(data.rows) ? data.rows : [];
            setExcelData((prev) => ({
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

    // c. admState/checklist
    unsubs.push(
      onSnapshot(
        doc(db, 'admState', 'checklist'),
        (snap) => {
          if (!snap.exists()) return;
          const data = snap.data();
          if (data.items && typeof data.items === 'object') {
            setAdmChecklist(data.items as AdmChecklistMap);
          }
        },
        (error) => {
          handleFirestoreError(error, OperationType.GET, 'admState/checklist');
        }
      )
    );

    // d. completionLogs
    const logsQuery = isCloudManagerCapable
      ? query(
          collection(db, 'completionLogs'),
          where('adminEmail', '==', BOOTSTRAP_ADMIN_EMAIL)
        )
      : query(
          collection(db, 'completionLogs'),
          where('createdByUid', '==', cloudUser.uid)
        );

    unsubs.push(
      onSnapshot(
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
          handleFirestoreError(error, OperationType.LIST, 'completionLogs');
        }
      )
    );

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
        parNaikAgt: String(raw.parNaikAgt || '0'),
        parNaikOs: String(raw.parNaikOs || '0'),
        ...(parNaikItems ? { parNaikItems } : {}),
        parTurunAgt: String(raw.parTurunAgt || '0'),
        parTurunOs: String(raw.parTurunOs || '0'),
        ...(parTurunItems ? { parTurunItems } : {}),
        netParAgt: String(raw.netParAgt || '0'),
        netParOs: String(raw.netParOs || '0'),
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

    if (isCloudManagerCapable) {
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
    isPrimaryBootstrapAdmin,
    showToast,
  ]);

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
    try {
      if (auth.currentUser) {
        await signOut(auth);
      }
    } catch (err) {
      console.error('Logout signOut error:', err);
    }
    reminderKeyShownRef.current = '';
    resetNavToRoot();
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
    }) => {
      if (!cloudUser || !isCloudManagerCapable) return;
      const baseProfile = overrides?.profile || profile;
      const branchProfile: UserProfile = isPrimaryBootstrapAdmin
        ? baseProfile
        : {
            ...baseProfile,
            name: ownerConfig.name.toUpperCase(),
            idTitle: `${ownerConfig.nik} · Manager Cabang`,
          };
      try {
        await saveBranchConfigToCloud({
          uid: cloudUser.uid,
          profile: branchProfile,
          excelData: overrides?.excelData || excelData,
          branchNotes: overrides?.branchNotes || branchNotes,
          marginTables: overrides?.marginTables || marginTables,
          notificationSound:
            overrides?.notificationSound ?? notificationSettings.sound,
        });
      } catch (err) {
        console.error(err);
        showToast(
          'Sinkron Cloud Tertunda',
          'Perubahan tersimpan lokal, namun gagal diunggah ke cloud.',
          'warning'
        );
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
      showToast,
    ]
  );

  // Automatic due reminder popup & sound when ADM or follow-up items exist
  useEffect(() => {
    if (isLoggedOut || !notificationSettings.notifyDueReminder) {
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

    const summary = getStaffReminderSummary(
      excelData.sheets,
      admChecklist,
      profile
    );
    const sessionKey = `${summary.todayDateKey}|${profile.nik}|${excelData.fileName}|${excelData.uploadedAt}`;
    if (reminderKeyShownRef.current === sessionKey) return;

    if (!hasManagerOrFullAccess) {
      if (!summary.hasStaffReminder) return;

      reminderKeyShownRef.current = sessionKey;
      const parts: string[] = [];
      if (summary.todayAdmCount > 0) {
        parts.push(`${summary.todayAdmCount} kekurangan ADM hari ini`);
      } else if (summary.pendingAdmTotal > 0) {
        parts.push(`${summary.pendingAdmTotal} kekurangan ADM belum selesai`);
      }
      if (summary.todayMonCount > 0) {
        parts.push(`${summary.todayMonCount} jadwal monitoring/tindak lanjut`);
      }
      if (summary.monWithNoteCount > 0) {
        parts.push(`${summary.monWithNoteCount} catatan tindak lanjut`);
      }

      emitRichNotification({
        kind: 'reminder',
        badge: 'PENGINGAT ADM',
        title: `Pengingat Staf · ${summary.todayWeekdayLabel}`,
        message: `Anda memiliki ${parts.join(' dan ')} berdasarkan data terbaru.`,
        tag: `mybranch-staff-adm-reminder-${summary.todayDateKey}`,
        actionLabel: 'Cek Sekarang',
        targetView: 'adm',
      });
      return;
    }

    if (summary.pendingAdmTotal === 0 && summary.parCount === 0) return;

    reminderKeyShownRef.current = sessionKey;
    emitRichNotification({
      kind: 'reminder',
      badge: 'PENGINGAT',
      title: 'Tindak Lanjut ADM & PAR',
      message: `Ada ${summary.pendingAdmTotal} berkas ADM tertunda dan ${summary.parCount} catatan PAR aktif di laporan terbaru.`,
      tag: 'mybranch-due-reminder',
      actionLabel: 'Cek Sekarang',
      targetView: 'adm',
    });
  }, [
    isLoggedOut,
    notificationSettings.notifyDueReminder,
    excelData.fileName,
    excelData.uploadedAt,
    excelData.sheets,
    admChecklist,
    profile,
    cloudAccessStatus,
    emitRichNotification,
  ]);

  const handleNavigate = (view: ViewId) => {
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
    const canOpenRestricted =
      isManagerOrAdminProfile(profile, cloudAccessStatus) ||
      profile.accessMode === 'FULL';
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
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const buffer = e.target?.result as ArrayBuffer;
        if (!buffer) return;
        const { sheets, sheetCount } = parseWorkbookArrayBuffer(buffer);
        const timeStr = formatUploadDateTime();
        const shareRevision = Date.now();
        const sharedByName = profile.name || ownerConfig.name;

        const nextExcel: ExcelDataState = {
          fileName: file.name,
          uploadedAt: timeStr,
          shareRevision,
          sharedAtLabel: timeStr,
          sharedByName,
          sheets,
        };
        const nextProfile: UserProfile = {
          ...profile,
          lastUpdate: `Update ${timeStr}`,
        };

        setExcelData(nextExcel);
        setProfile(nextProfile);

        if (cloudUser && isCloudManagerCapable) {
          lastSeenShareRevisionRef.current = shareRevision;
          try {
            localStorage.setItem(
              LAST_SHARE_REV_STORAGE_KEY,
              String(shareRevision)
            );
          } catch {
            // ignore storage quota errors
          }
          const cloudConfigProfile: UserProfile = isPrimaryBootstrapAdmin
            ? nextProfile
            : {
                ...nextProfile,
                name: ownerConfig.name.toUpperCase(),
                idTitle: `${ownerConfig.nik} · Manager Cabang`,
              };
          const syncPromise = Promise.all([
            saveBranchConfigToCloud({
              uid: cloudUser.uid,
              profile: cloudConfigProfile,
              excelData: nextExcel,
              branchNotes,
              marginTables,
              notificationSound: notificationSettings.sound,
              shareRevision,
              sharedAtLabel: timeStr,
              sharedByName,
            }),
            saveBranchSheetsToCloud({
              uid: cloudUser.uid,
              excelData: nextExcel,
            }),
          ]);

          if (!navigator.onLine) {
            void syncPromise.catch((err) => console.error(err));
            showToast(
              'Data Tersimpan Offline',
              `File "${file.name}" (${sheetCount} sheet) tersimpan di perangkat dan akan tersinkron otomatis saat internet kembali aktif.`
            );
            return;
          }

          await syncPromise;
          showToast(
            'Upload & Sinkron Online Berhasil!',
            `File "${file.name}" (${sheetCount} sheet) telah dibagikan ke seluruh HP staf.`
          );
          return;
        }

        showToast(
          'Upload Lokal Berhasil — Sinkron Cloud Belum Aktif',
          `File "${file.name}" (${sheetCount} sheet) dimuat lokal. Hubungkan akun Google Manajer / MSA / FSA untuk membagikan ke staf.`,
          'warning'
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

    setIsBroadcastingResults(true);
    try {
      const sharedAtLabel = formatUploadDateTime();
      const shareRevision = Date.now();
      const sharedByName = profile.name || ownerConfig.name;
      lastSeenShareRevisionRef.current = shareRevision;
      try {
        localStorage.setItem(LAST_SHARE_REV_STORAGE_KEY, String(shareRevision));
      } catch {
        // ignore storage quota errors
      }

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

      setExcelData(nextExcel);
      setProfile(nextProfile);

      const cloudConfigProfile: UserProfile = isPrimaryBootstrapAdmin
        ? nextProfile
        : {
            ...nextProfile,
            name: ownerConfig.name.toUpperCase(),
            idTitle: `${ownerConfig.nik} · Manager Cabang`,
          };

      await Promise.all([
        saveBranchConfigToCloud({
          uid: cloudUser.uid,
          profile: cloudConfigProfile,
          excelData: nextExcel,
          branchNotes,
          marginTables,
          notificationSound: notificationSettings.sound,
          shareRevision,
          sharedAtLabel,
          sharedByName,
        }),
        saveBranchSheetsToCloud({
          uid: cloudUser.uid,
          excelData: nextExcel,
        }),
      ]);

      showToast(
        'Hasil Dibagikan ke Semua Staf',
        `Pembaruan laporan "${excelData.fileName}" (${sharedAtLabel}) telah dikirim ke aplikasi seluruh staf.`
      );
    } catch (err) {
      console.error(err);
      showToast(
        'Gagal Membagikan Hasil',
        'Periksa koneksi internet Anda lalu coba kirim ulang.',
        'error'
      );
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
    const ownerNorm = normalizeNikText(ownerConfig.nik);
    const nextExcel: ExcelDataState = {
      fileName: '',
      uploadedAt: '',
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
    setExcelData(nextExcel);
    setProfile(nextProfile);
    setAdmChecklist({});
    setAdminNotifications([]);
    setStaffList(buildOwnerOnlyStaffList());
    setRegisteredAccounts((prev) =>
      prev.filter((acc) => normalizeNikText(acc.nik) === ownerNorm)
    );

    if (cloudUser && isCloudManagerCapable) {
      const cloudConfigProfile: UserProfile = isPrimaryBootstrapAdmin
        ? nextProfile
        : {
            ...nextProfile,
            name: ownerConfig.name.toUpperCase(),
            idTitle: `${ownerConfig.nik} · Manager Cabang`,
          };
      const clearPromises: Promise<unknown>[] = [
        saveBranchConfigToCloud({
          uid: cloudUser.uid,
          profile: cloudConfigProfile,
          excelData: nextExcel,
          branchNotes,
          marginTables,
          notificationSound: notificationSettings.sound,
        }),
        saveBranchSheetsToCloud({
          uid: cloudUser.uid,
          excelData: nextExcel,
        }),
        saveAdmChecklistToCloud({
          uid: cloudUser.uid,
          items: {},
        }),
      ];
      cloudLogsMeta.forEach((entry) => {
        clearPromises.push(deleteCompletionLogInCloud(entry.docId));
      });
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
          clearPromises.push(
            deleteStaffDirectoryInCloud(st.nik, st.name, st.email)
          );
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
          clearPromises.push(deleteApprovedMemberInCloud(m.uid));
          if (m.email) {
            clearPromises.push(deleteGoogleEmailIndexByEmail(m.email));
          }
        });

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
      'Reset Data Berhasil',
      'Seluruh data Excel/CSV lama, catatan ADM, dan daftar staf telah dibersihkan. Data Target Operasional tetap tersimpan.',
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
    systemNote: string
  ) => {
    const current = admChecklist[rowKey] || { done: false, note: '' };
    const nextChecklist: AdmChecklistMap = {
      ...admChecklist,
      [rowKey]: { ...current, done: isChecked },
    };
    setAdmChecklist(nextChecklist);

    if (
      cloudUser &&
      (cloudAccessStatus === 'ADMIN' || cloudAccessStatus === 'APPROVED')
    ) {
      void saveAdmChecklistToCloud({
        uid: cloudUser.uid,
        items: nextChecklist,
      }).catch((err) => console.error(err));
    }

    if (isChecked) {
      const now = new Date();
      const timeStr = `${String(now.getDate()).padStart(2, '0')}/${String(
        now.getMonth() + 1
      ).padStart(2, '0')}/${now.getFullYear()} ${String(
        now.getHours()
      ).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
      const manualNote = (current.note || '').trim();
      const ketDisplay = manualNote || systemNote || 'Sudah dikerjakan';

      const notifItem: AdminNotification = {
        id: Date.now(),
        rowKey,
        category,
        anggota: anggota || '-',
        center: center || '-',
        staffName: staffName || profile.name,
        checkedBy: profile.name,
        systemNote: systemNote || '',
        manualNote,
        time: timeStr,
        readByAdmin: false,
      };

      setAdminNotifications((prev) => [notifItem, ...prev]);

      if (
        cloudUser &&
        (cloudAccessStatus === 'ADMIN' || cloudAccessStatus === 'APPROVED')
      ) {
        void createCompletionLogInCloud({
          uid: cloudUser.uid,
          notification: notifItem,
        }).catch((err) => console.error(err));
      }

      const isMgrOrAdm = isManagerOrAdminProfile(profile, cloudAccessStatus);
      if (notificationSettings.notifyStaffCompletion) {
        emitRichNotification({
          kind: 'staff',
          badge: isMgrOrAdm ? 'LAPORAN STAF' : 'TERKIRIM',
          title: isMgrOrAdm
            ? `${category} Selesai — ${anggota}`
            : 'Terkirim ke Admin & Manajer',
          message: `${anggota} (Ctr ${center || '-'}) oleh ${
            staffName || profile.name
          }. Ket: ${ketDisplay}`,
          tag: `mybranch-adm-${rowKey}`,
          actionLabel: isMgrOrAdm ? 'Lihat Log' : undefined,
          targetSection: isMgrOrAdm ? 'notif' : undefined,
        });
      } else {
        showToast(
          isMgrOrAdm
            ? `Notifikasi Admin/Manajer: ${category} Selesai`
            : 'Terkirim ke Admin & Manajer',
          `${anggota} (Ctr ${center || '-'}) · Staf: ${
            staffName || profile.name
          } · Ket: ${ketDisplay}`,
          isMgrOrAdm ? 'success' : 'info'
        );
      }
    }
  };

  const handleUpdateAdmManualNote = (rowKey: string, noteVal: string) => {
    const current = admChecklist[rowKey] || { done: false, note: '' };
    const nextChecklist: AdmChecklistMap = {
      ...admChecklist,
      [rowKey]: { ...current, note: noteVal },
    };
    setAdmChecklist(nextChecklist);
    setAdminNotifications((prev) =>
      prev.map((n) =>
        n.rowKey === rowKey ? { ...n, manualNote: noteVal.trim() } : n
      )
    );

    if (
      cloudUser &&
      (cloudAccessStatus === 'ADMIN' || cloudAccessStatus === 'APPROVED')
    ) {
      void saveAdmChecklistToCloud({
        uid: cloudUser.uid,
        items: nextChecklist,
      }).catch((err) => console.error(err));
    }
  };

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

    if (cloudUser && isCloudManagerCapable) {
      cloudLogsMeta
        .filter((entry) => !entry.notification.readByAdmin)
        .forEach((entry) => {
          void markCompletionLogReadInCloud(entry.docId).catch((err) =>
            console.error(err)
          );
        });
    }
  }, [profile, cloudAccessStatus, cloudUser, isCloudManagerCapable, cloudLogsMeta]);

  const handleSwitchAccountRole = (
    name: string,
    idTitle: string,
    role: string,
    nik: string,
    accessMode: 'FULL' | 'SELECTED',
    assignedStaff: string,
    saveSession: boolean
  ) => {
    const nowStr = formatNowShort();
    setProfile((prev) => ({
      ...prev,
      name,
      nik: nik || prev.nik || '-',
      idTitle,
      role,
      accessMode,
      assignedStaff: assignedStaff || name,
      saveSession,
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

    const isManagerOrAdmin =
      isManagerOrAdminProfile(
        { ...profile, role, accessMode },
        cloudAccessStatus
      ) || accessMode === 'FULL';
    const unread = adminNotifications.filter((n) => !n.readByAdmin);
    if (isManagerOrAdmin && unread.length > 0) {
      const latest = unread[0];
      const ket = latest.manualNote || latest.systemNote || 'Sudah dikerjakan';
      showToast(
        `Ada ${unread.length} Laporan Selesai dari Staf`,
        `Terbaru: ${latest.anggota} (${latest.category}) oleh ${latest.staffName} — Ket: ${ket}`,
        'success'
      );
    } else {
      const accDesc =
        accessMode === 'FULL'
          ? 'Akses Full'
          : `Akses Terbatas (${assignedStaff || name})`;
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
    const accessMode =
      isOwnerStaff || isMsaOrFsaPosition(st.position)
        ? 'FULL'
        : st.accessMode || (st.position === 'ASMEN' ? 'FULL' : 'SELECTED');
    const assignedStaff =
      accessMode === 'FULL' ? 'ALL' : st.assignedStaff || st.name;
    const roleLabel = isOwnerStaff
      ? 'Manager Cabang'
      : accessMode === 'FULL'
      ? `${st.position || 'STAF'} (Akses Full)`
      : st.position || 'Staf Lapangan';
    const idTitleLabel = isOwnerStaff
      ? `${st.nik || ownerConfig.nik} · Manager Cabang`
      : `${st.nik || '-'} · ${st.position || 'STAF'}`;

    handleSwitchAccountRole(
      st.name,
      idTitleLabel,
      roleLabel,
      st.nik || '-',
      accessMode,
      assignedStaff,
      st.savedSession !== false
    );
  };

  const isManagerOrAdmin = isManagerOrAdminProfile(profile, cloudAccessStatus);
  const hasFullAccessOrManager =
    isManagerOrAdmin || profile.accessMode === 'FULL';
  const unreadNotifCount = hasFullAccessOrManager
    ? adminNotifications.filter((n) => !n.readByAdmin).length
    : 0;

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

  if (isLoggedOut) {
    return (
      <>
        {hasPendingUpdate && (
          <div className="sticky top-0 z-50 bg-[#0f5c63] text-white px-4 py-2.5 shadow-md border-b border-teal-800">
            <div className="max-w-7xl mx-auto flex items-center justify-between gap-3">
              <div className="flex items-center gap-2 text-xs sm:text-sm font-bold">
                <RefreshCw className="w-4 h-4 shrink-0 animate-spin" />
                <span>Pembaruan aplikasi tersedia, muat ulang sekarang</span>
              </div>
              <button
                type="button"
                onClick={() => void applyUpdate()}
                className="px-3.5 py-1.5 rounded-lg bg-white text-[#0f5c63] hover:bg-teal-50 text-xs font-extrabold shrink-0 cursor-pointer transition-colors"
              >
                Muat Ulang
              </button>
            </div>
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
            const resolvedAccess: 'FULL' | 'SELECTED' =
              isOwnerAccount || isMsaOrFsaPosition(resolvedPos)
                ? 'FULL'
                : payload.accessMode || 'SELECTED';
            const resolvedAssigned =
              resolvedAccess === 'FULL'
                ? 'ALL'
                : payload.assignedStaff || resolvedName;
            const resolvedRole = isOwnerAccount
              ? 'Manager Cabang'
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

            setProfile((prev) => ({
              ...prev,
              name: resolvedName,
              nik: isOwnerAccount ? resolvedOwnerNik : payload.nik,
              position: resolvedPos,
              idTitle: resolvedIdTitle,
              role: resolvedRole,
              accessMode: resolvedAccess,
              assignedStaff: resolvedAssigned,
              saveSession: payload.savedSession !== false,
            }));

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
    <div className="min-h-screen flex flex-col bg-[#F4F6F7] text-slate-900">
      <OfflineIndicator />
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
        onNavigate={handleNavigate}
        onOpenSettings={() => handleOpenSettingsSection('menu')}
      />

      {hasPendingUpdate && (
        <div className="sticky top-0 z-40 bg-[#0f5c63] text-white px-4 py-2.5 shadow-md border-b border-teal-800">
          <div className="max-w-7xl mx-auto flex items-center justify-between gap-3">
            <div className="flex items-center gap-2 text-xs sm:text-sm font-bold">
              <RefreshCw className="w-4 h-4 shrink-0 animate-spin" />
              <span>Pembaruan aplikasi tersedia, muat ulang sekarang</span>
            </div>
            <button
              type="button"
              onClick={() => void applyUpdate()}
              className="px-3.5 py-1.5 rounded-lg bg-white text-[#0f5c63] hover:bg-teal-50 text-xs font-extrabold shrink-0 cursor-pointer transition-colors"
            >
              Muat Ulang
            </button>
          </div>
        </div>
      )}

      {/* Main Content */}
      <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 py-6 sm:py-8 space-y-6">
        {currentView === 'home' && (
          <HomeView
            profile={profile}
            excelData={excelData}
            adminNotifications={adminNotifications}
            cloudAccessStatus={cloudAccessStatus}
            onNavigate={handleNavigate}
            onOpenSettingsSection={handleOpenSettingsSection}
          />
        )}

        {currentView === 'kalkulator' && (
          <CalculatorView marginTables={marginTables} />
        )}

        {currentView === 'progres' && (
          <ProgresView
            sheets={excelData.sheets}
            profile={profile}
            isManagerOrAdmin={isManagerOrAdmin}
            fullscreen={progresFullscreen}
            onSetFullscreen={handleSetProgresFullscreen}
            staffMissions={staffMissions}
            onAddStaffMission={async (staffName, text) => {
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
          <PencairanView sheets={excelData.sheets} profile={profile} />
        )}

        {currentView === 'par' && (
          <ParView sheets={excelData.sheets} profile={profile} />
        )}

        {currentView === 'adm' && (
          <AdmView
            sheets={excelData.sheets}
            profile={profile}
            admChecklist={admChecklist}
            onToggleDone={handleToggleAdmDone}
            onUpdateManualNote={handleUpdateAdmManualNote}
          />
        )}

        {currentView === 'lainlain' && (
          <LainLainView
            profile={profile}
            isManagerOrAdmin={isManagerOrAdmin}
            cloudUserUid={cloudUser?.uid || null}
            branchNotes={branchNotes}
            sheets={excelData.sheets}
            staffTargets={staffTargets}
            onSubmitTarget={async (input) => {
              const id = `tgt_${Date.now()}_${Math.random()
                .toString(36)
                .slice(2, 7)}`;
              const sentAtLabel = formatNowShort();
              const newItem: StaffTargetReport = {
                id,
                createdByUid: cloudUser ? cloudUser.uid : 'local',
                staffName: profile.name || 'STAF',
                staffNik: profile.nik || '-',
                am: input.am,
                ak: input.ak,
                monitoring: input.monitoring,
                tpk: input.tpk,
                parNaikAgt: input.parNaikAgt,
                parNaikOs: input.parNaikOs,
                parNaikItems: input.parNaikItems,
                parTurunAgt: input.parTurunAgt,
                parTurunOs: input.parTurunOs,
                parTurunItems: input.parTurunItems,
                netParAgt: input.netParAgt,
                netParOs: input.netParOs,
                rencanaTarget: input.rencanaTarget,
                status: 'SENT',
                sentAtLabel,
                createdAtLabel: sentAtLabel,
                createdAtMs: Date.now(),
              };

              const targetNameKey = newItem.staffName.trim().toUpperCase();
              setStaffTargets((prev) => [
                newItem,
                ...prev.filter(
                  (item) =>
                    item.staffName.trim().toUpperCase() !== targetNameKey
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
                    `Data target ${newItem.staffName} tersimpan di perangkat dan akan otomatis dikirim ke Manajer saat koneksi online.`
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
                `Data target ${newItem.staffName} otomatis tersimpan dan terkirim ke Manajer.`
              );
            }}
            onDeleteTarget={async (targetId) => {
              const targetItem = staffTargets.find((t) => t.id === targetId);
              const nameKey = targetItem?.staffName.trim().toUpperCase() || '';
              const deletableItems = staffTargets.filter(
                (t) =>
                  (t.id === targetId ||
                    (nameKey &&
                      t.staffName.trim().toUpperCase() === nameKey)) &&
                  (isManagerOrAdmin ||
                    !cloudUser ||
                    t.createdByUid === cloudUser.uid ||
                    t.createdByUid === 'local')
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
                'Target Dihapus',
                targetItem
                  ? `Data target ${targetItem.staffName} telah dihapus.`
                  : 'Data target operasional telah dihapus.',
                'info'
              );
            }}
            onClearAllTargets={async () => {
              if (!isManagerOrAdmin) return;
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
              const nextNotes = [note, ...branchNotes];
              setBranchNotes(nextNotes);
              void syncBranchConfigIfAdmin({ branchNotes: nextNotes });
              showToast(
                'Catatan Ditambahkan',
                'Pengumuman cabang baru telah disimpan.'
              );
            }}
            onDeleteNote={(idx) => {
              const nextNotes = branchNotes.filter((_, i) => i !== idx);
              setBranchNotes(nextNotes);
              void syncBranchConfigIfAdmin({ branchNotes: nextNotes });
            }}
          />
        )}
      </main>

      {/* Settings Modal */}
      <SettingsModal
        open={settingsOpen}
        section={settingsSection}
        profile={profile}
        ownerConfig={ownerConfig}
        excelData={excelData}
        staffList={staffList}
        marginTables={marginTables}
        adminNotifications={adminNotifications}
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
          const nextAccessMode: 'FULL' | 'SELECTED' = isMsaOrFsaPosition(
            cleanPos
          )
            ? 'FULL'
            : cleanPos === 'MANAJER' || cleanPos === 'ASMEN'
            ? 'FULL'
            : targetSt.accessMode || 'SELECTED';
          const nextAssigned =
            nextAccessMode === 'FULL'
              ? 'ALL'
              : targetSt.assignedStaff && targetSt.assignedStaff !== 'ALL'
              ? targetSt.assignedStaff
              : targetSt.name;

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

          if (
            targetSt.nik &&
            normalizeNikText(profile.nik) === normalizeNikText(targetSt.nik)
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
            const effectiveAccess: 'FULL' | 'SELECTED' = isMsaOrFsaPosition(
              position
            )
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
              nextPatch.accessMode === 'FULL'
            ) {
              nextPatch.accessMode = 'FULL';
              nextPatch.assignedStaff = 'ALL';
            }
            await updateApprovedMemberInCloud(member, nextPatch);
            if (member.nik) {
              const matchedLocal = staffList.find(
                (st) => normalizeNikText(st.nik) === normalizeNikText(member.nik)
              );
              if (matchedLocal && !matchedLocal.isOwner) {
                void upsertStaffDirectoryInCloud({
                  nik: matchedLocal.nik,
                  name: matchedLocal.name,
                  position: nextPatch.position || matchedLocal.position,
                  accessMode:
                    nextPatch.accessMode || matchedLocal.accessMode || 'SELECTED',
                  assignedStaff:
                    nextPatch.assignedStaff ||
                    matchedLocal.assignedStaff ||
                    matchedLocal.name,
                  savedSession: matchedLocal.savedSession !== false,
                  isOwner: false,
                }).catch((err) => console.error(err));
              }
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

          const resolvedAccess: 'FULL' | 'SELECTED' = isMsaOrFsaPosition(
            newStaff.position
          )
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
              email: '',
            },
          ]);

          if (cloudUser && isCloudManagerCapable) {
            void upsertStaffDirectoryInCloud({
              nik: cleanNik,
              name: cleanName,
              position: newStaff.position,
              accessMode: resolvedAccess,
              assignedStaff: resolvedAssigned,
              savedSession: newStaff.savedSession,
              isOwner: false,
              email: '',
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
          const effectiveAccess: 'FULL' | 'SELECTED' = isMsaOrFsaPosition(
            targetSt.position
          )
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
          if (
            profile.name.toUpperCase() === targetSt.name.toUpperCase()
          ) {
            setProfile((prev) => ({
              ...prev,
              accessMode: effectiveAccess,
              assignedStaff: effectiveAssigned,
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
            void Notification.requestPermission();
          }
          emitRichNotification({
            kind: 'info',
            badge: 'TES NOTIFIKASI',
            title: 'Notifikasi Real-Time Aktif',
            message: `Pop-up mengambang di atas bar & suara "${getNotificationSoundLabel(
              notificationSettings.sound
            )}" berjalan normal.`,
            tag: 'mybranch-test-notif',
          });
        }}
        onTestReminderNotification={() => {
          if ('Notification' in window && Notification.permission === 'default') {
            void Notification.requestPermission();
          }
          const pendingAdmCount = (excelData.sheets.ADM || []).filter(
            (_, idx) => !admChecklist[`ADM_${idx}`]?.done
          ).length;
          const parCount = (excelData.sheets['DETAIL PAR'] || []).length;
          emitRichNotification({
            kind: 'reminder',
            badge: 'PENGINGAT',
            title: 'Tindak Lanjut ADM & PAR',
            message: `Ada ${pendingAdmCount} berkas ADM tertunda dan ${parCount} catatan PAR aktif di laporan terbaru.`,
            tag: 'mybranch-test-reminder',
            actionLabel: 'Cek Sekarang',
            targetView: 'adm',
          });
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
  );
}

import { useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertCircle,
  ArrowLeft,
  BarChart3,
  Bell,
  BellRing,
  Building2,
  Calendar,
  ChevronDown,
  ChevronRight,
  Check,
  CloudUpload,
  Copy,
  FileText,
  KeyRound,
  LogOut,
  Mail,
  Pencil,
  RefreshCw,
  Search,
  Send,
  Settings,
  ShieldCheck,
  Trash2,
  Upload,
  UserCheck,
  UserPlus,
  Users,
  Volume2,
  X,
} from 'lucide-react';
import {
  APP_VERSION,
  DEFAULT_MARGIN_TABLES,
  PRODUCTS,
  TENORS,
} from '../constants/loanMargins';
import type {
  CloudAccessRequestDoc,
  CloudApprovedMemberDoc,
  RebuildLoginIndexesResult,
} from '../services/branchSync';
import type {
  AdmChecklistMap,
  AdminNotification,
  AnnualProgressData,
  ExcelDataState,
  LoanCategory,
  LoanProduct,
  MarginTables,
  NotificationSettings,
  OwnerConfig,
  RegisteredAccount,
  SettingsSection,
  StaffMember,
  TenorWeeks,
  UserProfile,
} from '../types/branch';
import { BOOTSTRAP_ADMIN_EMAIL } from '../firebase';
import {
  NOTIFICATION_SOUND_OPTIONS,
  playNotificationSound,
} from '../utils/notificationSound';
import {
  getSheetRowsCaseInsensitive,
  isAsmenPosition,
  isAsmenProfile,
  isMsaOrFsaPosition,
  isMsaOrFsaProfile,
  isTamuPosition,
  isTamuProfile,
} from '../utils/excelParser';
import { registerBackgroundReportSync } from '../utils/backgroundSync';
import { getDailyMonitoringAndAdmAlert } from '../utils/staffReminders';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { OfflineReadinessBadge, PWAInstallButton } from './PWAInstallButton';
import { TableFullscreenWrapper } from './TableFullscreenWrapper';

function detectStandaloneOrApk(): boolean {
  if (typeof window === 'undefined') return false;
  try {
    const isStandaloneMedia =
      typeof window.matchMedia === 'function' &&
      window.matchMedia('(display-mode: standalone)').matches;
    const isIOSStandalone =
      (window.navigator as unknown as { standalone?: boolean }).standalone ===
      true;
    const isAndroidApkReferrer =
      typeof document !== 'undefined' &&
      typeof document.referrer === 'string' &&
      document.referrer.includes('android-app://');
    return Boolean(
      isStandaloneMedia || isIOSStandalone || isAndroidApkReferrer
    );
  } catch {
    return false;
  }
}

type BrowserNotifPermissionState =
  | 'granted'
  | 'denied'
  | 'default'
  | 'unsupported';

function readBrowserNotificationPermission(): BrowserNotifPermissionState {
  if (typeof window === 'undefined' || !('Notification' in window)) {
    return 'unsupported';
  }
  return Notification.permission;
}

interface SettingsModalProps {
  open: boolean;
  section: SettingsSection;
  profile: UserProfile;
  ownerConfig: OwnerConfig;
  excelData: ExcelDataState;
  annualProgressData?: AnnualProgressData;
  admChecklist?: AdmChecklistMap;
  staffList: StaffMember[];
  marginTables: MarginTables;
  adminNotifications: AdminNotification[];
  onSyncNow?: () => void | Promise<void>;
  isSyncing?: boolean;
  lastSyncTimeLabel?: string;
  pendingSyncCount?: number;
  cloudUserEmail: string | null;
  cloudAccessStatus: 'GUEST' | 'ADMIN' | 'APPROVED' | 'PENDING' | 'REJECTED';
  isPrimaryOwner?: boolean;
  canManageCloudBranch?: boolean;
  cloudMembers: CloudApprovedMemberDoc[];
  cloudRequests: CloudAccessRequestDoc[];
  registeredAccounts: RegisteredAccount[];
  branchAccessCode: string;
  onUpdateAccessCode: (nextCode: string, isReset?: boolean) => Promise<boolean> | boolean;
  onUpdateOwner: (next: {
    nik: string;
    name: string;
    email?: string;
    branchName?: string;
    accessCode?: string;
    mode?: 'email_only' | 'branch_only' | 'transfer';
  }) => Promise<boolean> | boolean;
  onRepairLoginIndexes?: () => Promise<RebuildLoginIndexesResult | null>;
  onUpdateStaffPosition?: (index: number, position: string) => void;
  onLogout: () => void;
  onCheckAppUpdate: () => void;
  onApproveCloudRequest: (
    req: CloudAccessRequestDoc,
    position: string,
    accessMode: 'FULL' | 'SELECTED',
    assignedStaff: string
  ) => void;
  onRejectCloudRequest: (uid: string) => void;
  onUpdateCloudMember: (
    member: CloudApprovedMemberDoc,
    patch: Partial<
      Pick<
        CloudApprovedMemberDoc,
        'accessMode' | 'assignedStaff' | 'active' | 'position'
      >
    >
  ) => void;
  onDeleteCloudMember: (member: CloudApprovedMemberDoc) => void;
  onClose: () => void;
  onChangeSection: (section: SettingsSection) => void;
  onSaveHomeText: (motivation: string) => void;
  onAddStaff: (staff: {
    nik: string;
    name: string;
    email?: string;
    position: string;
    accessMode: 'FULL' | 'SELECTED';
    assignedStaff: string;
    savedSession: boolean;
  }) => boolean;
  onUpdateStaffAccess: (
    index: number,
    accessMode: 'FULL' | 'SELECTED',
    assignedStaff: string
  ) => void;
  onToggleStaffSession: (index: number, enabled: boolean) => void;
  onResetStaffDevice: (index: number) => void;
  onResetStaffEmail: (index: number) => void;
  onDeleteStaff: (index: number) => void;
  onLoginAsStaff: (index: number) => void;
  onSwitchAccountRole: (
    name: string,
    idTitle: string,
    role: string,
    nik: string,
    accessMode: 'FULL' | 'SELECTED',
    assignedStaff: string,
    saveSession: boolean
  ) => void;
  onToggleSaveSession: (enabled: boolean) => void;
  onUploadExcelFile: (file: File) => void;
  onUploadAnnualExcelFile?: (file: File) => void;
  onBroadcastResultsToStaff?: () => void | Promise<void>;
  isBroadcastingResults?: boolean;
  broadcastError?: string | null;
  onClearExcelData: () => void;
  onClearAnnualProgressData?: () => void | Promise<void>;
  onResetStaffList: () => void;
  notificationSettings: NotificationSettings;
  onUpdateNotificationSettings: (patch: Partial<NotificationSettings>) => void;
  onTestNotification: () => void;
  onTestReminderNotification: () => void;
  onTestUpdateNotification: () => void;
  onClearNotifications: () => void;
  onMarkAllNotifRead: () => void;
  onSaveMarginTables: (tables: MarginTables) => void;
}

export function SettingsModal({
  open,
  section,
  profile,
  ownerConfig,
  excelData,
  annualProgressData,
  admChecklist = {},
  staffList,
  marginTables,
  adminNotifications,
  onSyncNow,
  isSyncing = false,
  lastSyncTimeLabel = '',
  pendingSyncCount = 0,
  cloudUserEmail,
  cloudAccessStatus,
  isPrimaryOwner = false,
  canManageCloudBranch,
  cloudMembers,
  cloudRequests,
  registeredAccounts,
  branchAccessCode,
  onUpdateAccessCode,
  onUpdateOwner,
  onRepairLoginIndexes,
  onUpdateStaffPosition,
  onLogout,
  onCheckAppUpdate,
  onApproveCloudRequest,
  onRejectCloudRequest,
  onUpdateCloudMember,
  onDeleteCloudMember,
  onClose,
  onChangeSection,
  onSaveHomeText,
  onAddStaff,
  onUpdateStaffAccess,
  onToggleStaffSession,
  onResetStaffDevice,
  onResetStaffEmail,
  onDeleteStaff,
  onLoginAsStaff,
  onSwitchAccountRole,
  onToggleSaveSession,
  onUploadExcelFile,
  onUploadAnnualExcelFile,
  onBroadcastResultsToStaff,
  isBroadcastingResults = false,
  broadcastError = null,
  onClearExcelData,
  onClearAnnualProgressData,
  onResetStaffList,
  notificationSettings,
  onUpdateNotificationSettings,
  onTestNotification,
  onTestReminderNotification,
  onTestUpdateNotification,
  onClearNotifications,
  onMarkAllNotifRead,
  onSaveMarginTables,
}: SettingsModalProps) {
  const { getCustomHeader } = useTableCustomization();
  const [editMotivation, setEditMotivation] = useState(profile.motivation);

  const [newNik, setNewNik] = useState('');
  const [newName, setNewName] = useState('');
  const [newEmail, setNewEmail] = useState('');
  const [newPosition, setNewPosition] = useState('STAF LAPANG');
  const [newAccess, setNewAccess] = useState<'FULL' | 'SELECTED'>('SELECTED');
  const [newRemember, setNewRemember] = useState(true);

  const [reqPositions, setReqPositions] = useState<Record<string, string>>({});
  const [reqAccessModes, setReqAccessModes] = useState<
    Record<string, 'FULL' | 'SELECTED'>
  >({});
  const [copiedUrl, setCopiedUrl] = useState(false);
  const [isStandaloneOrApk, setIsStandaloneOrApk] = useState<boolean>(() =>
    detectStandaloneOrApk()
  );
  const [confirmDeleteCloudUid, setConfirmDeleteCloudUid] = useState<
    string | null
  >(null);
  const [confirmDeleteLocalIdx, setConfirmDeleteLocalIdx] = useState<
    number | null
  >(null);
  const [confirmResetStaff, setConfirmResetStaff] = useState(false);
  const [uploadMode, setUploadMode] = useState<'berjalan' | 'tahunan'>('berjalan');
  const [confirmClearExcel, setConfirmClearExcel] = useState(false);
  const [confirmClearAnnual, setConfirmClearAnnual] = useState(false);
  const [excelInputResetKey, setExcelInputResetKey] = useState(0);
  const [annualInputResetKey, setAnnualInputResetKey] = useState(0);
  const excelFileInputRef = useRef<HTMLInputElement | null>(null);
  const annualFileInputRef = useRef<HTMLInputElement | null>(null);
  const [staffAddError, setStaffAddError] = useState<string | null>(null);
  const [ownerActionMode, setOwnerActionMode] = useState<
    'none' | 'email' | 'branch' | 'transfer'
  >('none');
  const [ownerFormError, setOwnerFormError] = useState<string | null>(null);
  const [draftOwnerNik, setDraftOwnerNik] = useState(ownerConfig.nik);
  const [draftOwnerName, setDraftOwnerName] = useState(ownerConfig.name);
  const [draftOwnerEmail, setDraftOwnerEmail] = useState(
    ownerConfig.email || ''
  );
  const [draftBranchName, setDraftBranchName] = useState(
    ownerConfig.branchName || ''
  );
  const [draftTransferAccessCode, setDraftTransferAccessCode] =
    useState(branchAccessCode);
  const [transferPickNik, setTransferPickNik] = useState('');
  const [draftAccessCode, setDraftAccessCode] = useState(branchAccessCode);
  const [accessCodeError, setAccessCodeError] = useState<string | null>(null);
  const [savingAccessCode, setSavingAccessCode] = useState(false);
  const [copiedAccessCode, setCopiedAccessCode] = useState(false);
  const [browserNotifPermission, setBrowserNotifPermission] =
    useState<BrowserNotifPermissionState>(() =>
      readBrowserNotificationPermission()
    );
  const [requestingNotifPerm, setRequestingNotifPerm] = useState(false);
  const [confirmStaffLogoutOpen, setConfirmStaffLogoutOpen] = useState(false);
  const [repairingLoginIndexes, setRepairingLoginIndexes] = useState(false);
  const [savingOwner, setSavingOwner] = useState(false);
  const [repairIndexFeedback, setRepairIndexFeedback] = useState<{
    ok: boolean;
    message: string;
  } | null>(null);
  const [staffSubTab, setStaffSubTab] = useState<'list' | 'add' | 'system'>(
    'list'
  );
  const [notifTab, setNotifTab] = useState<'riwayat' | 'pengaturan'>('riwayat');
  const [staffSearchQuery, setStaffSearchQuery] = useState('');
  const [showCloudMembers, setShowCloudMembers] = useState(false);
  const [accountSearchQuery, setAccountSearchQuery] = useState('');

  const [marginTab, setMarginTab] = useState<LoanCategory>('BIASA');
  const [draftMargins, setDraftMargins] = useState<
    Record<LoanProduct, Record<TenorWeeks, string>>
  >(() => {
    const out = {} as Record<LoanProduct, Record<TenorWeeks, string>>;
    PRODUCTS.forEach((p) => {
      out[p] = {} as Record<TenorWeeks, string>;
      TENORS.forEach((t) => {
        const val = marginTables.BIASA[p]?.[t];
        out[p][t] = val === null || val === undefined ? '' : String(val);
      });
    });
    return out;
  });

  const onMarkAllNotifReadRef = useRef(onMarkAllNotifRead);
  onMarkAllNotifReadRef.current = onMarkAllNotifRead;

  useEffect(() => {
    if (!open) return;
    setConfirmDeleteCloudUid(null);
    setConfirmDeleteLocalIdx(null);
    setConfirmResetStaff(false);
    setConfirmClearExcel(false);
    setConfirmStaffLogoutOpen(false);
    setRepairIndexFeedback(null);
    setBrowserNotifPermission(readBrowserNotificationPermission());
    setStaffAddError(null);
    setAccessCodeError(null);
    setOwnerActionMode('none');
    setOwnerFormError(null);
    setTransferPickNik('');
    setDraftOwnerNik(ownerConfig.nik);
    setDraftOwnerName(ownerConfig.name);
    setDraftOwnerEmail(ownerConfig.email || '');
    setDraftBranchName(ownerConfig.branchName || '');
    setDraftTransferAccessCode(branchAccessCode);
    setDraftAccessCode(branchAccessCode);
    if (section === 'staff') {
      setStaffSubTab('list');
      setStaffSearchQuery('');
      setShowCloudMembers(false);
    }
    if (section === 'account') {
      setAccountSearchQuery('');
    }
    if (section === 'texthome') {
      setEditMotivation(profile.motivation);
    } else if (section === 'margin') {
      const nextDraft = {} as Record<LoanProduct, Record<TenorWeeks, string>>;
      PRODUCTS.forEach((p) => {
        nextDraft[p] = {} as Record<TenorWeeks, string>;
        TENORS.forEach((t) => {
          const val = marginTables[marginTab][p]?.[t];
          nextDraft[p][t] = val === null || val === undefined ? '' : String(val);
        });
      });
      setDraftMargins(nextDraft);
    }
  }, [
    open,
    section,
    marginTab,
    profile.motivation,
    marginTables,
    ownerConfig.nik,
    ownerConfig.name,
    ownerConfig.email,
    ownerConfig.branchName,
    branchAccessCode,
  ]);

  useEffect(() => {
    if (!open || section !== 'notif') return;
    setNotifTab('riwayat');
    const canMarkRead =
      cloudAccessStatus === 'ADMIN' ||
      normalizeNik(profile.nik) === normalizeNik(ownerConfig.nik) ||
      String(profile.role || '').toUpperCase().includes('MANAGER') ||
      String(profile.role || '').toUpperCase().includes('MANAJER') ||
      String(profile.role || '').toUpperCase().includes('ADMIN') ||
      String(profile.position || '').toUpperCase().includes('MANAGER') ||
      String(profile.position || '').toUpperCase().includes('MANAJER') ||
      String(profile.position || '').toUpperCase().includes('ADMIN') ||
      profile.accessMode === 'FULL';
    if (canMarkRead) {
      onMarkAllNotifReadRef.current();
    }
  }, [
    open,
    section,
    cloudAccessStatus,
    profile.nik,
    profile.role,
    profile.position,
    profile.accessMode,
    ownerConfig.nik,
  ]);

  useEffect(() => {
    setIsStandaloneOrApk(detectStandaloneOrApk());
    const syncPermission = () => {
      setBrowserNotifPermission(readBrowserNotificationPermission());
    };
    syncPermission();
    window.addEventListener('focus', syncPermission);
    document.addEventListener('visibilitychange', syncPermission);
    if (
      typeof window === 'undefined' ||
      typeof window.matchMedia !== 'function'
    ) {
      return () => {
        window.removeEventListener('focus', syncPermission);
        document.removeEventListener('visibilitychange', syncPermission);
      };
    }
    const mediaQuery = window.matchMedia('(display-mode: standalone)');
    const handleChange = () => setIsStandaloneOrApk(detectStandaloneOrApk());
    if (typeof mediaQuery.addEventListener === 'function') {
      mediaQuery.addEventListener('change', handleChange);
      return () => {
        mediaQuery.removeEventListener('change', handleChange);
        window.removeEventListener('focus', syncPermission);
        document.removeEventListener('visibilitychange', syncPermission);
      };
    }
    return () => {
      window.removeEventListener('focus', syncPermission);
      document.removeEventListener('visibilitychange', syncPermission);
    };
  }, [open]);

  if (!open || isTamuProfile(profile)) return null;

  const dailyNotifPreview = getDailyMonitoringAndAdmAlert(
    excelData.sheets,
    admChecklist,
    profile
  );

  const normalizeNik = (nik?: string) => String(nik || '').trim().toUpperCase();
  const isRealLoginTimestamp = (lastLogin?: string) => {
    const v = String(lastLogin || '').trim();
    return Boolean(
      v &&
        v !== '-' &&
        v !== 'Baru Disetujui' &&
        !v.startsWith('Terdaftar')
    );
  };

  const getNikLoginStatus = (nikInput: string) => {
    const target = normalizeNik(nikInput);
    if (!target) {
      return {
        exists: false,
        loggedIn: false,
        name: '',
        nik: '',
        lastLogin: '',
        device: '',
      };
    }

    const cloudMatch = cloudMembers.find(
      (m) => normalizeNik(m.nik) === target
    );
    const localMatch = staffList.find(
      (st) => normalizeNik(st.nik) === target
    );

    if (!cloudMatch && !localMatch) {
      return {
        exists: false,
        loggedIn: false,
        name: '',
        nik: '',
        lastLogin: '',
        device: '',
      };
    }

    const cloudLoggedIn = cloudMatch
      ? isRealLoginTimestamp(cloudMatch.lastLogin)
      : false;
    const localLoggedIn = localMatch
      ? isRealLoginTimestamp(localMatch.lastLogin)
      : false;

    return {
      exists: true,
      loggedIn: cloudLoggedIn || localLoggedIn,
      name: cloudMatch?.name || localMatch?.name || '',
      nik: cloudMatch?.nik || localMatch?.nik || nikInput.trim(),
      lastLogin:
        (cloudLoggedIn ? cloudMatch?.lastLogin : localMatch?.lastLogin) ||
        cloudMatch?.lastLogin ||
        localMatch?.lastLogin ||
        '-',
      device:
        (cloudLoggedIn ? cloudMatch?.device : localMatch?.device) ||
        cloudMatch?.device ||
        localMatch?.device ||
        '-',
    };
  };

  const newNikStatus = getNikLoginStatus(newNik);

  const isCloudAdmin = cloudAccessStatus === 'ADMIN';
  const hasCloudManagerAccess = Boolean(canManageCloudBranch ?? isCloudAdmin);
  const hasPrimaryOwnerAuthority = Boolean(isPrimaryOwner);
  const isManagerView =
    isCloudAdmin ||
    hasCloudManagerAccess ||
    normalizeNik(profile.nik) === normalizeNik(ownerConfig.nik) ||
    isMsaOrFsaProfile(profile) ||
    isAsmenProfile(profile) ||
    String(profile.role || '').toUpperCase().includes('MANAGER') ||
    String(profile.role || '').toUpperCase().includes('MANAJER') ||
    String(profile.role || '').toUpperCase().includes('ADMIN') ||
    String(profile.position || '').toUpperCase().includes('MANAGER') ||
    String(profile.position || '').toUpperCase().includes('MANAJER') ||
    String(profile.position || '').toUpperCase().includes('ADMIN');
  const hasFullAccessOrManager =
    isManagerView || profile.accessMode === 'FULL';
  const showShareAndInstallBox = hasFullAccessOrManager || !isStandaloneOrApk;
  const pendingCloudRequests = cloudRequests.filter(
    (r) => r.status === 'PENDING'
  );

  const sectionTitles: Record<SettingsSection, string> = {
    menu: 'Pengaturan',
    profile: 'Profil',
    texthome: 'Text Home',
    staff: 'Daftar Staf',
    upload: 'Upload Data Excel / CSV',
    notif: 'Pengaturan Notifikasi',
    margin: 'Editor Table Margin (%)',
    account: 'Logout & Ganti Akun',
  };

  const unreadCount = adminNotifications.filter((n) => !n.readByAdmin).length;

  const handleCopyShareLink = async () => {
    try {
      await navigator.clipboard.writeText(window.location.origin);
      setCopiedUrl(true);
      setTimeout(() => setCopiedUrl(false), 2500);
    } catch {
      // ignore clipboard errors
    }
  };

  const handleSaveMargins = () => {
    const updated: MarginTables = JSON.parse(JSON.stringify(marginTables));
    PRODUCTS.forEach((p) => {
      TENORS.forEach((t) => {
        const raw = (draftMargins[p]?.[t] || '').trim().replace(',', '.');
        if (raw === '' || raw === '-' || Number.isNaN(parseFloat(raw))) {
          updated[marginTab][p][t] = null;
        } else {
          updated[marginTab][p][t] = parseFloat(raw);
        }
      });
    });
    onSaveMarginTables(updated);
  };

  const handleResetDefaultMargins = () => {
    const fresh: MarginTables = JSON.parse(JSON.stringify(DEFAULT_MARGIN_TABLES));
    onSaveMarginTables(fresh);
    const nextDraft = {} as Record<LoanProduct, Record<TenorWeeks, string>>;
    PRODUCTS.forEach((p) => {
      nextDraft[p] = {} as Record<TenorWeeks, string>;
      TENORS.forEach((t) => {
        const val = fresh[marginTab][p]?.[t];
        nextDraft[p][t] = val === null || val === undefined ? '' : String(val);
      });
    });
    setDraftMargins(nextDraft);
  };

  const isStaffNotifActive =
    browserNotifPermission === 'unsupported'
      ? notificationSettings.notifyDueReminder
      : browserNotifPermission === 'granted' &&
        notificationSettings.notifyDueReminder;

  const handleToggleStaffNotification = async () => {
    if (requestingNotifPerm) return;

    if (isStaffNotifActive) {
      onUpdateNotificationSettings({ notifyDueReminder: false });
      return;
    }

    if (typeof window === 'undefined' || !('Notification' in window)) {
      setBrowserNotifPermission('unsupported');
      onUpdateNotificationSettings({ notifyDueReminder: true });
      return;
    }

    const currentPerm = Notification.permission;
    setBrowserNotifPermission(currentPerm);

    if (currentPerm === 'granted') {
      onUpdateNotificationSettings({ notifyDueReminder: true });
      void registerBackgroundReportSync();
      return;
    }

    if (currentPerm === 'denied') {
      onUpdateNotificationSettings({ notifyDueReminder: false });
      return;
    }

    setRequestingNotifPerm(true);
    try {
      const result = await Notification.requestPermission();
      setBrowserNotifPermission(result);
      if (result === 'granted') {
        onUpdateNotificationSettings({ notifyDueReminder: true });
        void registerBackgroundReportSync();
      } else {
        onUpdateNotificationSettings({ notifyDueReminder: false });
      }
    } catch {
      setBrowserNotifPermission(readBrowserNotificationPermission());
    } finally {
      setRequestingNotifPerm(false);
    }
  };

  return createPortal(
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-2.5 sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-label={
        section === 'menu' && !hasFullAccessOrManager
          ? 'Pengaturan Staf'
          : sectionTitles[section]
      }
    >
      <div
        className={`w-full max-w-md ${
          section === 'profile' ||
          section === 'staff' ||
          section === 'notif' ||
          section === 'account' ||
          section === 'upload'
            ? 'sm:max-w-3xl lg:max-w-4xl'
            : 'sm:max-w-2xl'
        } max-h-[90dvh] sm:max-h-[85vh] overflow-y-auto overflow-x-hidden bg-white border border-slate-200 shadow-2xl rounded-2xl flex flex-col animate-view relative`}
      >
        {/* Header */}
        <div className="sticky top-0 z-20 shrink-0 px-4 sm:px-5 py-3.5 sm:py-4 flex items-center justify-between bg-[#0f5c63] text-white">
          <div className="flex items-center gap-3">
            {section !== 'menu' ? (
              <button
                type="button"
                onClick={() => onChangeSection('menu')}
                className="w-9 h-9 rounded-full bg-white/15 hover:bg-white/25 text-white flex items-center justify-center transition-colors cursor-pointer"
                aria-label="Kembali ke menu pengaturan"
              >
                <ArrowLeft className="w-4 h-4" />
              </button>
            ) : (
              <Settings className="w-5 h-5 text-white shrink-0" />
            )}
            <h2 className="text-base sm:text-lg font-extrabold text-white">
              {section === 'menu' && !hasFullAccessOrManager
                ? 'Pengaturan Staf'
                : sectionTitles[section]}
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="w-9 h-9 rounded-full bg-[#17737b] hover:bg-[#125d64] text-white flex items-center justify-center transition-colors cursor-pointer"
            aria-label="Tutup pengaturan"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-3.5 sm:p-5 flex-1 space-y-3 bg-white min-w-0">
          {section === 'menu' && (
            <div className="space-y-2.5">
              {/* 1. Profil (Khusus Manajer) */}
              {isManagerView && (
                <button
                  type="button"
                  onClick={() => onChangeSection('profile')}
                  className="w-full text-left p-3.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors flex items-center justify-between gap-3 cursor-pointer"
                >
                  <div className="flex items-center gap-3.5 min-w-0">
                    <div className="w-11 h-11 rounded-lg bg-white text-[#0f5c63] flex items-center justify-center shrink-0">
                      <ShieldCheck className="w-5 h-5" />
                    </div>
                    <div className="min-w-0 text-left">
                      <div className="text-base sm:text-lg font-bold text-white leading-tight">
                        Profil
                      </div>
                    </div>
                  </div>
                  <ChevronRight className="w-5 h-5 text-[#5eead4] shrink-0" />
                </button>
              )}

              {/* 2. Text home (Khusus Manajer) */}
              {isManagerView && (
                <button
                  type="button"
                  onClick={() => onChangeSection('texthome')}
                  className="w-full text-left p-3.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors flex items-center justify-between gap-3 cursor-pointer"
                >
                  <div className="flex items-center gap-3.5 min-w-0">
                    <div className="w-11 h-11 rounded-lg bg-white text-[#0f5c63] flex items-center justify-center shrink-0">
                      <FileText className="w-5 h-5" />
                    </div>
                    <div className="min-w-0 text-left">
                      <div className="text-base sm:text-lg font-bold text-white leading-tight">
                        Text home
                      </div>
                    </div>
                  </div>
                  <ChevronRight className="w-5 h-5 text-[#5eead4] shrink-0" />
                </button>
              )}

              {/* 3. Daftar Staf (Khusus Manajer) */}
              {isManagerView && (
                <button
                  type="button"
                  onClick={() => onChangeSection('staff')}
                  className="w-full text-left p-3.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors flex items-center justify-between gap-3 cursor-pointer"
                >
                  <div className="flex items-center gap-3.5 min-w-0">
                    <div className="w-11 h-11 rounded-lg bg-white text-[#0f5c63] flex items-center justify-center shrink-0">
                      <Users className="w-5 h-5" />
                    </div>
                    <div className="min-w-0 text-left">
                      <div className="text-base sm:text-lg font-bold text-white leading-tight">
                        Daftar Staf{' '}
                        {hasCloudManagerAccess &&
                          pendingCloudRequests.length > 0 && (
                            <span className="ml-1 text-xs sm:text-sm text-amber-300 font-mono">
                              ({pendingCloudRequests.length} permintaan)
                            </span>
                          )}
                      </div>
                    </div>
                  </div>
                  <ChevronRight className="w-5 h-5 text-[#5eead4] shrink-0" />
                </button>
              )}

              {/* 4. Upload data excel / CSV (Khusus Manajer) */}
              {isManagerView && (
                <button
                  type="button"
                  onClick={() => onChangeSection('upload')}
                  className="w-full text-left p-3.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors flex items-center justify-between gap-3 cursor-pointer"
                >
                  <div className="flex items-center gap-3.5 min-w-0">
                    <div className="w-11 h-11 rounded-lg bg-white text-[#0f5c63] flex items-center justify-center shrink-0">
                      <CloudUpload className="w-5 h-5" />
                    </div>
                    <div className="min-w-0 text-left">
                      <div className="text-base sm:text-lg font-bold text-white leading-tight">
                        Upload data excel / CSV
                      </div>
                    </div>
                  </div>
                  <ChevronRight className="w-5 h-5 text-[#5eead4] shrink-0" />
                </button>
              )}

              {/* 5. Notifikasi (Khusus Manajer Cabang / Akses Full) */}
              {hasFullAccessOrManager && (
                <button
                  type="button"
                  onClick={() => onChangeSection('notif')}
                  className="w-full text-left p-3.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors flex items-center justify-between gap-3 cursor-pointer"
                >
                  <div className="flex items-center gap-3.5 min-w-0">
                    <div className="w-11 h-11 rounded-lg bg-white text-[#0f5c63] flex items-center justify-center shrink-0">
                      <Bell className="w-5 h-5" />
                    </div>
                    <div className="min-w-0 text-left">
                      <div className="text-base sm:text-lg font-bold text-white leading-tight">
                        Notifikasi{' '}
                        {unreadCount > 0 && (
                          <span className="ml-1 text-xs sm:text-sm text-amber-300 font-mono">
                            ({unreadCount} baru)
                          </span>
                        )}
                      </div>
                    </div>
                  </div>
                  <ChevronRight className="w-5 h-5 text-[#5eead4] shrink-0" />
                </button>
              )}

              {/* 6. Table margin (Khusus Manajer) */}
              {isManagerView && (
                <button
                  type="button"
                  onClick={() => onChangeSection('margin')}
                  className="w-full text-left p-3.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors flex items-center justify-between gap-3 cursor-pointer"
                >
                  <div className="flex items-center gap-3.5 min-w-0">
                    <div className="w-11 h-11 rounded-lg bg-white text-[#0f5c63] flex items-center justify-center shrink-0">
                      <BarChart3 className="w-5 h-5" />
                    </div>
                    <div className="min-w-0 text-left">
                      <div className="text-base sm:text-lg font-bold text-white leading-tight">
                        Table margin
                      </div>
                    </div>
                  </div>
                  <ChevronRight className="w-5 h-5 text-[#5eead4] shrink-0" />
                </button>
              )}

              {/* 7. Logout / Ganti Akun (Khusus Manajer Cabang / Akses Full) */}
              {hasFullAccessOrManager && (
                <button
                  type="button"
                  onClick={() => onChangeSection('account')}
                  className="w-full text-left p-3.5 rounded-xl bg-[#fdf0f0] hover:bg-[#fbe2e2] border border-rose-200/70 transition-colors flex items-center justify-between gap-3 cursor-pointer"
                >
                  <div className="flex items-center gap-3.5 min-w-0">
                    <div className="w-11 h-11 rounded-lg bg-[#fbd9d9] text-[#c53030] flex items-center justify-center shrink-0">
                      <LogOut className="w-5 h-5" />
                    </div>
                    <div className="min-w-0 text-left">
                      <div className="text-base sm:text-lg font-bold text-[#c53030] leading-tight">
                        Logout / Ganti Akun
                      </div>
                    </div>
                  </div>
                  <ChevronRight className="w-5 h-5 text-[#c53030] shrink-0" />
                </button>
              )}

              {/* Pengaturan Khusus Akun Staf Lapangan */}
              {!hasFullAccessOrManager && (
                <div className="space-y-3">
                  <div className="p-3.5 rounded-xl bg-[#eaf6f7] border border-teal-200/80 flex items-center justify-between gap-2">
                    <div className="min-w-0">
                      <div className="text-sm font-extrabold text-[#0f5c63] truncate">
                        {profile.name}
                      </div>
                      <div className="text-xs text-slate-600 truncate">
                        {profile.nik || '-'} · {profile.position || 'STAF LAPANG'}
                      </div>
                    </div>
                  </div>

                  {/* 1. Izin Notifikasi (Toggle Aktif/Nonaktif) */}
                  <div className="p-4 rounded-xl bg-white border border-slate-200 space-y-3">
                    <div className="flex items-center justify-between gap-3">
                      <div className="flex items-start gap-3 min-w-0">
                        <div className="w-10 h-10 rounded-lg bg-[#eaf6f7] text-[#0f5c63] flex items-center justify-center shrink-0">
                          <Bell className="w-5 h-5" />
                        </div>
                        <div className="min-w-0">
                          <div className="text-sm font-extrabold text-slate-900">
                            Izin Notifikasi
                          </div>
                          <div className="text-xs text-slate-500 leading-relaxed mt-0.5">
                            Pengingat otomatis saat ada Kekurangan ADM atau
                            catatan tindak lanjut hari ini
                          </div>
                        </div>
                      </div>
                      <button
                        type="button"
                        role="switch"
                        aria-checked={isStaffNotifActive}
                        aria-label="Aktifkan atau nonaktifkan izin notifikasi"
                        disabled={requestingNotifPerm}
                        onClick={() => void handleToggleStaffNotification()}
                        className={`w-12 h-7 rounded-full p-1 transition-colors flex items-center shrink-0 cursor-pointer disabled:opacity-60 ${
                          isStaffNotifActive ? 'bg-[#0f5c63]' : 'bg-slate-300'
                        }`}
                      >
                        <span
                          className={`w-5 h-5 rounded-full bg-white shadow-xs transition-transform ${
                            isStaffNotifActive
                              ? 'translate-x-5'
                              : 'translate-x-0'
                          }`}
                        />
                      </button>
                    </div>

                    <div className="pt-2.5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2">
                      <span className="text-xs font-semibold text-slate-600">
                        Status izin saat ini
                      </span>
                      <span
                        className={`px-2.5 py-1 rounded-lg text-xs font-bold border ${
                          browserNotifPermission === 'denied'
                            ? 'bg-rose-50 text-rose-700 border-rose-200'
                            : isStaffNotifActive
                            ? 'bg-teal-50 text-[#0f5c63] border-teal-200'
                            : 'bg-slate-100 text-slate-600 border-slate-200'
                        }`}
                      >
                        {browserNotifPermission === 'denied'
                          ? 'Diblokir oleh browser'
                          : isStaffNotifActive
                          ? 'Aktif'
                          : 'Nonaktif'}
                      </span>
                    </div>

                    {browserNotifPermission === 'denied' && (
                      <div className="p-2.5 rounded-lg bg-amber-50 border border-amber-200 text-xs text-amber-900 leading-relaxed">
                        Izin notifikasi diblokir oleh browser. Silakan izinkan
                        notifikasi di pengaturan izin situs pada browser Anda
                        lalu aktifkan kembali tombol di atas.
                      </div>
                    )}

                    <div className="p-3 rounded-xl bg-slate-50 border border-slate-200 border-l-4 border-l-[#0f5c63] space-y-1">
                      <div className="text-[10px] font-extrabold tracking-wide uppercase text-[#0f5c63]">
                        Pratinjau Notifikasi Hari Ini
                      </div>
                      <div className="text-xs font-extrabold text-slate-900 leading-snug">
                        {dailyNotifPreview.title}
                      </div>
                      <p className="text-xs text-slate-600 leading-relaxed">
                        {dailyNotifPreview.body}
                      </p>
                    </div>
                  </div>
                </div>
              )}

              {/* 8. Tombol Singkronisasi Ringkas — Dapat diakses oleh semua peran tanpa logout/reset */}
              {onSyncNow && (
                <div className="pt-0.5">
                  <button
                    type="button"
                    onClick={() => void onSyncNow()}
                    disabled={isSyncing}
                    className="w-full py-3 px-4 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white font-extrabold text-sm sm:text-base flex items-center justify-center gap-2 transition-colors cursor-pointer disabled:opacity-75 disabled:cursor-wait"
                  >
                    <RefreshCw
                      className={`w-4 h-4 sm:w-4.5 sm:h-4.5 shrink-0 ${
                        isSyncing ? 'animate-spin' : ''
                      }`}
                    />
                    <span>
                      {isSyncing ? 'Menyingkronkan...' : 'Singkronisasi'}
                    </span>
                    {pendingSyncCount > 0 && (
                      <span
                        className="ml-1 inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-amber-400/20 border border-amber-300/60 text-amber-200 text-[11px] font-bold leading-none"
                        title={`${pendingSyncCount} perubahan tertunda`}
                      >
                        <span className="w-1.5 h-1.5 rounded-full bg-amber-400 shrink-0" />
                        <span>{pendingSyncCount}</span>
                      </span>
                    )}
                  </button>
                  {lastSyncTimeLabel && (
                    <p className="mt-1.5 text-center text-[11px] sm:text-xs font-medium text-slate-500">
                      Terakhir singkron: {lastSyncTimeLabel}
                    </p>
                  )}
                </div>
              )}

              {/* 9. Bagikan & Instal PWA di HP Staf */}
              {showShareAndInstallBox && (
                <div className="pt-1">
                  <div className="p-3.5 rounded-xl bg-[#eaf6f7] border border-teal-200/80 space-y-2.5">
                    <div className="flex items-center justify-between gap-2">
                      <div>
                        <div className="text-xs font-extrabold text-[#0f5c63]">
                          Bagikan &amp; Instal Aplikasi di HP Staf
                        </div>
                        <div className="text-xs text-slate-600 mt-0.5">
                          Salin link atau instal ke layar utama Android / iPhone
                          agar tetap bisa dibuka dan digunakan tanpa internet
                          (Offline PWA).
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={handleCopyShareLink}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white border border-teal-300 text-[#0f5c63] text-xs font-bold hover:bg-teal-50 cursor-pointer shrink-0"
                      >
                        {copiedUrl ? (
                          <>
                            <Check className="w-3.5 h-3.5" />
                            <span>Tersalin</span>
                          </>
                        ) : (
                          <>
                            <Copy className="w-3.5 h-3.5" />
                            <span>Salin Link</span>
                          </>
                        )}
                      </button>
                    </div>
                    <PWAInstallButton variant="settings" />
                    <OfflineReadinessBadge />
                  </div>
                </div>
              )}

              {/* 2. Logout Akun (Khusus Staf Lapangan, di bagian bawah menu) */}
              {!hasFullAccessOrManager && (
                <div className="pt-2 border-t border-slate-100">
                  <button
                    type="button"
                    onClick={() => setConfirmStaffLogoutOpen(true)}
                    className="w-full py-3 px-4 rounded-xl bg-[#fdf0f0] hover:bg-[#fbe2e2] border border-rose-200 text-[#c53030] font-extrabold text-sm flex items-center justify-center gap-2 transition-colors cursor-pointer"
                  >
                    <LogOut className="w-4 h-4 shrink-0" />
                    <span>Logout Akun</span>
                  </button>
                </div>
              )}
            </div>
          )}

          {!isManagerView &&
            (section === 'profile' ||
              section === 'texthome' ||
              section === 'staff' ||
              section === 'upload' ||
              section === 'margin') && (
              <div className="p-5 rounded-2xl bg-amber-50 border border-amber-200 text-center space-y-3">
                <div className="text-sm font-extrabold text-amber-950">
                  Menu Khusus Manajer Cabang
                </div>
                <p className="text-xs text-amber-900">
                  Pengaturan ini hanya dapat diakses oleh akun Manajer Cabang.
                </p>
                <button
                  type="button"
                  onClick={() => onChangeSection('menu')}
                  className="px-4 py-2 rounded-xl bg-[#0f5c63] text-white text-xs font-bold cursor-pointer"
                >
                  Kembali ke Menu Pengaturan
                </button>
              </div>
            )}

          {!hasFullAccessOrManager &&
            (section === 'notif' || section === 'account') && (
              <div className="p-5 rounded-2xl bg-amber-50 border border-amber-200 text-center space-y-3">
                <div className="text-sm font-extrabold text-amber-950">
                  Menu Khusus Manajer Cabang / Akses Full
                </div>
                <p className="text-xs text-amber-900">
                  Pengaturan ini hanya dapat diakses oleh Manajer Cabang atau
                  akun dengan akses penuh.
                </p>
                <button
                  type="button"
                  onClick={() => onChangeSection('menu')}
                  className="px-4 py-2 rounded-xl bg-[#0f5c63] text-white text-xs font-bold cursor-pointer"
                >
                  Kembali ke Menu Pengaturan
                </button>
              </div>
            )}

          {isManagerView && section === 'profile' && (() => {
            const displayedOwnerEmail =
              ownerConfig.email ||
              (hasPrimaryOwnerAuthority ? cloudUserEmail || '' : '') ||
              BOOTSTRAP_ADMIN_EMAIL;
            const displayedBranchName = (ownerConfig.branchName || '').trim();

            return (
              <div className="space-y-3.5 sm:space-y-4 min-w-0">
                {/* Kartu 1: Pemilik & Manajer Cabang + Nama Cabang */}
                <div className="p-3.5 sm:p-5 rounded-xl bg-white border border-slate-200 space-y-3.5 sm:space-y-4 min-w-0">
                  <div className="flex flex-col sm:flex-row sm:items-start sm:justify-between gap-2.5 sm:gap-3 min-w-0">
                    <div className="flex items-start gap-3 min-w-0">
                      <div className="w-10 h-10 rounded-xl bg-teal-50 border border-teal-200 text-teal-800 flex items-center justify-center shrink-0">
                        <ShieldCheck className="w-5 h-5" />
                      </div>
                      <div className="min-w-0 flex-1">
                        <div className="text-[11px] font-bold uppercase tracking-wider text-teal-800">
                          Pemilik &amp; Manajer Cabang
                        </div>
                        <div className="text-base font-extrabold text-slate-900 mt-0.5 break-words leading-snug">
                          {ownerConfig.name || '-'}
                        </div>
                        <div className="text-xs text-slate-500 mt-0.5 leading-relaxed">
                          Identitas kepemilikan cabang dan akun login Manajer Cabang aktif.
                        </div>
                      </div>
                    </div>

                    {!hasPrimaryOwnerAuthority && (
                      <span className="self-start px-2.5 py-1 rounded-lg bg-slate-50 border border-slate-200 text-slate-700 text-[11px] font-bold shrink-0">
                        Pemilik Utama Terkunci
                      </span>
                    )}
                  </div>

                  {/* Ringkasan 4 Field Profil: Nama Pemilik, NIK, Email, Nama Cabang */}
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 min-w-0">
                    <div className="p-3 sm:p-3.5 rounded-xl bg-slate-50/90 border border-slate-200/80 min-w-0 overflow-hidden">
                      <div className="text-[10px] font-bold uppercase tracking-wider text-slate-500">
                        Nama Pemilik
                      </div>
                      <div className="text-sm font-extrabold text-slate-900 mt-1 break-words leading-snug">
                        {ownerConfig.name || '-'}
                      </div>
                    </div>

                    <div className="p-3 sm:p-3.5 rounded-xl bg-slate-50/90 border border-slate-200/80 min-w-0 overflow-hidden">
                      <div className="text-[10px] font-bold uppercase tracking-wider text-slate-500">
                        NIK Pemilik
                      </div>
                      <div className="text-sm font-mono font-bold text-slate-900 mt-1 break-all leading-snug">
                        {ownerConfig.nik || '-'}
                      </div>
                    </div>

                    <div className="p-3 sm:p-3.5 rounded-xl bg-slate-50/90 border border-slate-200/80 min-w-0 overflow-hidden">
                      <div className="text-[10px] font-bold uppercase tracking-wider text-slate-500">
                        Email Pemilik
                      </div>
                      <div className="flex items-start gap-2 text-xs sm:text-sm font-semibold text-slate-800 mt-1 min-w-0">
                        <Mail className="w-4 h-4 text-teal-800 shrink-0 mt-0.5" />
                        <span className="break-all leading-snug min-w-0">
                          {displayedOwnerEmail || 'Belum diatur'}
                        </span>
                      </div>
                    </div>

                    <div className="p-3 sm:p-3.5 rounded-xl bg-slate-50/90 border border-slate-200/80 flex items-center justify-between gap-2.5 min-w-0 overflow-hidden">
                      <div className="min-w-0 flex-1">
                        <div className="text-[10px] font-bold uppercase tracking-wider text-slate-500">
                          Nama Cabang
                        </div>
                        <div className="flex items-start gap-2 text-xs sm:text-sm font-bold text-slate-900 mt-1 min-w-0">
                          <Building2 className="w-4 h-4 text-teal-800 shrink-0 mt-0.5" />
                          <span
                            className={`break-words leading-snug min-w-0 ${
                              displayedBranchName
                                ? 'text-slate-900'
                                : 'text-slate-400 font-medium'
                            }`}
                          >
                            {displayedBranchName || 'Belum diisi'}
                          </span>
                        </div>
                      </div>
                      {hasPrimaryOwnerAuthority && (
                        <button
                          type="button"
                          onClick={() => {
                            setOwnerFormError(null);
                            setDraftBranchName(ownerConfig.branchName || '');
                            setOwnerActionMode((prev) =>
                              prev === 'branch' ? 'none' : 'branch'
                            );
                          }}
                          className="inline-flex items-center justify-center gap-1 min-h-[36px] px-3 py-1.5 rounded-lg bg-white border border-slate-200 hover:bg-slate-100 active:bg-slate-100 text-teal-800 text-xs font-bold transition-colors cursor-pointer shrink-0"
                          title="Edit Nama Cabang"
                        >
                          <Pencil className="w-3.5 h-3.5" />
                          <span>Edit</span>
                        </button>
                      )}
                    </div>
                  </div>

                  {/* Aksi Pemilik Utama: Edit / Ganti Email Pemilik & Ganti / Pindah Pemilik */}
                  {hasPrimaryOwnerAuthority ? (
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-0.5">
                      <button
                        type="button"
                        onClick={() => {
                          setOwnerFormError(null);
                          setDraftOwnerEmail(
                            ownerConfig.email || cloudUserEmail || ''
                          );
                          setDraftBranchName(ownerConfig.branchName || '');
                          setOwnerActionMode((prev) =>
                            prev === 'email' ? 'none' : 'email'
                          );
                        }}
                        className={`w-full min-h-[44px] sm:min-h-[40px] inline-flex items-center justify-center gap-2 px-3.5 py-2.5 sm:py-2 rounded-xl sm:rounded-lg text-xs font-bold transition-colors cursor-pointer ${
                          ownerActionMode === 'email'
                            ? 'bg-teal-50 border border-teal-700 text-teal-900'
                            : 'bg-white border border-teal-700 text-teal-800 hover:bg-teal-50 active:bg-teal-50'
                        }`}
                      >
                        <Mail className="w-4 h-4 shrink-0" />
                        <span className="text-center leading-tight">
                          {ownerActionMode === 'email'
                            ? 'Tutup Form Email'
                            : 'Edit / Ganti Email Pemilik'}
                        </span>
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          setOwnerFormError(null);
                          setDraftOwnerNik(ownerConfig.nik);
                          setDraftOwnerName(ownerConfig.name);
                          setDraftOwnerEmail(
                            ownerConfig.email || cloudUserEmail || ''
                          );
                          setDraftBranchName(ownerConfig.branchName || '');
                          setDraftTransferAccessCode(branchAccessCode);
                          setTransferPickNik('');
                          setOwnerActionMode((prev) =>
                            prev === 'transfer' ? 'none' : 'transfer'
                          );
                        }}
                        className="w-full min-h-[44px] sm:min-h-[40px] inline-flex items-center justify-center gap-2 px-3.5 py-2.5 sm:py-2 rounded-xl sm:rounded-lg bg-teal-800 hover:bg-teal-900 active:bg-teal-900 text-white text-xs font-bold transition-colors cursor-pointer"
                      >
                        <RefreshCw className="w-4 h-4 shrink-0" />
                        <span className="text-center leading-tight">
                          {ownerActionMode === 'transfer'
                            ? 'Tutup Form Pindah Pemilik'
                            : 'Ganti / Pindah Pemilik'}
                        </span>
                      </button>
                    </div>
                  ) : (
                    <div className="text-xs text-slate-500 pt-2 border-t border-slate-100 leading-relaxed break-words">
                      Hak perubahan profil pemilik utama terkunci untuk akun Manajer Cabang
                      {ownerConfig.email ? ` (${ownerConfig.email})` : ''}.
                    </div>
                  )}

                  {/* Form Cepat: Edit Nama Cabang */}
                  {hasPrimaryOwnerAuthority && ownerActionMode === 'branch' && (
                    <div className="p-3.5 sm:p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3 text-xs min-w-0">
                      <div>
                        <div className="text-sm sm:text-xs font-extrabold text-slate-900">
                          Edit Nama Cabang
                        </div>
                        <p className="text-[11px] text-slate-600 mt-0.5 leading-relaxed">
                          Nama cabang akan tampil otomatis pada sapaan Beranda (contoh: Selamat datang di Batu Licin).
                        </p>
                      </div>
                      {ownerFormError && (
                        <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-xs flex items-start gap-2">
                          <AlertCircle className="w-4 h-4 shrink-0 text-rose-600 mt-0.5" />
                          <span className="leading-snug">{ownerFormError}</span>
                        </div>
                      )}
                      <div>
                        <label className="block text-xs sm:text-[11px] font-bold text-slate-700 mb-1.5">
                          Nama Cabang
                        </label>
                        <input
                          type="text"
                          value={draftBranchName}
                          onChange={(e) => {
                            setDraftBranchName(e.target.value);
                            if (ownerFormError) setOwnerFormError(null);
                          }}
                          placeholder="Contoh: Batu Licin"
                          maxLength={120}
                          className="w-full min-h-[44px] sm:min-h-[38px] text-sm sm:text-xs px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-300 bg-white outline-none focus:border-teal-800"
                        />
                      </div>
                      <div className="flex flex-col-reverse sm:flex-row sm:items-center sm:justify-end gap-2 pt-1">
                        <button
                          type="button"
                          onClick={() => {
                            setOwnerActionMode('none');
                            setOwnerFormError(null);
                          }}
                          className="w-full sm:w-auto min-h-[44px] sm:min-h-[38px] px-4 py-2 rounded-xl sm:rounded-lg bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 text-xs font-bold cursor-pointer"
                        >
                          Batal
                        </button>
                        <button
                          type="button"
                          disabled={savingOwner}
                          onClick={async () => {
                            setSavingOwner(true);
                            setOwnerFormError(null);
                            try {
                              const ok = await onUpdateOwner({
                                nik: ownerConfig.nik,
                                name: ownerConfig.name,
                                email: ownerConfig.email || cloudUserEmail || '',
                                branchName: draftBranchName.trim(),
                                mode: 'branch_only',
                              });
                              if (ok) {
                                setOwnerActionMode('none');
                              }
                            } finally {
                              setSavingOwner(false);
                            }
                          }}
                          className="w-full sm:w-auto min-h-[44px] sm:min-h-[38px] px-4 py-2 rounded-xl sm:rounded-lg bg-teal-800 hover:bg-teal-900 disabled:opacity-60 text-white text-xs font-bold cursor-pointer"
                        >
                          {savingOwner ? 'Menyimpan...' : 'Simpan Nama Cabang'}
                        </button>
                      </div>
                    </div>
                  )}

                  {/* Form 1: Edit / Ganti Email Pemilik (Tanpa Reset Data Cabang) */}
                  {hasPrimaryOwnerAuthority && ownerActionMode === 'email' && (
                    <div className="p-3.5 sm:p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3 text-xs min-w-0">
                      <div>
                        <div className="text-sm sm:text-xs font-extrabold text-slate-900">
                          Edit / Ganti Email Pemilik
                        </div>
                        <p className="text-[11px] text-slate-600 mt-0.5 leading-relaxed">
                          Ganti email login akun pemilik saat ini jika email lama bermasalah. Nama Pemilik, NIK, dan seluruh data cabang tetap aman tanpa dihapus atau direset.
                        </p>
                      </div>

                      {ownerFormError && (
                        <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-xs flex items-start gap-2">
                          <AlertCircle className="w-4 h-4 shrink-0 text-rose-600 mt-0.5" />
                          <span className="leading-snug">{ownerFormError}</span>
                        </div>
                      )}

                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                        <div className="min-w-0">
                          <label className="block text-xs sm:text-[11px] font-bold text-slate-700 mb-1.5">
                            Email Pemilik Baru (Login Google)
                          </label>
                          <input
                            type="email"
                            value={draftOwnerEmail}
                            onChange={(e) => {
                              setDraftOwnerEmail(e.target.value);
                              if (ownerFormError) setOwnerFormError(null);
                            }}
                            placeholder="email.baru@gmail.com"
                            className="w-full min-h-[44px] sm:min-h-[38px] text-sm sm:text-xs px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-300 bg-white outline-none focus:border-teal-800"
                          />
                        </div>
                        <div className="min-w-0">
                          <label className="block text-xs sm:text-[11px] font-bold text-slate-700 mb-1.5">
                            Nama Cabang (Opsional)
                          </label>
                          <input
                            type="text"
                            value={draftBranchName}
                            onChange={(e) => setDraftBranchName(e.target.value)}
                            placeholder="Contoh: Batu Licin"
                            maxLength={120}
                            className="w-full min-h-[44px] sm:min-h-[38px] text-sm sm:text-xs px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-300 bg-white outline-none focus:border-teal-800"
                          />
                        </div>
                      </div>

                      <div className="flex flex-col-reverse sm:flex-row sm:items-center sm:justify-end gap-2 pt-1">
                        <button
                          type="button"
                          onClick={() => {
                            setOwnerActionMode('none');
                            setOwnerFormError(null);
                          }}
                          className="w-full sm:w-auto min-h-[44px] sm:min-h-[38px] px-4 py-2 rounded-xl sm:rounded-lg bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 text-xs font-bold cursor-pointer"
                        >
                          Batal
                        </button>
                        <button
                          type="button"
                          disabled={savingOwner}
                          onClick={async () => {
                            const cleanMail = draftOwnerEmail
                              .trim()
                              .toLowerCase();
                            if (
                              !cleanMail ||
                              !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanMail)
                            ) {
                              setOwnerFormError(
                                'Masukkan alamat email Google pemilik yang valid.'
                              );
                              return;
                            }
                            setSavingOwner(true);
                            setOwnerFormError(null);
                            try {
                              const ok = await onUpdateOwner({
                                nik: ownerConfig.nik,
                                name: ownerConfig.name,
                                email: cleanMail,
                                branchName: draftBranchName.trim(),
                                mode: 'email_only',
                              });
                              if (ok) {
                                setOwnerActionMode('none');
                              }
                            } finally {
                              setSavingOwner(false);
                            }
                          }}
                          className="w-full sm:w-auto min-h-[44px] sm:min-h-[38px] px-4 py-2 rounded-xl sm:rounded-lg bg-teal-800 hover:bg-teal-900 disabled:opacity-60 text-white text-xs font-bold cursor-pointer"
                        >
                          {savingOwner
                            ? 'Menyimpan...'
                            : 'Simpan Email Pemilik'}
                        </button>
                      </div>
                    </div>
                  )}

                  {/* Form 2: Ganti / Pindah Pemilik Penuh */}
                  {hasPrimaryOwnerAuthority &&
                    ownerActionMode === 'transfer' && (
                      <div className="p-3.5 sm:p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3 text-xs min-w-0">
                        <div>
                          <div className="text-sm sm:text-xs font-extrabold text-slate-900">
                            Ganti / Pindah Pemilik Cabang
                          </div>
                          <p className="text-[11px] text-slate-600 mt-0.5 leading-relaxed">
                            Pindahtangankan kepemilikan penuh cabang ke Manajer Cabang baru beserta NIK, Email, Nama Cabang, dan Kode Akses Cabang tanpa menghapus data cabang.
                          </p>
                        </div>

                        {ownerFormError && (
                          <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-xs flex items-start gap-2">
                            <AlertCircle className="w-4 h-4 shrink-0 text-rose-600 mt-0.5" />
                            <span className="leading-snug">{ownerFormError}</span>
                          </div>
                        )}

                        <div className="min-w-0">
                          <label className="block text-xs sm:text-[11px] font-bold text-slate-700 mb-1.5">
                            Pindahkan ke Staf Terdaftar (Opsional)
                          </label>
                          <select
                            value={transferPickNik}
                            onChange={(e) => {
                              const pickedNik = e.target.value;
                              setTransferPickNik(pickedNik);
                              const found = staffList.find(
                                (st) =>
                                  normalizeNik(st.nik) ===
                                  normalizeNik(pickedNik)
                              );
                              if (found) {
                                setDraftOwnerNik(found.nik);
                                setDraftOwnerName(found.name);
                                if (found.email) {
                                  setDraftOwnerEmail(found.email);
                                }
                              }
                            }}
                            className="w-full min-h-[44px] sm:min-h-[38px] text-sm sm:text-xs px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-300 bg-white outline-none focus:border-teal-800"
                          >
                            <option value="">
                              -- Pilih staf atau isi manual di bawah --
                            </option>
                            {staffList
                              .filter(
                                (st) =>
                                  Boolean(st.nik) &&
                                  normalizeNik(st.nik) !==
                                    normalizeNik(ownerConfig.nik)
                              )
                              .map((st, idx) => (
                                <option
                                  key={`${st.nik}_${idx}`}
                                  value={st.nik}
                                >
                                  {st.name} (NIK: {st.nik} · {st.position})
                                </option>
                              ))}
                          </select>
                        </div>

                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                          <div className="min-w-0">
                            <label className="block text-xs sm:text-[11px] font-bold text-slate-700 mb-1.5">
                              Nama Pemilik Baru
                            </label>
                            <input
                              type="text"
                              value={draftOwnerName}
                              onChange={(e) => {
                                setDraftOwnerName(e.target.value);
                                if (ownerFormError) setOwnerFormError(null);
                              }}
                              placeholder="Nama lengkap pemilik"
                              className="w-full min-h-[44px] sm:min-h-[38px] text-sm sm:text-xs px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-300 bg-white outline-none focus:border-teal-800"
                            />
                          </div>
                          <div className="min-w-0">
                            <label className="block text-xs sm:text-[11px] font-bold text-slate-700 mb-1.5">
                              NIK Pemilik Baru
                            </label>
                            <input
                              type="text"
                              value={draftOwnerNik}
                              onChange={(e) => {
                                setDraftOwnerNik(e.target.value);
                                if (ownerFormError) setOwnerFormError(null);
                              }}
                              placeholder="002446/2016"
                              className="w-full min-h-[44px] sm:min-h-[38px] text-sm sm:text-xs font-mono px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-300 bg-white outline-none focus:border-teal-800"
                            />
                          </div>
                          <div className="min-w-0">
                            <label className="block text-xs sm:text-[11px] font-bold text-slate-700 mb-1.5">
                              Email Pemilik (Login Google)
                            </label>
                            <input
                              type="email"
                              value={draftOwnerEmail}
                              onChange={(e) => {
                                setDraftOwnerEmail(e.target.value);
                                if (ownerFormError) setOwnerFormError(null);
                              }}
                              placeholder="email.pemilik@gmail.com"
                              className="w-full min-h-[44px] sm:min-h-[38px] text-sm sm:text-xs px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-300 bg-white outline-none focus:border-teal-800"
                            />
                          </div>
                          <div className="min-w-0">
                            <label className="block text-xs sm:text-[11px] font-bold text-slate-700 mb-1.5">
                              Nama Cabang
                            </label>
                            <input
                              type="text"
                              value={draftBranchName}
                              onChange={(e) =>
                                setDraftBranchName(e.target.value)
                              }
                              placeholder="Contoh: Batu Licin"
                              maxLength={120}
                              className="w-full min-h-[44px] sm:min-h-[38px] text-sm sm:text-xs px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-300 bg-white outline-none focus:border-teal-800"
                            />
                          </div>
                        </div>

                        <div className="min-w-0">
                          <label className="block text-xs sm:text-[11px] font-bold text-slate-700 mb-1.5">
                            Kode Akses Cabang
                          </label>
                          <input
                            type="text"
                            value={draftTransferAccessCode}
                            onChange={(e) => {
                              setDraftTransferAccessCode(
                                e.target.value.toUpperCase()
                              );
                              if (ownerFormError) setOwnerFormError(null);
                            }}
                            placeholder="Contoh: KMD2026"
                            maxLength={32}
                            className="w-full min-h-[44px] sm:min-h-[38px] text-sm sm:text-xs font-mono font-bold tracking-wider uppercase px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-300 bg-white outline-none focus:border-teal-800"
                          />
                        </div>

                        <div className="flex flex-col-reverse sm:flex-row sm:items-center sm:justify-end gap-2 pt-1">
                          <button
                            type="button"
                            onClick={() => {
                              setOwnerActionMode('none');
                              setOwnerFormError(null);
                              setTransferPickNik('');
                            }}
                            className="w-full sm:w-auto min-h-[44px] sm:min-h-[38px] px-4 py-2 rounded-xl sm:rounded-lg bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 text-xs font-bold cursor-pointer"
                          >
                            Batal
                          </button>
                          <button
                            type="button"
                            disabled={savingOwner}
                            onClick={async () => {
                              const cleanNik = draftOwnerNik.trim();
                              const cleanName = draftOwnerName.trim();
                              const cleanMail = draftOwnerEmail
                                .trim()
                                .toLowerCase();
                              const cleanCode = draftTransferAccessCode
                                .trim()
                                .replace(/\s+/g, '')
                                .toUpperCase();
                              if (!cleanNik || !cleanName) {
                                setOwnerFormError(
                                  'Nama Pemilik dan NIK Pemilik tidak boleh kosong.'
                                );
                                return;
                              }
                              if (
                                !cleanMail ||
                                !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanMail)
                              ) {
                                setOwnerFormError(
                                  'Masukkan alamat email Google pemilik yang valid.'
                                );
                                return;
                              }
                              if (cleanCode.length < 3) {
                                setOwnerFormError(
                                  'Kode Akses Cabang minimal 3 karakter huruf atau angka.'
                                );
                                return;
                              }
                              setSavingOwner(true);
                              setOwnerFormError(null);
                              try {
                                const ok = await onUpdateOwner({
                                  nik: cleanNik,
                                  name: cleanName,
                                  email: cleanMail,
                                  branchName: draftBranchName.trim(),
                                  accessCode: cleanCode,
                                  mode: 'transfer',
                                });
                                if (ok) {
                                  setOwnerActionMode('none');
                                  setTransferPickNik('');
                                  setDraftAccessCode(cleanCode);
                                }
                              } finally {
                                setSavingOwner(false);
                              }
                            }}
                            className="w-full sm:w-auto min-h-[44px] sm:min-h-[38px] px-4 py-2 rounded-xl sm:rounded-lg bg-teal-800 hover:bg-teal-900 disabled:opacity-60 text-white text-xs font-bold cursor-pointer"
                          >
                            {savingOwner
                              ? 'Menyimpan...'
                              : 'Simpan / Pindahkan Pemilik'}
                          </button>
                        </div>
                      </div>
                    )}
                </div>

                {/* Kartu 2: Kode Akses Cabang */}
                <div className="p-3.5 sm:p-5 rounded-xl bg-white border border-slate-200 flex flex-col justify-between gap-3.5 min-w-0">
                  <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 min-w-0">
                    <div className="flex items-start gap-3 min-w-0">
                      <div className="w-10 h-10 rounded-xl bg-teal-50 border border-teal-200 text-teal-800 flex items-center justify-center shrink-0">
                        <KeyRound className="w-5 h-5" />
                      </div>
                      <div className="min-w-0 flex-1">
                        <div className="text-[11px] font-bold uppercase tracking-wider text-teal-800">
                          Kode Akses Cabang
                        </div>
                        <div className="text-xs text-slate-500 mt-0.5 leading-relaxed">
                          Dipakai staf resmi cabang saat masuk aplikasi.
                        </div>
                      </div>
                    </div>

                    <div className="w-full sm:w-auto flex items-center justify-between sm:justify-end gap-2 px-3 py-2 sm:p-0 rounded-xl sm:rounded-none bg-teal-50/70 sm:bg-transparent border border-teal-100 sm:border-0 min-w-0">
                      <span className="sm:px-3 sm:py-1.5 sm:rounded-lg sm:bg-slate-50 sm:border sm:border-slate-200 font-mono text-sm font-extrabold text-teal-900 tracking-wider break-all min-w-0">
                        {branchAccessCode}
                      </span>
                      <button
                        type="button"
                        onClick={async () => {
                          try {
                            await navigator.clipboard.writeText(
                              branchAccessCode
                            );
                            setCopiedAccessCode(true);
                            setTimeout(
                              () => setCopiedAccessCode(false),
                              2000
                            );
                          } catch {
                            // ignore clipboard error
                          }
                        }}
                        className="inline-flex items-center justify-center gap-1.5 min-h-[38px] px-3.5 py-1.5 rounded-lg bg-white border border-slate-200 hover:bg-slate-50 active:bg-slate-100 text-slate-700 text-xs font-bold cursor-pointer transition-colors shrink-0"
                        title="Salin Kode Akses"
                      >
                        {copiedAccessCode ? (
                          <>
                            <Check className="w-3.5 h-3.5 text-teal-800" />
                            <span className="text-teal-800">Tersalin</span>
                          </>
                        ) : (
                          <>
                            <Copy className="w-3.5 h-3.5" />
                            <span>Salin</span>
                          </>
                        )}
                      </button>
                    </div>
                  </div>

                  {accessCodeError && (
                    <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-xs flex items-start gap-2">
                      <AlertCircle className="w-4 h-4 shrink-0 text-rose-600 mt-0.5" />
                      <span className="leading-snug">{accessCodeError}</span>
                    </div>
                  )}

                  <div className="flex flex-col sm:flex-row gap-2.5">
                    <input
                      type="text"
                      value={draftAccessCode}
                      onChange={(e) => {
                        setDraftAccessCode(e.target.value.toUpperCase());
                        if (accessCodeError) setAccessCodeError(null);
                      }}
                      placeholder="Contoh: BATULICIN2026"
                      maxLength={32}
                      className="w-full sm:flex-1 min-w-0 min-h-[44px] sm:min-h-[40px] text-sm sm:text-xs font-mono font-bold tracking-wider uppercase px-3 py-2.5 sm:py-2 rounded-xl sm:rounded-lg border border-slate-200 bg-slate-50/70 focus:bg-white outline-none focus:border-teal-800"
                    />
                    <div className="grid grid-cols-2 sm:flex sm:items-center gap-2 shrink-0">
                      <button
                        type="button"
                        disabled={savingAccessCode}
                        onClick={async () => {
                          const clean = draftAccessCode
                            .trim()
                            .replace(/\s+/g, '')
                            .toUpperCase();
                          if (clean.length < 3) {
                            setAccessCodeError(
                              'Kode Akses minimal 3 karakter huruf atau angka.'
                            );
                            return;
                          }
                          setSavingAccessCode(true);
                          try {
                            const ok = await onUpdateAccessCode(clean, false);
                            if (ok) {
                              setDraftAccessCode(clean);
                            }
                          } finally {
                            setSavingAccessCode(false);
                          }
                        }}
                        className="w-full sm:w-auto min-h-[44px] sm:min-h-[40px] inline-flex items-center justify-center px-3.5 py-2 rounded-xl sm:rounded-lg bg-teal-800 hover:bg-teal-900 active:bg-teal-900 disabled:opacity-60 text-white text-xs font-bold transition-colors cursor-pointer"
                      >
                        {savingAccessCode ? 'Menyimpan...' : 'Simpan Kode'}
                      </button>
                      <button
                        type="button"
                        disabled={savingAccessCode}
                        onClick={async () => {
                          const randomSuffix = Math.floor(
                            1000 + Math.random() * 9000
                          );
                          const resetCode = `KMD${randomSuffix}`;
                          setSavingAccessCode(true);
                          try {
                            const ok = await onUpdateAccessCode(
                              resetCode,
                              true
                            );
                            if (ok) {
                              setDraftAccessCode(resetCode);
                              setAccessCodeError(null);
                            }
                          } finally {
                            setSavingAccessCode(false);
                          }
                        }}
                        className="w-full sm:w-auto min-h-[44px] sm:min-h-[40px] inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-xl sm:rounded-lg bg-white border border-slate-200 hover:bg-slate-50 active:bg-slate-100 disabled:opacity-60 text-slate-700 text-xs font-bold transition-colors cursor-pointer"
                        title="Buat Kode Akses baru secara otomatis"
                      >
                        <RefreshCw className="w-3.5 h-3.5 shrink-0" />
                        <span>Reset Kode</span>
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            );
          })()}

          {/* SUB-PANEL: TEXT HOME */}
          {isManagerView && section === 'texthome' && (
            <div className="space-y-4">
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Teks di bawah kalimat &ldquo;Selamat datang&rdquo;
                </label>
                <textarea
                  rows={5}
                  value={editMotivation}
                  onChange={(e) => setEditMotivation(e.target.value)}
                  placeholder="Masukkan kata-kata sambutan atau pengingat untuk ditampilkan di halaman Home..."
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-teal-700 outline-none"
                />
              </div>
              <button
                type="button"
                onClick={() => {
                  onSaveHomeText(editMotivation);
                  onChangeSection('menu');
                }}
                className="w-full py-3 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white font-bold text-sm transition-colors cursor-pointer"
              >
                Simpan Perubahan Teks Home
              </button>
            </div>
          )}

          {/* SUB-PANEL: STAFF */}
          {isManagerView &&
            section === 'staff' &&
            (() => {
              const normalizedSearch = staffSearchQuery.trim().toLowerCase();
              const filteredStaffEntries = staffList
                .map((st, idx) => ({ st, idx }))
                .filter(({ st }) => {
                  if (!normalizedSearch) return true;
                  const matchedCloud = st.nik
                    ? cloudMembers.find(
                        (m) => normalizeNik(m.nik) === normalizeNik(st.nik)
                      )
                    : undefined;
                  const matchedReg = st.nik
                    ? registeredAccounts.find(
                        (acc) => normalizeNik(acc.nik) === normalizeNik(st.nik)
                      )
                    : undefined;
                  const emailText =
                    matchedReg?.email || st.email || matchedCloud?.email || '';
                  return (
                    st.name.toLowerCase().includes(normalizedSearch) ||
                    (st.nik || '').toLowerCase().includes(normalizedSearch) ||
                    (st.position || '').toLowerCase().includes(normalizedSearch) ||
                    emailText.toLowerCase().includes(normalizedSearch)
                  );
                });

              const filteredCloudMembers = cloudMembers.filter((m) => {
                if (!normalizedSearch) return true;
                return (
                  m.name.toLowerCase().includes(normalizedSearch) ||
                  (m.nik || '').toLowerCase().includes(normalizedSearch) ||
                  (m.email || '').toLowerCase().includes(normalizedSearch) ||
                  (m.position || '').toLowerCase().includes(normalizedSearch)
                );
              });

              return (
                <div className="space-y-4">
                  {/* Navigasi Sub-Tab Bersih (3 Tab) */}
                  <div
                    role="tablist"
                    aria-label="Navigasi Pengelolaan Staf"
                    className="grid grid-cols-3 gap-1 p-1 rounded-xl bg-slate-100 border border-slate-200"
                  >
                    <button
                      type="button"
                      role="tab"
                      aria-selected={staffSubTab === 'list'}
                      onClick={() => setStaffSubTab('list')}
                      className={`flex items-center justify-center gap-1.5 px-2.5 py-2 rounded-lg text-[11px] sm:text-xs font-bold transition-all cursor-pointer ${
                        staffSubTab === 'list'
                          ? 'bg-white text-teal-800 shadow-xs border border-slate-200'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      <Users className="w-3.5 h-3.5 shrink-0" />
                      <span className="truncate">Daftar Staf</span>
                      <span
                        className={`px-1.5 py-0.5 rounded-md text-[10px] font-mono tabular-nums ${
                          staffSubTab === 'list'
                            ? 'bg-teal-50 text-teal-800 border border-teal-200'
                            : 'bg-slate-200/80 text-slate-700'
                        }`}
                      >
                        {staffList.length}
                      </span>
                    </button>

                    <button
                      type="button"
                      role="tab"
                      aria-selected={staffSubTab === 'add'}
                      onClick={() => setStaffSubTab('add')}
                      className={`flex items-center justify-center gap-1.5 px-2.5 py-2 rounded-lg text-[11px] sm:text-xs font-bold transition-all cursor-pointer ${
                        staffSubTab === 'add'
                          ? 'bg-white text-teal-800 shadow-xs border border-slate-200'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      <UserPlus className="w-3.5 h-3.5 shrink-0" />
                      <span className="truncate">Tambah Staf Baru</span>
                    </button>

                    <button
                      type="button"
                      role="tab"
                      aria-selected={staffSubTab === 'system'}
                      onClick={() => setStaffSubTab('system')}
                      className={`flex items-center justify-center gap-1.5 px-2.5 py-2 rounded-lg text-[11px] sm:text-xs font-bold transition-all cursor-pointer ${
                        staffSubTab === 'system'
                          ? 'bg-white text-teal-800 shadow-xs border border-slate-200'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      <ShieldCheck className="w-3.5 h-3.5 shrink-0" />
                      <span className="truncate">Permintaan &amp; Sistem</span>
                      {pendingCloudRequests.length > 0 && (
                        <span className="px-1.5 py-0.5 rounded-full bg-rose-600 text-white text-[10px] font-mono font-extrabold tabular-nums">
                          {pendingCloudRequests.length}
                        </span>
                      )}
                    </button>
                  </div>

                  {/* TAB 1: DAFTAR STAF */}
                  {staffSubTab === 'list' && (
                    <div className="space-y-3">
                      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                        <div className="relative flex-1">
                          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                          <input
                            type="text"
                            value={staffSearchQuery}
                            onChange={(e) => setStaffSearchQuery(e.target.value)}
                            placeholder="Cari nama, NIK, email, atau jabatan staf..."
                            className="w-full text-xs pl-8 pr-8 py-2 rounded-lg border border-slate-200 bg-white outline-none focus:border-teal-800"
                          />
                          {staffSearchQuery && (
                            <button
                              type="button"
                              onClick={() => setStaffSearchQuery('')}
                              className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                              aria-label="Hapus pencarian"
                            >
                              <X className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>

                        {staffList.some(
                          (st) =>
                            !st.isOwner &&
                            normalizeNik(st.nik) !==
                              normalizeNik(ownerConfig.nik)
                        ) &&
                          !confirmResetStaff && (
                            <button
                              type="button"
                              onClick={() => setConfirmResetStaff(true)}
                              className="inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg bg-white border border-rose-200 hover:bg-rose-50 text-rose-700 text-xs font-bold transition-colors cursor-pointer shrink-0"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              <span>Reset Daftar Staf</span>
                            </button>
                          )}
                      </div>

                      {confirmResetStaff && (
                        <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                          <span className="font-semibold text-rose-900">
                            Kosongkan seluruh staf non-pemilik &amp; akun staf
                            terdaftar (Pemilik tetap tersimpan)?
                          </span>
                          <div className="flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => {
                                onResetStaffList();
                                setConfirmResetStaff(false);
                              }}
                              className="px-2.5 py-1 rounded-md bg-rose-700 hover:bg-rose-800 text-white font-bold text-[11px] cursor-pointer"
                            >
                              Ya, Kosongkan
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmResetStaff(false)}
                              className="px-2.5 py-1 rounded-md bg-white border border-slate-300 text-slate-700 font-bold text-[11px] cursor-pointer"
                            >
                              Batal
                            </button>
                          </div>
                        </div>
                      )}

                      {filteredStaffEntries.length === 0 ? (
                        <div className="p-6 rounded-xl bg-white border border-slate-200 text-center text-xs text-slate-500">
                          {staffList.length === 0
                            ? 'Belum ada staf terdaftar. Tambahkan melalui tab Tambah Staf Baru.'
                            : 'Tidak ada staf yang cocok dengan pencarian Anda.'}
                        </div>
                      ) : (
                        <div className="space-y-2 max-h-[360px] overflow-y-auto pr-0.5">
                          {filteredStaffEntries.map(({ st, idx }) => {
                            const matchedCloud = st.nik
                              ? cloudMembers.find(
                                  (m) =>
                                    normalizeNik(m.nik) === normalizeNik(st.nik)
                                )
                              : undefined;
                            const matchedReg = st.nik
                              ? registeredAccounts.find(
                                  (acc) =>
                                    normalizeNik(acc.nik) ===
                                    normalizeNik(st.nik)
                                )
                              : undefined;
                            const staffEmail =
                              matchedReg?.email ||
                              st.email ||
                              matchedCloud?.email;
                            const cloudLoggedIn = matchedCloud
                              ? isRealLoginTimestamp(matchedCloud.lastLogin)
                              : false;
                            const localLoggedIn = isRealLoginTimestamp(
                              st.lastLogin
                            );
                            const isLoggedIn = cloudLoggedIn || localLoggedIn;
                            const displayLogin = cloudLoggedIn
                              ? matchedCloud!.lastLogin
                              : st.lastLogin || '-';
                            const displayDevice = cloudLoggedIn
                              ? matchedCloud!.device || st.device || '-'
                              : st.device || '-';
                            const isConfirmingLocalDelete =
                              confirmDeleteLocalIdx === idx;
                            const isOwnerRow =
                              Boolean(st.isOwner) ||
                              (Boolean(st.nik) &&
                                normalizeNik(st.nik) ===
                                  normalizeNik(ownerConfig.nik)) ||
                              (staffEmail || '').trim().toLowerCase() ===
                                BOOTSTRAP_ADMIN_EMAIL.toLowerCase();
                            const isMsaFsaStaff =
                              isMsaOrFsaPosition(st.position) ||
                              isAsmenPosition(st.position);
                            const isTamuStaff = isTamuPosition(st.position);
                            const isAutoFullStaff = isMsaFsaStaff || isTamuStaff;
                            const hasStandardPosOption =
                              st.position === 'MANAJER' ||
                              st.position === 'ASMEN' ||
                              st.position === 'MSA/FSA' ||
                              st.position === 'STAF LAPANG' ||
                              st.position === 'TAMU';

                            return (
                              <div
                                key={`${st.nik}_${st.name}_${idx}`}
                                className={`p-3 rounded-xl border bg-white space-y-2 text-xs ${
                                  isOwnerRow
                                    ? 'border-teal-300'
                                    : 'border-slate-200'
                                }`}
                              >
                                <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-2.5">
                                  <div className="min-w-0 space-y-1">
                                    <div className="flex flex-wrap items-center gap-1.5">
                                      <span className="font-extrabold text-slate-900 text-sm">
                                        {st.name}
                                      </span>
                                      <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 font-mono text-[11px] font-medium">
                                        NIK {st.nik || '-'}
                                      </span>
                                      {isOwnerRow && (
                                        <span className="text-[10px] font-bold px-2 py-0.5 rounded-md bg-teal-800 text-white">
                                          Pemilik · Manajer
                                        </span>
                                      )}
                                      {isLoggedIn ? (
                                        <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-50 text-emerald-800 border border-emerald-200 text-[10px] font-bold">
                                          <UserCheck className="w-3 h-3 shrink-0" />
                                          <span>Sudah Login · {displayLogin}</span>
                                        </span>
                                      ) : (
                                        <span className="inline-flex items-center px-2 py-0.5 rounded-md bg-slate-100 text-slate-600 border border-slate-200 text-[10px] font-semibold">
                                          Terdaftar · Belum Login
                                        </span>
                                      )}
                                    </div>

                                    <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 text-[11px] text-slate-600">
                                      <div className="inline-flex items-center gap-1">
                                        <span className="text-slate-500">
                                          Jabatan:
                                        </span>
                                        {isOwnerRow ? (
                                          <strong className="text-teal-800">
                                            MANAGER CABANG
                                          </strong>
                                        ) : (
                                          <select
                                            aria-label={`Edit jabatan ${st.name}`}
                                            value={st.position || 'STAF LAPANG'}
                                            onChange={(e) => {
                                              if (onUpdateStaffPosition) {
                                                onUpdateStaffPosition(
                                                  idx,
                                                  e.target.value
                                                );
                                              }
                                            }}
                                            className="text-[11px] font-bold px-2 py-0.5 rounded-md border border-slate-200 bg-slate-50 text-slate-900 outline-none focus:border-teal-800"
                                          >
                                            {!hasStandardPosOption &&
                                              st.position && (
                                                <option value={st.position}>
                                                  {st.position}
                                                </option>
                                              )}
                                            <option value="MANAJER">
                                              MANAJER
                                            </option>
                                            <option value="ASMEN">ASMEN</option>
                                            <option value="MSA/FSA">
                                              MSA/FSA
                                            </option>
                                            <option value="STAF LAPANG">
                                              STAF LAPANG
                                            </option>
                                            <option value="TAMU">TAMU</option>
                                          </select>
                                        )}
                                      </div>

                                      <span className="text-slate-300">|</span>

                                      <span
                                        className={
                                          isOwnerRow ||
                                          isAutoFullStaff ||
                                          st.accessMode === 'FULL'
                                            ? 'text-teal-800 font-semibold'
                                            : 'text-slate-500 font-medium'
                                        }
                                      >
                                        {isTamuStaff
                                          ? 'Tamu · Baca Saja'
                                          : isOwnerRow ||
                                            isMsaFsaStaff ||
                                            st.accessMode === 'FULL'
                                          ? 'Akses Semua Fitur'
                                          : 'Akses Standar'}
                                      </span>

                                      <span className="text-slate-300">|</span>

                                      {staffEmail ? (
                                        <span className="inline-flex items-center gap-1 text-slate-600">
                                          <Mail className="w-3 h-3 text-teal-800 shrink-0" />
                                          <span>{staffEmail}</span>
                                        </span>
                                      ) : (
                                        !isOwnerRow && (
                                          <span className="inline-flex items-center gap-1 text-slate-500 italic">
                                            <Mail className="w-3 h-3 text-slate-400 shrink-0" />
                                            <span>
                                              Email menunggu login pertama
                                            </span>
                                          </span>
                                        )
                                      )}
                                    </div>
                                  </div>

                                  <div className="flex sm:flex-col items-center sm:items-end justify-between sm:justify-start gap-2 shrink-0">
                                    {(!isOwnerRow || hasPrimaryOwnerAuthority) && (
                                      <button
                                        type="button"
                                        onClick={() => onLoginAsStaff(idx)}
                                        className="px-2.5 py-1.5 rounded-lg bg-teal-800 hover:bg-teal-900 text-white font-bold text-[11px] transition-colors cursor-pointer"
                                      >
                                        Pratinjau Lokal
                                      </button>
                                    )}
                                    <label
                                      className={`inline-flex items-center gap-1.5 text-[11px] font-semibold text-teal-800 select-none ${
                                        isOwnerRow || isAutoFullStaff
                                          ? 'opacity-75 cursor-not-allowed'
                                          : 'cursor-pointer'
                                      }`}
                                    >
                                      <input
                                        type="checkbox"
                                        checked={
                                          isOwnerRow ||
                                          isAutoFullStaff ||
                                          st.accessMode === 'FULL'
                                        }
                                        disabled={isOwnerRow || isAutoFullStaff}
                                        onChange={(e) => {
                                          if (isOwnerRow || isAutoFullStaff)
                                            return;
                                          const isFull = e.target.checked;
                                          onUpdateStaffAccess(
                                            idx,
                                            isFull ? 'FULL' : 'SELECTED',
                                            isFull ? 'ALL' : st.name
                                          );
                                        }}
                                        className="w-3.5 h-3.5 accent-teal-800 rounded cursor-pointer disabled:cursor-not-allowed"
                                      />
                                      <span>Akses Semua Fitur</span>
                                    </label>
                                  </div>
                                </div>

                                <div className="pt-2 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                                  <div className="text-slate-500 flex flex-wrap items-center gap-x-2 gap-y-1">
                                    <span>
                                      Login terakhir:{' '}
                                      <strong className="text-slate-700">
                                        {displayLogin}
                                      </strong>
                                    </span>
                                    <span className="text-slate-300">·</span>
                                    <span>
                                      Device:{' '}
                                      <strong className="text-slate-700">
                                        {displayDevice}
                                      </strong>
                                    </span>
                                    {(!isOwnerRow ||
                                      hasPrimaryOwnerAuthority) && (
                                      <>
                                        <span className="text-slate-300">
                                          ·
                                        </span>
                                        <label className="inline-flex items-center gap-1 text-slate-700 cursor-pointer">
                                          <input
                                            type="checkbox"
                                            checked={st.savedSession !== false}
                                            onChange={(e) =>
                                              onToggleStaffSession(
                                                idx,
                                                e.target.checked
                                              )
                                            }
                                            className="w-3.5 h-3.5 accent-teal-800 rounded cursor-pointer"
                                          />
                                          <span>Simpan sesi</span>
                                        </label>
                                      </>
                                    )}
                                  </div>

                                  <div className="flex flex-wrap items-center gap-1.5">
                                    {(!isOwnerRow ||
                                      hasPrimaryOwnerAuthority) && (
                                      <button
                                        type="button"
                                        onClick={() => onResetStaffDevice(idx)}
                                        className="px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-[11px] transition-colors cursor-pointer"
                                      >
                                        Reset Device
                                      </button>
                                    )}
                                    {!isOwnerRow && (
                                      <button
                                        type="button"
                                        onClick={() => onResetStaffEmail(idx)}
                                        className="px-2.5 py-1 rounded-lg bg-white border border-slate-200 hover:bg-slate-50 text-slate-700 font-bold text-[11px] transition-colors cursor-pointer"
                                      >
                                        Reset Email
                                      </button>
                                    )}
                                    {isOwnerRow ? (
                                      <span className="text-[11px] font-semibold text-teal-800 pl-1">
                                        {hasPrimaryOwnerAuthority
                                          ? 'Pemilik Aktif'
                                          : 'Pemilik Terkunci'}
                                      </span>
                                    ) : (
                                      !isConfirmingLocalDelete && (
                                        <button
                                          type="button"
                                          onClick={() =>
                                            setConfirmDeleteLocalIdx(idx)
                                          }
                                          className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 font-bold text-[11px] transition-colors cursor-pointer"
                                        >
                                          <Trash2 className="w-3 h-3" />
                                          <span>Hapus</span>
                                        </button>
                                      )
                                    )}
                                  </div>
                                </div>

                                {isConfirmingLocalDelete && (
                                  <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 flex flex-wrap items-center justify-between gap-2">
                                    <span className="text-[11px] font-semibold text-rose-900">
                                      Hapus staf <strong>{st.name}</strong> (NIK:{' '}
                                      {st.nik || '-'}) dari daftar?
                                    </span>
                                    <div className="flex items-center gap-1.5">
                                      <button
                                        type="button"
                                        onClick={() => {
                                          onDeleteStaff(idx);
                                          setConfirmDeleteLocalIdx(null);
                                        }}
                                        className="px-2.5 py-1 rounded-md bg-rose-700 hover:bg-rose-800 text-white font-bold text-[11px] cursor-pointer"
                                      >
                                        Ya, Hapus
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() =>
                                          setConfirmDeleteLocalIdx(null)
                                        }
                                        className="px-2.5 py-1 rounded-md bg-white border border-slate-300 text-slate-700 font-bold text-[11px] cursor-pointer"
                                      >
                                        Batal
                                      </button>
                                    </div>
                                  </div>
                                )}
                              </div>
                            );
                          })}
                        </div>
                      )}

                      {/* Bagian Sekunder Ringkas: Staf Terhubung Online */}
                      {hasCloudManagerAccess && cloudMembers.length > 0 && (
                        <div className="rounded-xl border border-slate-200 bg-white overflow-hidden">
                          <button
                            type="button"
                            onClick={() =>
                              setShowCloudMembers((prev) => !prev)
                            }
                            className="w-full px-3.5 py-2.5 flex items-center justify-between gap-2 bg-slate-50/70 hover:bg-slate-100/80 text-left transition-colors cursor-pointer"
                          >
                            <div className="flex items-center gap-2">
                              <span className="text-xs font-extrabold text-slate-800">
                                Staf Terhubung Online
                              </span>
                              <span className="px-1.5 py-0.5 rounded-md bg-teal-50 border border-teal-200 text-teal-800 text-[10px] font-mono font-bold">
                                {filteredCloudMembers.length}
                              </span>
                            </div>
                            <ChevronDown
                              className={`w-4 h-4 text-slate-500 transition-transform ${
                                showCloudMembers ? 'rotate-180' : ''
                              }`}
                            />
                          </button>

                          {showCloudMembers && (
                            <div className="p-3 space-y-2 max-h-60 overflow-y-auto border-t border-slate-200">
                              {filteredCloudMembers.map((m) => {
                                const cloudHasLoggedIn = isRealLoginTimestamp(
                                  m.lastLogin
                                );
                                const isConfirmingDelete =
                                  confirmDeleteCloudUid === m.uid;
                                const isOwnerCloudRow =
                                  m.email?.trim().toLowerCase() ===
                                    BOOTSTRAP_ADMIN_EMAIL.toLowerCase() ||
                                  (Boolean(m.nik) &&
                                    normalizeNik(m.nik) ===
                                      normalizeNik(ownerConfig.nik));
                                const isMsaFsaMember =
                                  isMsaOrFsaPosition(m.position) ||
                                  isAsmenPosition(m.position);
                                const isAutoFullMember =
                                  isMsaFsaMember || isTamuPosition(m.position);
                                const hasStandardPos =
                                  m.position === 'MANAJER' ||
                                  m.position === 'ASMEN' ||
                                  m.position === 'MSA/FSA' ||
                                  m.position === 'STAF LAPANG' ||
                                  m.position === 'TAMU';

                                return (
                                  <div
                                    key={m.uid}
                                    className="p-2.5 rounded-lg border border-slate-200 bg-white text-xs space-y-2"
                                  >
                                    <div className="flex flex-wrap items-start justify-between gap-2">
                                      <div className="min-w-0 space-y-0.5">
                                        <div className="font-bold text-slate-900">
                                          {m.name}{' '}
                                          <span className="font-mono text-slate-500">
                                            ({m.nik})
                                          </span>
                                        </div>
                                        <div className="text-slate-500 flex flex-wrap items-center gap-1.5">
                                          <span>{m.email} ·</span>
                                          {isOwnerCloudRow ? (
                                            <span className="font-semibold text-teal-800">
                                              {m.position}
                                            </span>
                                          ) : (
                                            <select
                                              aria-label={`Ubah jabatan online ${m.name}`}
                                              value={m.position || 'STAF LAPANG'}
                                              onChange={(e) => {
                                                const nextPos = e.target.value;
                                                const forceFull =
                                                  isMsaOrFsaPosition(nextPos) ||
                                                  isAsmenPosition(nextPos) ||
                                                  isTamuPosition(nextPos) ||
                                                  nextPos === 'MANAJER';
                                                onUpdateCloudMember(m, {
                                                  position: nextPos,
                                                  ...(forceFull
                                                    ? {
                                                        accessMode: 'FULL',
                                                        assignedStaff: 'ALL',
                                                      }
                                                    : {
                                                        accessMode: 'SELECTED',
                                                        assignedStaff: m.name,
                                                      }),
                                                });
                                              }}
                                              className="text-[11px] font-bold px-2 py-0.5 rounded-md border border-slate-200 bg-slate-50 text-slate-800 outline-none focus:border-teal-800"
                                            >
                                              {!hasStandardPos && m.position && (
                                                <option value={m.position}>
                                                  {m.position}
                                                </option>
                                              )}
                                              <option value="MANAJER">
                                                MANAJER
                                              </option>
                                              <option value="ASMEN">
                                                ASMEN
                                              </option>
                                              <option value="MSA/FSA">
                                                MSA/FSA
                                              </option>
                                              <option value="STAF LAPANG">
                                                STAF LAPANG
                                              </option>
                                              <option value="TAMU">TAMU</option>
                                            </select>
                                          )}
                                        </div>
                                        <div className="pt-0.5">
                                          {cloudHasLoggedIn ? (
                                            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-emerald-50 text-emerald-800 border border-emerald-200 text-[10px] font-semibold">
                                              <UserCheck className="w-3 h-3 shrink-0" />
                                              <span>
                                                Sudah Login · {m.lastLogin} (
                                                {m.device || 'Perangkat'})
                                              </span>
                                            </span>
                                          ) : (
                                            <span className="inline-flex items-center px-2 py-0.5 rounded-md bg-slate-100 text-slate-600 border border-slate-200 text-[10px] font-semibold">
                                              Terdaftar · Belum Login (
                                              {m.lastLogin || 'Baru Disetujui'})
                                            </span>
                                          )}
                                        </div>
                                      </div>

                                      {isOwnerCloudRow ? (
                                        <span className="px-2 py-1 rounded-md bg-teal-50 border border-teal-200 text-teal-800 text-[10px] font-bold shrink-0">
                                          Pemilik Utama · Terkunci
                                        </span>
                                      ) : (
                                        <div className="flex flex-col items-end gap-1.5 shrink-0">
                                          <div className="flex items-center gap-1.5">
                                            <button
                                              type="button"
                                              onClick={() =>
                                                onUpdateCloudMember(m, {
                                                  active: !m.active,
                                                })
                                              }
                                              className={`px-2 py-1 rounded-md font-bold text-[11px] cursor-pointer ${
                                                m.active
                                                  ? 'bg-teal-50 text-teal-800 border border-teal-200'
                                                  : 'bg-rose-50 text-rose-700 border border-rose-200'
                                              }`}
                                            >
                                              {m.active ? 'Aktif' : 'Nonaktif'}
                                            </button>
                                            {!isConfirmingDelete && (
                                              <button
                                                type="button"
                                                onClick={() =>
                                                  setConfirmDeleteCloudUid(
                                                    m.uid
                                                  )
                                                }
                                                className="inline-flex items-center gap-1 px-2 py-1 rounded-md bg-rose-50 hover:bg-rose-100 text-rose-700 font-bold text-[11px] transition-colors cursor-pointer"
                                                title="Hapus staf terdaftar"
                                              >
                                                <Trash2 className="w-3 h-3" />
                                                <span>Hapus</span>
                                              </button>
                                            )}
                                          </div>
                                          <label
                                            className={`inline-flex items-center gap-1 text-[11px] font-semibold text-teal-800 select-none ${
                                              isAutoFullMember
                                                ? 'opacity-75 cursor-not-allowed'
                                                : 'cursor-pointer'
                                            }`}
                                          >
                                            <input
                                              type="checkbox"
                                              checked={
                                                isAutoFullMember ||
                                                m.accessMode === 'FULL'
                                              }
                                              disabled={isAutoFullMember}
                                              onChange={(e) => {
                                                if (isAutoFullMember) return;
                                                const isFull = e.target.checked;
                                                onUpdateCloudMember(m, {
                                                  accessMode: isFull
                                                    ? 'FULL'
                                                    : 'SELECTED',
                                                  assignedStaff: isFull
                                                    ? 'ALL'
                                                    : m.name,
                                                });
                                              }}
                                              className="w-3.5 h-3.5 accent-teal-800 rounded cursor-pointer disabled:cursor-not-allowed"
                                            />
                                            <span>Akses Semua Fitur</span>
                                          </label>
                                        </div>
                                      )}
                                    </div>

                                    {!isOwnerCloudRow && isConfirmingDelete && (
                                      <div className="p-2 rounded-lg bg-rose-50 border border-rose-200 flex flex-wrap items-center justify-between gap-2">
                                        <span className="text-[11px] font-semibold text-rose-900">
                                          Hapus akses staf{' '}
                                          <strong>{m.name}</strong> (NIK:{' '}
                                          {m.nik})?
                                        </span>
                                        <div className="flex items-center gap-1.5">
                                          <button
                                            type="button"
                                            onClick={() => {
                                              onDeleteCloudMember(m);
                                              setConfirmDeleteCloudUid(null);
                                            }}
                                            className="px-2.5 py-1 rounded-md bg-rose-700 hover:bg-rose-800 text-white font-bold text-[11px] cursor-pointer"
                                          >
                                            Ya, Hapus
                                          </button>
                                          <button
                                            type="button"
                                            onClick={() =>
                                              setConfirmDeleteCloudUid(null)
                                            }
                                            className="px-2.5 py-1 rounded-md bg-white border border-slate-300 text-slate-700 font-bold text-[11px] cursor-pointer"
                                          >
                                            Batal
                                          </button>
                                        </div>
                                      </div>
                                    )}
                                  </div>
                                );
                              })}
                            </div>
                          )}
                        </div>
                      )}
                    </div>
                  )}

                  {/* TAB 2: TAMBAH STAF BARU */}
                  {staffSubTab === 'add' && (
                    <div className="p-4 rounded-xl bg-white border border-slate-200 space-y-3.5">
                      <div className="flex flex-wrap items-start justify-between gap-2 pb-2.5 border-b border-slate-100">
                        <div>
                          <div className="text-xs font-extrabold text-slate-900">
                            Pendaftaran Staf Baru (Data Resmi Cabang)
                          </div>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            Wajib isi NIK dan Nama Staf. Email Google opsional
                            atau terisi otomatis saat login pertama menggunakan
                            Kode Akses.
                          </div>
                        </div>
                      </div>

                      {staffAddError && (
                        <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-xs flex items-center gap-2">
                          <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
                          <span>{staffAddError}</span>
                        </div>
                      )}

                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                        <div>
                          <label className="block text-[11px] font-bold text-slate-700 mb-1">
                            NIK Staf <span className="text-rose-600">*</span>
                          </label>
                          <input
                            type="text"
                            value={newNik}
                            onChange={(e) => {
                              setNewNik(e.target.value);
                              if (staffAddError) setStaffAddError(null);
                            }}
                            placeholder="Contoh: 00245/2026"
                            className="w-full text-xs px-3 py-2 rounded-lg border border-slate-200 bg-slate-50/70 focus:bg-white outline-none focus:border-teal-800 font-mono"
                          />
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-700 mb-1">
                            Nama Lengkap Staf{' '}
                            <span className="text-rose-600">*</span>
                          </label>
                          <input
                            type="text"
                            value={newName}
                            onChange={(e) => {
                              setNewName(e.target.value);
                              if (staffAddError) setStaffAddError(null);
                            }}
                            placeholder="Nama sesuai data cabang"
                            className="w-full text-xs px-3 py-2 rounded-lg border border-slate-200 bg-slate-50/70 focus:bg-white outline-none focus:border-teal-800"
                          />
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-700 mb-1">
                            Email Google (Opsional)
                          </label>
                          <input
                            type="email"
                            value={newEmail}
                            onChange={(e) => {
                              setNewEmail(e.target.value);
                              if (staffAddError) setStaffAddError(null);
                            }}
                            placeholder="nama@gmail.com"
                            className="w-full text-xs px-3 py-2 rounded-lg border border-slate-200 bg-slate-50/70 focus:bg-white outline-none focus:border-teal-800"
                          />
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-700 mb-1">
                            Jabatan
                          </label>
                          <select
                            value={newPosition}
                            onChange={(e) => {
                              const val = e.target.value;
                              setNewPosition(val);
                              if (
                                isMsaOrFsaPosition(val) ||
                                isTamuPosition(val) ||
                                val === 'MANAJER' ||
                                val === 'ASMEN'
                              ) {
                                setNewAccess('FULL');
                              } else if (val === 'STAF LAPANG') {
                                setNewAccess('SELECTED');
                              }
                            }}
                            className="w-full text-xs px-3 py-2 rounded-lg border border-slate-200 bg-slate-50/70 focus:bg-white outline-none focus:border-teal-800 font-semibold"
                          >
                            <option value="MANAJER">MANAJER</option>
                            <option value="ASMEN">ASMEN</option>
                            <option value="MSA/FSA">MSA/FSA</option>
                            <option value="STAF LAPANG">STAF LAPANG</option>
                            <option value="TAMU">TAMU</option>
                          </select>
                        </div>
                      </div>

                      <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
                        <div className="flex flex-wrap items-center gap-4">
                          <label
                            className={`inline-flex items-center gap-1.5 text-xs font-semibold text-teal-800 select-none ${
                              isMsaOrFsaPosition(newPosition) ||
                              isAsmenPosition(newPosition) ||
                              isTamuPosition(newPosition)
                                ? 'opacity-75 cursor-not-allowed'
                                : 'cursor-pointer'
                            }`}
                          >
                            <input
                              type="checkbox"
                              checked={
                                isMsaOrFsaPosition(newPosition) ||
                                isAsmenPosition(newPosition) ||
                                isTamuPosition(newPosition) ||
                                newAccess === 'FULL'
                              }
                              disabled={
                                isMsaOrFsaPosition(newPosition) ||
                                isAsmenPosition(newPosition) ||
                                isTamuPosition(newPosition)
                              }
                              onChange={(e) => {
                                if (
                                  isMsaOrFsaPosition(newPosition) ||
                                  isAsmenPosition(newPosition) ||
                                  isTamuPosition(newPosition)
                                ) {
                                  return;
                                }
                                setNewAccess(
                                  e.target.checked ? 'FULL' : 'SELECTED'
                                );
                              }}
                              className="w-4 h-4 accent-teal-800 rounded cursor-pointer disabled:cursor-not-allowed"
                            />
                            <span>Akses Semua Fitur</span>
                          </label>
                          <label className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700 cursor-pointer select-none">
                            <input
                              type="checkbox"
                              checked={newRemember}
                              onChange={(e) => setNewRemember(e.target.checked)}
                              className="w-4 h-4 accent-teal-800 rounded cursor-pointer"
                            />
                            <span>Simpan sesi otomatis</span>
                          </label>
                        </div>

                        <button
                          type="button"
                          onClick={() => {
                            if (!newNik.trim()) {
                              setStaffAddError(
                                'NIK wajib diisi untuk pendaftaran staf resmi cabang.'
                              );
                              return;
                            }
                            if (!newName.trim()) {
                              setStaffAddError('Nama staf wajib diisi.');
                              return;
                            }
                            const cleanNewEmail = newEmail.trim().toLowerCase();
                            if (
                              cleanNewEmail &&
                              !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanNewEmail)
                            ) {
                              setStaffAddError(
                                'Format alamat email tidak valid.'
                              );
                              return;
                            }
                            if (
                              cleanNewEmail &&
                              cleanNewEmail ===
                                BOOTSTRAP_ADMIN_EMAIL.toLowerCase()
                            ) {
                              setStaffAddError(
                                `Email ${BOOTSTRAP_ADMIN_EMAIL} hanya untuk akun Manajer Utama cabang.`
                              );
                              return;
                            }
                            setStaffAddError(null);
                            const isGuestPos = isTamuPosition(newPosition);
                            const effectiveAccess: 'FULL' | 'SELECTED' =
                              isMsaOrFsaPosition(newPosition) ||
                              isAsmenPosition(newPosition) ||
                              isGuestPos
                                ? 'FULL'
                                : newAccess;
                            const added = onAddStaff({
                              nik: newNik.trim(),
                              name: newName.trim(),
                              ...(cleanNewEmail
                                ? { email: cleanNewEmail }
                                : {}),
                              position: newPosition,
                              accessMode: effectiveAccess,
                              assignedStaff:
                                effectiveAccess === 'FULL'
                                  ? 'ALL'
                                  : newName.trim(),
                              savedSession: newRemember,
                            });
                            if (added) {
                              setNewNik('');
                              setNewName('');
                              setNewEmail('');
                              setNewPosition('STAF LAPANG');
                              setNewAccess('SELECTED');
                            }
                          }}
                          className="inline-flex items-center gap-1.5 text-xs font-bold py-2 px-4 rounded-lg bg-teal-800 text-white hover:bg-teal-900 transition-colors cursor-pointer"
                        >
                          <UserPlus className="w-3.5 h-3.5" />
                          <span>+ Daftarkan Staf</span>
                        </button>
                      </div>

                      {newNikStatus.exists && (
                        <div
                          className={`p-3 rounded-lg border text-xs flex items-start gap-2 ${
                            newNikStatus.loggedIn
                              ? 'bg-rose-50 border-rose-200 text-rose-900'
                              : 'bg-slate-50 border-slate-300 text-slate-800'
                          }`}
                        >
                          <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                          <div className="space-y-0.5">
                            <div className="font-bold">
                              {newNikStatus.loggedIn
                                ? `NIK ${newNikStatus.nik} (${newNikStatus.name}) sudah terdaftar dan SUDAH LOGIN`
                                : `NIK ${newNikStatus.nik} (${newNikStatus.name}) sudah terdaftar`}
                            </div>
                            <div className="text-[11px] opacity-90">
                              {newNikStatus.loggedIn
                                ? `Login terakhir: ${newNikStatus.lastLogin} · ${newNikStatus.device}. Jika ada kesalahan pendaftaran, hapus entri sebelumnya di tab Daftar Staf.`
                                : 'Status saat ini: belum login. Jika ada kesalahan input, hapus entri lama di tab Daftar Staf terlebih dahulu.'}
                            </div>
                          </div>
                        </div>
                      )}
                    </div>
                  )}

                  {/* TAB 3: PERMINTAAN & SISTEM */}
                  {staffSubTab === 'system' && (
                    <div className="space-y-3">
                      {/* Permintaan Akses Staf Online */}
                      {hasCloudManagerAccess && (
                        <div className="p-4 rounded-xl bg-white border border-slate-200 space-y-3">
                          <div className="flex items-center justify-between gap-2 pb-2 border-b border-slate-100">
                            <div>
                              <div className="text-xs font-extrabold text-slate-900">
                                Permintaan Akses Staf Online
                              </div>
                              <div className="text-[11px] text-slate-500 mt-0.5">
                                Tinjau dan setujui staf cabang yang mengajukan
                                akses melalui halaman Login.
                              </div>
                            </div>
                            <span
                              className={`px-2 py-0.5 rounded-md text-[11px] font-mono font-bold ${
                                pendingCloudRequests.length > 0
                                  ? 'bg-rose-50 text-rose-700 border border-rose-200'
                                  : 'bg-slate-100 text-slate-600'
                              }`}
                            >
                              {pendingCloudRequests.length} Menunggu
                            </span>
                          </div>

                          {pendingCloudRequests.length === 0 ? (
                            <div className="text-xs text-slate-500 py-2">
                              Belum ada permintaan akses staf baru yang menunggu
                              persetujuan.
                            </div>
                          ) : (
                            <div className="space-y-2.5">
                              {pendingCloudRequests.map((req) => {
                                const pos =
                                  reqPositions[req.uid] || 'STAF LAPANG';
                                const isAutoFullReq =
                                  isMsaOrFsaPosition(pos) ||
                                  isAsmenPosition(pos) ||
                                  isTamuPosition(pos);
                                const mode = isAutoFullReq
                                  ? 'FULL'
                                  : reqAccessModes[req.uid] || 'SELECTED';
                                const tgt = mode === 'FULL' ? 'ALL' : req.name;
                                const reqNikInfo = getNikLoginStatus(req.nik);
                                return (
                                  <div
                                    key={req.uid}
                                    className="p-3 rounded-lg bg-slate-50/70 border border-slate-200 space-y-2 text-xs"
                                  >
                                    <div className="flex flex-wrap items-start justify-between gap-2">
                                      <div>
                                        <div className="font-extrabold text-slate-900">
                                          {req.name}{' '}
                                          <span className="font-mono text-slate-500">
                                            · NIK: {req.nik}
                                          </span>
                                        </div>
                                        <div className="text-slate-500">
                                          {req.email}
                                        </div>
                                        {reqNikInfo.exists && (
                                          <div className="mt-1.5 px-2.5 py-1.5 rounded-lg bg-white border border-slate-200 text-[11px] font-semibold text-slate-700 flex items-center gap-1.5">
                                            <AlertCircle className="w-3.5 h-3.5 shrink-0 text-teal-800" />
                                            <span>
                                              NIK {req.nik} sudah terdaftar (
                                              {reqNikInfo.name})
                                              {reqNikInfo.loggedIn
                                                ? ` dan sudah login (${reqNikInfo.lastLogin})`
                                                : ' — belum login'}
                                              .
                                            </span>
                                          </div>
                                        )}
                                      </div>
                                      <label className="inline-flex items-center gap-1.5 text-xs font-semibold text-teal-800 cursor-pointer select-none shrink-0">
                                        <input
                                          type="checkbox"
                                          checked={mode === 'FULL'}
                                          disabled={isAutoFullReq}
                                          onChange={(e) => {
                                            if (isAutoFullReq) return;
                                            setReqAccessModes((p) => ({
                                              ...p,
                                              [req.uid]: e.target.checked
                                                ? 'FULL'
                                                : 'SELECTED',
                                            }));
                                          }}
                                          className="w-4 h-4 accent-teal-800 rounded cursor-pointer disabled:cursor-not-allowed"
                                        />
                                        <span>Akses Semua Fitur</span>
                                      </label>
                                    </div>
                                    <div className="flex flex-wrap items-center justify-between gap-2">
                                      <select
                                        value={pos}
                                        onChange={(e) => {
                                          const nextPos = e.target.value;
                                          setReqPositions((p) => ({
                                            ...p,
                                            [req.uid]: nextPos,
                                          }));
                                          if (
                                            isMsaOrFsaPosition(nextPos) ||
                                            isTamuPosition(nextPos) ||
                                            nextPos === 'MANAJER' ||
                                            nextPos === 'ASMEN'
                                          ) {
                                            setReqAccessModes((p) => ({
                                              ...p,
                                              [req.uid]: 'FULL',
                                            }));
                                          } else if (
                                            nextPos === 'STAF LAPANG'
                                          ) {
                                            setReqAccessModes((p) => ({
                                              ...p,
                                              [req.uid]: 'SELECTED',
                                            }));
                                          }
                                        }}
                                        className="text-xs px-2.5 py-1.5 rounded-lg border border-slate-200 bg-white outline-none focus:border-teal-800"
                                      >
                                        <option value="MANAJER">MANAJER</option>
                                        <option value="ASMEN">ASMEN</option>
                                        <option value="MSA/FSA">MSA/FSA</option>
                                        <option value="STAF LAPANG">
                                          STAF LAPANG
                                        </option>
                                        <option value="TAMU">TAMU</option>
                                      </select>
                                      <div className="flex gap-2">
                                        <button
                                          type="button"
                                          onClick={() =>
                                            onApproveCloudRequest(
                                              req,
                                              pos,
                                              mode,
                                              tgt
                                            )
                                          }
                                          className="px-3 py-1.5 rounded-lg bg-teal-800 hover:bg-teal-900 text-white font-bold cursor-pointer"
                                        >
                                          Setujui Akses
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() =>
                                            onRejectCloudRequest(req.uid)
                                          }
                                          className="px-3 py-1.5 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 font-bold cursor-pointer"
                                        >
                                          Tolak
                                        </button>
                                      </div>
                                    </div>
                                  </div>
                                );
                              })}
                            </div>
                          )}
                        </div>
                      )}

                      {/* Pemulihan Indeks Login (Bahasa Pengguna Ringkas & Profesional) */}
                      {hasPrimaryOwnerAuthority && onRepairLoginIndexes && (
                        <div className="p-4 rounded-xl bg-white border border-slate-200 space-y-2.5">
                          <div className="flex flex-wrap items-center justify-between gap-3">
                            <div className="min-w-0 flex-1">
                              <div className="text-xs font-extrabold text-slate-900">
                                Pemulihan Indeks Login
                              </div>
                              <div className="text-[11px] text-slate-600 mt-0.5 leading-relaxed">
                                Sinkronkan ulang data indeks akun staf, email
                                Google, dan kode akses cabang tanpa menghapus
                                daftar staf yang sudah ada agar proses login
                                tetap lancar.
                              </div>
                            </div>
                            <button
                              type="button"
                              disabled={repairingLoginIndexes}
                              onClick={async () => {
                                if (repairingLoginIndexes) return;
                                setRepairingLoginIndexes(true);
                                setRepairIndexFeedback(null);
                                try {
                                  const res = await onRepairLoginIndexes();
                                  if (res) {
                                    setRepairIndexFeedback({
                                      ok: true,
                                      message: `Pemulihan selesai: ${res.staffLoginIndexCount} akun login, ${res.googleEmailIndexCount} email Google, dan ${res.accessCodeIndexCount} kode akses cabang diperbarui untuk pemilik (${res.ownerEmail}).`,
                                    });
                                  } else {
                                    setRepairIndexFeedback({
                                      ok: false,
                                      message:
                                        'Pastikan akun Google Admin Utama sedang terhubung untuk memulihkan indeks login.',
                                    });
                                  }
                                } catch {
                                  setRepairIndexFeedback({
                                    ok: false,
                                    message:
                                      'Gagal memulihkan indeks login. Periksa koneksi internet Anda lalu coba lagi.',
                                  });
                                } finally {
                                  setRepairingLoginIndexes(false);
                                }
                              }}
                              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-teal-800 hover:bg-teal-900 disabled:opacity-60 text-white text-xs font-bold transition-colors cursor-pointer shrink-0"
                            >
                              <RefreshCw
                                className={`w-3.5 h-3.5 ${
                                  repairingLoginIndexes ? 'animate-spin' : ''
                                }`}
                              />
                              <span>
                                {repairingLoginIndexes
                                  ? 'Memulihkan Indeks...'
                                  : 'Perbaiki Indeks Login'}
                              </span>
                            </button>
                          </div>

                          {repairIndexFeedback && (
                            <div
                              className={`p-2.5 rounded-lg border text-[11px] font-semibold flex items-start gap-2 ${
                                repairIndexFeedback.ok
                                  ? 'bg-teal-50 border-teal-200 text-teal-800'
                                  : 'bg-rose-50 border-rose-200 text-rose-800'
                              }`}
                            >
                              {repairIndexFeedback.ok ? (
                                <Check className="w-3.5 h-3.5 shrink-0 mt-0.5" />
                              ) : (
                                <AlertCircle className="w-3.5 h-3.5 shrink-0 mt-0.5" />
                              )}
                              <span className="leading-relaxed">
                                {repairIndexFeedback.message}
                              </span>
                            </div>
                          )}
                        </div>
                      )}

                      {!hasCloudManagerAccess &&
                        !(hasPrimaryOwnerAuthority && onRepairLoginIndexes) && (
                          <div className="p-5 rounded-xl bg-white border border-slate-200 text-center text-xs text-slate-500">
                            Tidak ada permintaan akses atau pengaturan sistem
                            yang tersedia untuk akun saat ini.
                          </div>
                        )}
                    </div>
                  )}
                </div>
              );
            })()}

          {/* SUB-PANEL: UPLOAD EXCEL / CSV */}
          {isManagerView && section === 'upload' && (() => {
            const populatedAnnualMonths = (annualProgressData?.months || []).filter(
              (m) => m.hasData
            );
            const hasAnyShareableData = Boolean(
              excelData.fileName || annualProgressData?.fileName
            );

            return (
              <div className="space-y-4">
                {/* Pilihan Mode Upload: Progres Berjalan vs Progres Tahunan */}
                <div
                  role="tablist"
                  aria-label="Mode Upload Data Excel"
                  className="grid grid-cols-2 gap-1.5 p-1 rounded-xl bg-slate-100 border border-slate-200"
                >
                  <button
                    type="button"
                    role="tab"
                    aria-selected={uploadMode === 'berjalan'}
                    onClick={() => {
                      setUploadMode('berjalan');
                      setConfirmClearAnnual(false);
                    }}
                    className={`flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-lg text-xs font-extrabold transition-all cursor-pointer ${
                      uploadMode === 'berjalan'
                        ? 'bg-white text-teal-900 shadow-xs border border-slate-200'
                        : 'text-slate-600 hover:text-slate-900 border border-transparent'
                    }`}
                  >
                    <Upload className="w-3.5 h-3.5 shrink-0" />
                    <span className="truncate">Progres Berjalan</span>
                    {excelData.fileName && (
                      <span
                        className="w-2 h-2 rounded-full bg-emerald-500 shrink-0"
                        title="File aktif tersedia"
                      />
                    )}
                  </button>

                  <button
                    type="button"
                    role="tab"
                    aria-selected={uploadMode === 'tahunan'}
                    onClick={() => {
                      setUploadMode('tahunan');
                      setConfirmClearExcel(false);
                    }}
                    className={`flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-lg text-xs font-extrabold transition-all cursor-pointer ${
                      uploadMode === 'tahunan'
                        ? 'bg-white text-teal-900 shadow-xs border border-slate-200'
                        : 'text-slate-600 hover:text-slate-900 border border-transparent'
                    }`}
                  >
                    <Calendar className="w-3.5 h-3.5 shrink-0" />
                    <span className="truncate">Progres Tahunan</span>
                    {populatedAnnualMonths.length > 0 && (
                      <span
                        className={`px-1.5 py-0.5 rounded-md text-[10px] font-mono font-bold tabular-nums shrink-0 ${
                          uploadMode === 'tahunan'
                            ? 'bg-teal-50 text-teal-800 border border-teal-200'
                            : 'bg-slate-200/80 text-slate-700'
                        }`}
                      >
                        {populatedAnnualMonths.length} bln
                      </span>
                    )}
                  </button>
                </div>

                {uploadMode === 'berjalan' ? (
                  <div className="grid grid-cols-1 md:grid-cols-12 gap-4 items-stretch">
                    <div className="md:col-span-5 p-5 sm:p-6 rounded-2xl border-2 border-dashed border-teal-500/70 bg-teal-50/40 flex flex-col items-center justify-center gap-3 text-center min-h-[168px]">
                      <div className="w-11 h-11 rounded-xl bg-teal-800 text-white flex items-center justify-center shrink-0">
                        <Upload className="w-5 h-5" />
                      </div>
                      <label className="inline-block cursor-pointer px-4 sm:px-5 py-2.5 rounded-xl bg-teal-800 hover:bg-teal-900 text-white font-bold text-xs sm:text-sm transition-colors">
                        Pilih File Progres Berjalan
                        <input
                          key={excelInputResetKey}
                          ref={excelFileInputRef}
                          type="file"
                          accept=".xlsx,.xls,.csv"
                          onChange={(e) => {
                            const file = e.target.files?.[0];
                            if (file) onUploadExcelFile(file);
                            e.target.value = '';
                          }}
                          className="hidden"
                        />
                      </label>
                    </div>

                    <div className="md:col-span-7 min-w-0 p-4 rounded-xl bg-slate-50 border border-slate-200 flex flex-col justify-between gap-3 text-xs">
                      <div className="space-y-3 min-w-0">
                        <div className="font-bold text-slate-800">
                          Status Database Progres Berjalan:
                        </div>
                        {excelData.fileName ? (
                          <div className="text-slate-600 space-y-1">
                            <div>
                              File aktif:{' '}
                              <strong className="text-slate-900 break-all">
                                {excelData.fileName}
                              </strong>
                            </div>
                            <div>
                              Waktu unggah: <strong>{excelData.uploadedAt}</strong>
                            </div>
                            {excelData.sharedAtLabel ? (
                              <div className="text-[#0f5c63] font-semibold">
                                Terakhir dibagikan ke semua staf:{' '}
                                <strong>{excelData.sharedAtLabel}</strong>
                              </div>
                            ) : (
                              <div>
                                <span className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-amber-800 font-bold text-[11px]">
                                  Belum dibagikan ke staf
                                </span>
                              </div>
                            )}
                            <div className="leading-relaxed">
                              Rincian: PAR ({excelData.sheets['DETAIL PAR'].length}),
                              Pencairan (
                              {
                                getSheetRowsCaseInsensitive(
                                  excelData.sheets,
                                  'DETAIL PENCAIRAN dan TPK'
                                ).length
                              }
                              ),
                              Monitoring ({excelData.sheets['DETAIL MONITORING'].length}),
                              ADM ({excelData.sheets['ADM'].length}), Bulanan (
                              {excelData.sheets['BULANAN'].length}), Tahunan (
                              {excelData.sheets['TAHUNAN'].length})
                            </div>
                          </div>
                        ) : (
                          <div className="text-slate-500">
                            Belum ada file Progres Berjalan diunggah.
                          </div>
                        )}
                      </div>

                      <div className="space-y-2.5">
                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-1">
                          {onBroadcastResultsToStaff && (
                            <button
                              type="button"
                              disabled={!hasAnyShareableData || isBroadcastingResults}
                              onClick={() => void onBroadcastResultsToStaff()}
                              className="inline-flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-50 text-white font-bold text-xs sm:text-sm transition-colors cursor-pointer whitespace-nowrap"
                            >
                              <Send className="w-4 h-4 shrink-0" />
                              <span>
                                {isBroadcastingResults
                                  ? 'Membagikan...'
                                  : 'Bagikan ke Staf'}
                              </span>
                            </button>
                          )}

                          <button
                            type="button"
                            onClick={() => setConfirmClearExcel(true)}
                            className={`inline-flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl border font-bold text-xs sm:text-sm transition-colors cursor-pointer whitespace-nowrap ${
                              confirmClearExcel
                                ? 'bg-rose-200 border-rose-300 text-rose-800'
                                : 'bg-rose-50 border-rose-200 text-rose-700 hover:bg-rose-100'
                            } ${!onBroadcastResultsToStaff ? 'sm:col-span-2' : ''}`}
                          >
                            <Trash2 className="w-4 h-4 shrink-0" />
                            <span>Hapus Data Lama</span>
                          </button>
                        </div>

                        {broadcastError && (
                          <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 flex items-start gap-2.5 text-rose-900">
                            <AlertCircle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                            <div className="min-w-0 space-y-1">
                              <div className="text-xs font-bold text-rose-800">
                                Gagal Membagikan Hasil
                              </div>
                              <div className="text-[11px] font-mono text-rose-700 break-words select-text leading-relaxed">
                                {broadcastError}
                              </div>
                            </div>
                          </div>
                        )}

                        {confirmClearExcel && (
                          <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 space-y-2">
                            <div className="text-xs font-semibold text-rose-900 leading-relaxed">
                              Hapus data file Excel/CSV Progres Berjalan dan laporan turunan file
                              tersebut (sheet cabang, status checklist ADM/Monitoring,
                              dan log penyelesaian)? Data Progres Tahunan, inputan menu Target, Daftar
                              Staf, email Google, kode akses cabang, dan sesi login
                              aktif tetap aman dan tidak terhapus.
                            </div>
                            <div className="flex flex-wrap items-center gap-2">
                              <button
                                type="button"
                                onClick={() => {
                                  setConfirmClearExcel(false);
                                  if (excelFileInputRef.current) {
                                    excelFileInputRef.current.value = '';
                                  }
                                  setExcelInputResetKey((prev) => prev + 1);
                                  onClearExcelData();
                                }}
                                className="px-3 py-1.5 rounded-lg bg-rose-700 hover:bg-rose-800 text-white font-bold text-xs cursor-pointer"
                              >
                                Ya, Hapus Data Laporan
                              </button>
                              <button
                                type="button"
                                onClick={() => setConfirmClearExcel(false)}
                                className="px-3 py-1.5 rounded-lg bg-white border border-slate-300 text-slate-700 font-bold text-xs cursor-pointer"
                              >
                                Batal
                              </button>
                            </div>
                          </div>
                        )}
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="grid grid-cols-1 md:grid-cols-12 gap-4 items-stretch">
                    <div className="md:col-span-5 p-5 sm:p-6 rounded-2xl border-2 border-dashed border-emerald-600/70 bg-emerald-50/40 flex flex-col items-center justify-center gap-3 text-center min-h-[168px]">
                      <div className="w-11 h-11 rounded-xl bg-[#004d4d] text-white flex items-center justify-center shrink-0">
                        <Calendar className="w-5 h-5" />
                      </div>
                      <label className="inline-block cursor-pointer px-4 sm:px-5 py-2.5 rounded-xl bg-[#004d4d] hover:bg-[#003b3b] text-white font-bold text-xs sm:text-sm transition-colors">
                        Pilih File Progres Tahunan
                        <input
                          key={annualInputResetKey}
                          ref={annualFileInputRef}
                          type="file"
                          accept=".xlsx,.xls"
                          onChange={(e) => {
                            const file = e.target.files?.[0];
                            if (file && onUploadAnnualExcelFile) {
                              onUploadAnnualExcelFile(file);
                            }
                            e.target.value = '';
                          }}
                          className="hidden"
                        />
                      </label>
                    </div>

                    <div className="md:col-span-7 min-w-0 p-4 rounded-xl bg-slate-50 border border-slate-200 flex flex-col justify-between gap-3 text-xs">
                      <div className="space-y-3 min-w-0">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <div className="font-bold text-slate-800">
                            Status Database Progres Tahunan:
                          </div>
                          {annualProgressData?.detectedYear && (
                            <span className="px-2 py-0.5 rounded-md bg-teal-50 border border-teal-200 text-teal-900 font-bold text-[11px] tabular-nums">
                              Tahun {annualProgressData.detectedYear}
                            </span>
                          )}
                        </div>

                        {annualProgressData?.fileName ? (
                          <div className="space-y-3 text-slate-600">
                            <div className="space-y-1">
                              <div>
                                File aktif:{' '}
                                <strong className="text-slate-900 break-all">
                                  {annualProgressData.fileName}
                                </strong>
                              </div>
                              <div>
                                Waktu unggah:{' '}
                                <strong>{annualProgressData.uploadedAt}</strong>
                              </div>
                              {annualProgressData.sharedAtLabel ? (
                                <div className="text-[#0f5c63] font-semibold">
                                  Terakhir dibagikan ke semua staf:{' '}
                                  <strong>{annualProgressData.sharedAtLabel}</strong>
                                </div>
                              ) : (
                                <div>
                                  <span className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-amber-800 font-bold text-[11px]">
                                    Belum dibagikan ke staf
                                  </span>
                                </div>
                              )}
                            </div>

                            {/* Ringkasan Bulan Terdeteksi (JANUARI–DESEMBER) */}
                            <div className="space-y-1.5">
                              <div className="flex items-center justify-between gap-2 text-[11px]">
                                <span className="font-bold text-slate-700">
                                  Bulan Terisi ({populatedAnnualMonths.length}/12)
                                </span>
                                <span className="text-slate-500">
                                  {populatedAnnualMonths.length === 0
                                    ? 'Belum ada angka capaian'
                                    : populatedAnnualMonths.length === 1
                                    ? `Baseline: ${populatedAnnualMonths[0].monthLabel}`
                                    : `${populatedAnnualMonths[0].shortLabel} – ${
                                        populatedAnnualMonths[
                                          populatedAnnualMonths.length - 1
                                        ].shortLabel
                                      }`}
                                </span>
                              </div>
                              <div className="grid grid-cols-4 sm:grid-cols-6 gap-1.5">
                                {annualProgressData.months.map((m) => (
                                  <div
                                    key={m.monthKey}
                                    className={`px-2 py-1.5 rounded-lg border text-center transition-colors ${
                                      m.hasData
                                        ? 'bg-[#0f5c63] border-[#0f5c63] text-white'
                                        : 'bg-white border-slate-200 text-slate-400'
                                    }`}
                                    title={
                                      m.hasData
                                        ? `${m.monthLabel}: ${m.staffCount} staf terdeteksi`
                                        : `${m.monthLabel}: belum terisi (dilewati)`
                                    }
                                  >
                                    <div className="text-[11px] font-bold leading-tight">
                                      {m.shortLabel}
                                    </div>
                                    <div
                                      className={`text-[9px] tabular-nums mt-0.5 ${
                                        m.hasData
                                          ? 'text-teal-100'
                                          : 'text-slate-400'
                                      }`}
                                    >
                                      {m.hasData ? `${m.staffCount} staf` : 'Kosong'}
                                    </div>
                                  </div>
                                ))}
                              </div>
                              {annualProgressData.rekapSheets.length > 0 && (
                                <div className="text-[11px] text-slate-500 pt-0.5">
                                  Sheet rekap terdeteksi:{' '}
                                  <strong className="text-slate-700">
                                    {annualProgressData.rekapSheets
                                      .map((r) => r.sheetName)
                                      .join(', ')}
                                  </strong>
                                </div>
                              )}
                            </div>
                          </div>
                        ) : (
                          <div className="text-slate-500 leading-relaxed">
                            Belum ada file Progres Tahunan diunggah. Unggah file rekap berisi sheet JANUARI–DESEMBER untuk melihat analisa pergerakan bulanan di menu <strong>Progres → Tahunan</strong>.
                          </div>
                        )}
                      </div>

                      <div className="space-y-2.5">
                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-1">
                          {onBroadcastResultsToStaff && (
                            <button
                              type="button"
                              disabled={!hasAnyShareableData || isBroadcastingResults}
                              onClick={() => void onBroadcastResultsToStaff()}
                              className="inline-flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-50 text-white font-bold text-xs sm:text-sm transition-colors cursor-pointer whitespace-nowrap"
                            >
                              <Send className="w-4 h-4 shrink-0" />
                              <span>
                                {isBroadcastingResults
                                  ? 'Membagikan...'
                                  : 'Bagikan ke Staf'}
                              </span>
                            </button>
                          )}

                          {onClearAnnualProgressData && (
                            <button
                              type="button"
                              disabled={!annualProgressData?.fileName}
                              onClick={() => setConfirmClearAnnual(true)}
                              className={`inline-flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl border font-bold text-xs sm:text-sm transition-colors cursor-pointer whitespace-nowrap disabled:opacity-50 ${
                                confirmClearAnnual
                                  ? 'bg-rose-200 border-rose-300 text-rose-800'
                                  : 'bg-rose-50 border-rose-200 text-rose-700 hover:bg-rose-100'
                              } ${!onBroadcastResultsToStaff ? 'sm:col-span-2' : ''}`}
                            >
                              <Trash2 className="w-4 h-4 shrink-0" />
                              <span>Hapus Data Tahunan</span>
                            </button>
                          )}
                        </div>

                        {broadcastError && (
                          <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 flex items-start gap-2.5 text-rose-900">
                            <AlertCircle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                            <div className="min-w-0 space-y-1">
                              <div className="text-xs font-bold text-rose-800">
                                Gagal Membagikan Hasil
                              </div>
                              <div className="text-[11px] font-mono text-rose-700 break-words select-text leading-relaxed">
                                {broadcastError}
                              </div>
                            </div>
                          </div>
                        )}

                        {confirmClearAnnual && onClearAnnualProgressData && (
                          <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 space-y-2">
                            <div className="text-xs font-semibold text-rose-900 leading-relaxed">
                              Hapus data rekap Progres Tahunan (JANUARI–DESEMBER)? Data Progres Berjalan, Target, Daftar Staf, dan pengaturan cabang lainnya tetap aman dan tidak terpengaruh.
                            </div>
                            <div className="flex flex-wrap items-center gap-2">
                              <button
                                type="button"
                                onClick={() => {
                                  setConfirmClearAnnual(false);
                                  if (annualFileInputRef.current) {
                                    annualFileInputRef.current.value = '';
                                  }
                                  setAnnualInputResetKey((prev) => prev + 1);
                                  void onClearAnnualProgressData();
                                }}
                                className="px-3 py-1.5 rounded-lg bg-rose-700 hover:bg-rose-800 text-white font-bold text-xs cursor-pointer"
                              >
                                Ya, Hapus Data Tahunan
                              </button>
                              <button
                                type="button"
                                onClick={() => setConfirmClearAnnual(false)}
                                className="px-3 py-1.5 rounded-lg bg-white border border-slate-300 text-slate-700 font-bold text-xs cursor-pointer"
                              >
                                Batal
                              </button>
                            </div>
                          </div>
                        )}
                      </div>
                    </div>
                  </div>
                )}
              </div>
            );
          })()}

          {/* SUB-PANEL: NOTIFIKASI */}
          {hasFullAccessOrManager && section === 'notif' && (
            <div className="space-y-3.5">
              {/* 2 Tab Navigasi (Segmented Control: Penuh di HP, Ringkas di Desktop) */}
              <div
                role="tablist"
                aria-label="Navigasi Pengaturan Notifikasi"
                className="grid grid-cols-2 sm:inline-grid sm:grid-cols-2 gap-1 p-1 rounded-xl bg-slate-100 border border-slate-200 w-full sm:w-auto"
              >
                <button
                  type="button"
                  role="tab"
                  aria-selected={notifTab === 'riwayat'}
                  onClick={() => setNotifTab('riwayat')}
                  className={`flex items-center justify-center gap-1.5 px-3 sm:px-4 py-2.5 sm:py-2 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                    notifTab === 'riwayat'
                      ? 'bg-white text-teal-800 shadow-xs border border-slate-200'
                      : 'text-slate-600 hover:text-slate-900 border border-transparent'
                  }`}
                >
                  <FileText className="w-3.5 h-3.5 shrink-0" />
                  <span className="truncate">Riwayat Laporan</span>
                  <span
                    className={`px-1.5 py-0.5 rounded-md text-[10px] font-mono font-bold tabular-nums shrink-0 ${
                      notifTab === 'riwayat'
                        ? 'bg-teal-50 text-teal-800 border border-teal-200'
                        : 'bg-slate-200/80 text-slate-700'
                    }`}
                  >
                    {adminNotifications.length}
                  </span>
                </button>

                <button
                  type="button"
                  role="tab"
                  aria-selected={notifTab === 'pengaturan'}
                  onClick={() => setNotifTab('pengaturan')}
                  className={`flex items-center justify-center gap-1.5 px-3 sm:px-4 py-2.5 sm:py-2 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                    notifTab === 'pengaturan'
                      ? 'bg-white text-teal-800 shadow-xs border border-slate-200'
                      : 'text-slate-600 hover:text-slate-900 border border-transparent'
                  }`}
                >
                  <Settings className="w-3.5 h-3.5 shrink-0" />
                  <span className="truncate">Pengaturan</span>
                </button>
              </div>

              {/* TAB 1: RIWAYAT LAPORAN PENYELESAIAN STAF */}
              {notifTab === 'riwayat' && (
                <div className="p-3.5 sm:p-4 rounded-xl bg-white border border-slate-200 space-y-3">
                  <div className="flex items-center justify-between gap-2 pb-2.5 border-b border-slate-100">
                    <div className="flex items-center gap-2 min-w-0">
                      <div className="text-xs sm:text-sm font-extrabold text-slate-900 truncate">
                        Riwayat Laporan Penyelesaian Staf
                      </div>
                      <span className="px-1.5 py-0.5 rounded-md bg-slate-100 text-slate-700 font-mono text-[10px] font-bold tabular-nums shrink-0">
                        {adminNotifications.length}
                      </span>
                    </div>
                    <button
                      type="button"
                      onClick={onClearNotifications}
                      className="text-[11px] sm:text-xs font-bold text-rose-700 hover:text-rose-800 hover:underline cursor-pointer shrink-0"
                    >
                      Bersihkan Log
                    </button>
                  </div>

                  <div className="space-y-2.5 max-h-[60vh] sm:max-h-[460px] overflow-y-auto pr-0.5">
                    {adminNotifications.length === 0 ? (
                      <div className="p-6 rounded-lg bg-slate-50/70 border border-slate-200 text-center text-xs text-slate-500">
                        Belum ada notifikasi penyelesaian dari staf.
                      </div>
                    ) : (
                      adminNotifications.map((n) => (
                        <div
                          key={n.id}
                          className="p-3 sm:p-3.5 rounded-xl bg-white border border-slate-200 text-xs space-y-2 shadow-2xs"
                        >
                          <div className="flex items-center justify-between gap-2">
                            <span className="px-2 py-0.5 rounded-md bg-teal-50 border border-teal-200 text-teal-800 text-[10px] font-bold">
                              {n.category}
                            </span>
                            <span className="text-[11px] font-mono text-slate-500 tabular-nums">
                              {n.time}
                            </span>
                          </div>

                          <div className="flex flex-wrap items-baseline justify-between gap-x-2 gap-y-1">
                            <div className="font-extrabold text-slate-900 text-xs sm:text-[13px]">
                              {n.anggota}{' '}
                              <span className="font-normal text-slate-500">
                                (Center {n.center || '-'})
                              </span>
                            </div>
                            <div className="text-[11px] text-teal-800 font-semibold">
                              Diselesaikan oleh: {n.staffName}{' '}
                              <span className="text-slate-500 font-normal">
                                (Dicentang oleh {n.checkedBy})
                              </span>
                            </div>
                          </div>

                          <div className="text-xs text-slate-700 bg-slate-50/80 px-2.5 py-2 rounded-lg border border-slate-200 leading-relaxed">
                            <strong>Keterangan:</strong>{' '}
                            {n.manualNote || n.systemNote || 'Sudah dikerjakan'}
                          </div>
                        </div>
                      ))
                    )}
                  </div>
                </div>
              )}

              {/* TAB 2: PENGATURAN (PRATINJAU, PEMICU, SUARA & UJI COBA) */}
              {notifTab === 'pengaturan' && (
                <div className="space-y-3.5">
                  {/* Bagian Atas — Kartu Pratinjau Notifikasi & Status Izin Perangkat Terpadu */}
                  <div className="p-3.5 sm:p-4 rounded-xl bg-white border border-slate-200 space-y-2">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="flex items-center gap-2 min-w-0">
                        <div className="w-7 h-7 rounded-lg bg-teal-50 border border-teal-200 text-teal-800 flex items-center justify-center shrink-0">
                          <Bell className="w-3.5 h-3.5" />
                        </div>
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className="text-[11px] font-bold uppercase tracking-wider text-teal-800">
                            Pratinjau Notifikasi
                          </span>
                          <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">
                            {dailyNotifPreview.weekdayLabel}
                          </span>
                        </div>
                      </div>

                      {typeof window !== 'undefined' &&
                        'Notification' in window && (
                          <div className="shrink-0">
                            {browserNotifPermission === 'granted' ||
                            Notification.permission === 'granted' ? (
                              <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 text-[11px] font-bold">
                                <Check className="w-3 h-3 shrink-0" />
                                <span>Notifikasi HP Aktif</span>
                              </span>
                            ) : (
                              <button
                                type="button"
                                onClick={() => {
                                  void Notification.requestPermission().then(
                                    (res) => {
                                      setBrowserNotifPermission(res);
                                      if (res === 'granted') {
                                        onUpdateNotificationSettings({
                                          notifyDueReminder: true,
                                        });
                                        void registerBackgroundReportSync();
                                      }
                                    }
                                  );
                                }}
                                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-teal-800 hover:bg-teal-900 text-white text-[11px] font-bold transition-colors cursor-pointer"
                              >
                                <BellRing className="w-3 h-3 shrink-0" />
                                <span>Izinkan Notifikasi HP</span>
                              </button>
                            )}
                          </div>
                        )}
                    </div>

                    <div className="pt-1 border-t border-slate-100 space-y-0.5">
                      <div className="text-xs sm:text-sm font-extrabold text-slate-900 leading-snug">
                        {dailyNotifPreview.title}
                      </div>
                      <p className="text-xs text-slate-600 leading-relaxed">
                        {dailyNotifPreview.body}
                      </p>
                    </div>
                  </div>

                  {/* Bagian Tengah — Grid 2 Kolom (Pemicu Notifikasi & Pilihan Suara + Tombol Tes) */}
                  <div className="grid grid-cols-1 lg:grid-cols-2 gap-3">
                    {/* Kolom 1 — Pemicu Notifikasi */}
                    <div className="p-3.5 sm:p-4 rounded-xl bg-white border border-slate-200 flex flex-col justify-between gap-3">
                      <div className="space-y-0.5 pb-2 border-b border-slate-100">
                        <div className="text-xs font-extrabold text-slate-900">
                          Pemicu Notifikasi
                        </div>
                        <div className="text-[11px] text-slate-500">
                          Atur jenis pop-up peringatan dan pengingat otomatis.
                        </div>
                      </div>

                      <div className="divide-y divide-slate-100 flex-1 flex flex-col justify-center">
                        {/* Toggle 1: Penyelesaian Staf */}
                        <div className="py-2.5 first:pt-0 flex items-center justify-between gap-3">
                          <div className="min-w-0">
                            <div className="text-xs font-bold text-slate-900">
                              Notifikasi Penyelesaian Staf ke Admin &amp; Manajer
                            </div>
                            <div className="text-[11px] text-slate-500 mt-0.5 leading-snug">
                              Pop-up mengambang, suara &amp; log saat staf
                              mencentang Selesai di ADM/Monitoring.
                            </div>
                          </div>
                          <button
                            type="button"
                            role="switch"
                            aria-checked={
                              notificationSettings.notifyStaffCompletion
                            }
                            aria-label="Notifikasi Penyelesaian Staf ke Admin & Manajer"
                            onClick={() =>
                              onUpdateNotificationSettings({
                                notifyStaffCompletion:
                                  !notificationSettings.notifyStaffCompletion,
                              })
                            }
                            className={`relative inline-flex h-5 w-9 shrink-0 items-center rounded-full transition-colors cursor-pointer ${
                              notificationSettings.notifyStaffCompletion
                                ? 'bg-teal-800'
                                : 'bg-slate-200'
                            }`}
                          >
                            <span
                              className={`inline-block h-3.5 w-3.5 transform rounded-full bg-white shadow-xs transition-transform ${
                                notificationSettings.notifyStaffCompletion
                                  ? 'translate-x-4.5'
                                  : 'translate-x-1'
                              }`}
                            />
                          </button>
                        </div>

                        {/* Toggle 2: Jatuh Tempo PAR & ADM */}
                        <div className="py-2.5 flex items-center justify-between gap-3">
                          <div className="min-w-0">
                            <div className="text-xs font-bold text-slate-900">
                              Pengingat Jatuh Tempo PAR &amp; Berkas ADM
                            </div>
                            <div className="text-[11px] text-slate-500 mt-0.5 leading-snug">
                              Tampilkan pop-up &amp; suara pengingat saat ada
                              berkas ADM atau PAR aktif.
                            </div>
                          </div>
                          <button
                            type="button"
                            role="switch"
                            aria-checked={notificationSettings.notifyDueReminder}
                            aria-label="Pengingat Jatuh Tempo PAR & Berkas ADM"
                            onClick={() =>
                              onUpdateNotificationSettings({
                                notifyDueReminder:
                                  !notificationSettings.notifyDueReminder,
                              })
                            }
                            className={`relative inline-flex h-5 w-9 shrink-0 items-center rounded-full transition-colors cursor-pointer ${
                              notificationSettings.notifyDueReminder
                                ? 'bg-teal-800'
                                : 'bg-slate-200'
                            }`}
                          >
                            <span
                              className={`inline-block h-3.5 w-3.5 transform rounded-full bg-white shadow-xs transition-transform ${
                                notificationSettings.notifyDueReminder
                                  ? 'translate-x-4.5'
                                  : 'translate-x-1'
                              }`}
                            />
                          </button>
                        </div>

                        {/* Toggle 3: Update Versi Aplikasi */}
                        <div className="py-2.5 last:pb-0 flex items-center justify-between gap-3">
                          <div className="min-w-0">
                            <div className="text-xs font-bold text-slate-900">
                              Notifikasi Update Versi Aplikasi
                            </div>
                            <div className="text-[11px] text-slate-500 mt-0.5 leading-snug">
                              Munculkan pop-up di atas bar HP &amp; suara saat
                              update aplikasi tersedia.
                            </div>
                          </div>
                          <button
                            type="button"
                            role="switch"
                            aria-checked={notificationSettings.notifyAppUpdate}
                            aria-label="Notifikasi Update Versi Aplikasi"
                            onClick={() =>
                              onUpdateNotificationSettings({
                                notifyAppUpdate:
                                  !notificationSettings.notifyAppUpdate,
                              })
                            }
                            className={`relative inline-flex h-5 w-9 shrink-0 items-center rounded-full transition-colors cursor-pointer ${
                              notificationSettings.notifyAppUpdate
                                ? 'bg-teal-800'
                                : 'bg-slate-200'
                            }`}
                          >
                            <span
                              className={`inline-block h-3.5 w-3.5 transform rounded-full bg-white shadow-xs transition-transform ${
                                notificationSettings.notifyAppUpdate
                                  ? 'translate-x-4.5'
                                  : 'translate-x-1'
                              }`}
                            />
                          </button>
                        </div>
                      </div>
                    </div>

                    {/* Kolom 2 — Suara & Uji Coba Notifikasi */}
                    <div className="p-3.5 sm:p-4 rounded-xl bg-white border border-slate-200 flex flex-col justify-between gap-3">
                      <div className="space-y-0.5 pb-2 border-b border-slate-100">
                        <div className="text-xs font-extrabold text-slate-900 flex items-center gap-1.5">
                          <Volume2 className="w-3.5 h-3.5 text-teal-800 shrink-0" />
                          <span>Suara &amp; Uji Coba Notifikasi</span>
                        </div>
                        <div className="text-[11px] text-slate-500">
                          Pilihan suara otomatis disinkronkan ke semua HP
                          terinstal.
                        </div>
                      </div>

                      <div className="space-y-1.5">
                        {NOTIFICATION_SOUND_OPTIONS.map((opt) => {
                          const selected =
                            notificationSettings.sound === opt.id;
                          return (
                            <div
                              key={opt.id}
                              className={`px-2.5 py-2 rounded-lg border flex items-center justify-between gap-2 transition-colors ${
                                selected
                                  ? 'bg-teal-50/40 border-teal-800'
                                  : 'bg-white border-slate-200 hover:bg-slate-50/70'
                              }`}
                            >
                              <label className="flex items-center gap-2 cursor-pointer flex-1 min-w-0">
                                <input
                                  type="radio"
                                  name="notif-sound-option"
                                  checked={selected}
                                  onChange={() => {
                                    onUpdateNotificationSettings({
                                      sound: opt.id,
                                    });
                                    void playNotificationSound(opt.id);
                                  }}
                                  className="w-3.5 h-3.5 accent-teal-800 cursor-pointer shrink-0"
                                />
                                <div className="min-w-0">
                                  <div className="text-xs font-bold text-slate-900 truncate">
                                    {opt.label}
                                  </div>
                                  <div className="text-[10px] text-slate-500 truncate">
                                    {opt.description}
                                  </div>
                                </div>
                              </label>

                              <button
                                type="button"
                                onClick={() => {
                                  void playNotificationSound(opt.id);
                                }}
                                className="px-2 py-1 rounded-md bg-white border border-slate-200 hover:border-teal-800 hover:text-teal-800 text-slate-700 text-[11px] font-bold inline-flex items-center gap-1 shrink-0 cursor-pointer transition-colors"
                              >
                                <Volume2 className="w-3 h-3 text-teal-800" />
                                <span>Dengar</span>
                              </button>
                            </div>
                          );
                        })}
                      </div>

                      <div className="pt-2.5 border-t border-slate-100 grid grid-cols-3 gap-1.5">
                        <button
                          type="button"
                          onClick={onTestNotification}
                          className="py-2 px-2 rounded-lg bg-teal-800 hover:bg-teal-900 text-white font-bold text-[11px] inline-flex items-center justify-center gap-1 cursor-pointer transition-colors text-center"
                        >
                          <Volume2 className="w-3 h-3 shrink-0 hidden sm:inline" />
                          <span className="truncate">
                            Tes Notifikasi &amp; Suara
                          </span>
                        </button>
                        <button
                          type="button"
                          onClick={onTestReminderNotification}
                          className="py-2 px-2 rounded-lg bg-white border border-slate-200 hover:bg-slate-50 text-slate-800 font-bold text-[11px] inline-flex items-center justify-center gap-1 cursor-pointer transition-colors text-center"
                        >
                          <BellRing className="w-3 h-3 text-teal-800 shrink-0 hidden sm:inline" />
                          <span className="truncate">Tes Pengingat</span>
                        </button>
                        <button
                          type="button"
                          onClick={onTestUpdateNotification}
                          className="py-2 px-2 rounded-lg bg-white border border-slate-200 hover:bg-slate-50 text-slate-800 font-bold text-[11px] inline-flex items-center justify-center gap-1 cursor-pointer transition-colors text-center"
                        >
                          <RefreshCw className="w-3 h-3 text-teal-800 shrink-0 hidden sm:inline" />
                          <span className="truncate">Tes Update</span>
                        </button>
                      </div>
                    </div>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* SUB-PANEL: EDITOR TABLE MARGIN */}
          {isManagerView && section === 'margin' && (
            <div className="space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="inline-flex rounded-xl bg-slate-100 p-1">
                  {(
                    [
                      { id: 'BIASA', label: 'Tabel Biasa' },
                      { id: 'KHUSUS_SUDAH', label: 'Khusus (Sudah Lewat)' },
                      { id: 'KHUSUS_BELUM', label: 'Khusus (Belum Lewat)' },
                    ] as { id: LoanCategory; label: string }[]
                  ).map((t) => (
                    <button
                      key={t.id}
                      type="button"
                      onClick={() => setMarginTab(t.id)}
                      className={`px-3 py-1.5 rounded-lg text-xs font-bold cursor-pointer ${
                        marginTab === t.id
                          ? 'bg-teal-800 text-white'
                          : 'text-slate-600'
                      }`}
                    >
                      {t.label}
                    </button>
                  ))}
                </div>
                <button
                  type="button"
                  onClick={handleResetDefaultMargins}
                  className="text-xs font-semibold text-rose-600 hover:underline cursor-pointer"
                >
                  Reset Default
                </button>
              </div>

              <p className="text-xs text-slate-500">
                Isi angka persentase (contoh: <strong>24</strong> untuk 24%).
                Kosongkan atau isi <strong>-</strong> jika tenor{' '}
                <strong>TIDAK ADA</strong>.
              </p>

              <TableFullscreenWrapper
                tableId="settings_margin"
                defaultSheet="BULANAN"
                defaultStartCol="A"
                defaultEndCol="G"
                builtinColumns={[
                  { key: 'jenisPinjaman', defaultLabel: 'JENIS PINJAMAN' },
                  ...TENORS.map((t) => ({
                    key: `tenor_${t}`,
                    defaultLabel: `${t} Mgg`,
                  })),
                ]}
                title="Tabel Margin Pinjaman"
                subtitle="Kolom jenis pinjaman & judul terkunci"
                maxHeightClass="max-h-[420px]"
              >
                <table className="w-full min-w-[660px] text-xs sm:text-[13px] text-left border-collapse">
                  <thead className="bg-amber-400 text-slate-900 font-extrabold sticky top-0 z-20">
                    <tr className="text-[11px] sm:text-xs">
                      <th className="py-3 px-3.5 text-center border-b border-amber-500 whitespace-nowrap sticky left-0 z-30 bg-amber-400 border-r border-amber-500/80 sticky-col-shadow">
                        {getCustomHeader('settings_margin', 'jenisPinjaman', 'JENIS PINJAMAN')}
                      </th>
                      {TENORS.map((t) => (
                        <th
                          key={t}
                          className="py-3 px-3 text-center border-b border-amber-500 tabular-nums whitespace-nowrap min-w-[88px]"
                        >
                          {getCustomHeader('settings_margin', `tenor_${t}`, `${t} Mgg`)}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 bg-white">
                    {PRODUCTS.map((prod) => (
                      <tr key={prod}>
                        <td className="py-2.5 px-3.5 text-center font-bold text-slate-900 bg-slate-50 whitespace-nowrap sticky left-0 z-10 border-r border-slate-200 sticky-col-shadow">
                          {prod}
                        </td>
                        {TENORS.map((t) => (
                          <td key={t} className="p-2 text-center">
                            <input
                              type="text"
                              value={draftMargins[prod]?.[t] ?? ''}
                              onChange={(e) =>
                                setDraftMargins((prev) => ({
                                  ...prev,
                                  [prod]: {
                                    ...prev[prod],
                                    [t]: e.target.value,
                                  },
                                }))
                              }
                              placeholder="-"
                              className="w-[74px] text-center py-1.5 px-2 rounded-lg border border-slate-200 focus:border-teal-700 outline-none text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] text-slate-900"
                            />
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </TableFullscreenWrapper>

              <button
                type="button"
                onClick={handleSaveMargins}
                className="w-full py-3 rounded-xl bg-teal-800 hover:bg-teal-900 text-white font-bold text-sm cursor-pointer"
              >
                Simpan Perubahan Tabel Margin
              </button>
            </div>
          )}

          {/* SUB-PANEL: LOGOUT & GANTI AKUN */}
          {hasFullAccessOrManager &&
            section === 'account' &&
            (() => {
              const activeReg = registeredAccounts.find(
                (acc) => normalizeNik(acc.nik) === normalizeNik(profile.nik)
              );
              const activeEmail = activeReg?.email || cloudUserEmail;
              const nameParts = String(profile.name || '')
                .trim()
                .split(/\s+/)
                .filter(Boolean);
              const avatarInitials =
                nameParts.length >= 2
                  ? `${nameParts[0][0]}${nameParts[1][0]}`.toUpperCase()
                  : (nameParts[0]?.slice(0, 2) || 'AK').toUpperCase();

              const normalizedAccountSearch = accountSearchQuery
                .trim()
                .toLowerCase();

              const simStaffList = staffList
                .filter(
                  (st) =>
                    st.name &&
                    !st.isOwner &&
                    normalizeNik(st.nik) !== normalizeNik(ownerConfig.nik) &&
                    st.name.trim().toUpperCase() !== 'ADMIN CABANG'
                )
                .map((st) => {
                  const originalIdx = staffList.indexOf(st);
                  const accLabel =
                    st.accessMode === 'FULL'
                      ? 'Akses Semua Fitur'
                      : 'Akses Standar';
                  const isActive =
                    (Boolean(st.nik) &&
                      normalizeNik(profile.nik) === normalizeNik(st.nik)) ||
                    profile.name.trim().toUpperCase() ===
                      st.name.trim().toUpperCase();
                  return {
                    key: `${st.nik}_${st.name}_${originalIdx}`,
                    name: st.name,
                    nik: st.nik || '-',
                    subtitle: `${st.position || 'STAF'} · ${accLabel} · Login: ${
                      st.lastLogin || '-'
                    }`,
                    isActive,
                    isOwnerItem: false,
                    onClick: () => onLoginAsStaff(originalIdx),
                  };
                });

              const ownerAndAdminItems = hasPrimaryOwnerAuthority
                ? [
                    {
                      key: `owner_${ownerConfig.nik}`,
                      name: ownerConfig.name.toUpperCase(),
                      nik: ownerConfig.nik,
                      subtitle: 'Pemilik · Manager Cabang · Akses Full',
                      isActive:
                        normalizeNik(profile.nik) ===
                          normalizeNik(ownerConfig.nik) &&
                        String(profile.role || '')
                          .toLowerCase()
                          .includes('manager'),
                      isOwnerItem: true,
                      onClick: () =>
                        onSwitchAccountRole(
                          ownerConfig.name.toUpperCase(),
                          `${ownerConfig.nik} · Manager Cabang`,
                          'Manager Cabang',
                          ownerConfig.nik,
                          'FULL',
                          'ALL',
                          profile.saveSession !== false
                        ),
                    },
                    {
                      key: 'admin_ADM-001',
                      name: 'ADMIN CABANG',
                      nik: 'ADM-001',
                      subtitle: 'Admin Cabang · Akses Full',
                      isActive: normalizeNik(profile.nik) === 'ADM-001',
                      isOwnerItem: false,
                      onClick: () =>
                        onSwitchAccountRole(
                          'ADMIN CABANG',
                          'ADM-001 Admin Cabang',
                          'Admin Cabang',
                          'ADM-001',
                          'FULL',
                          'ADMIN CABANG',
                          profile.saveSession !== false
                        ),
                    },
                  ]
                : [];

              const allSimulationRoles = [
                ...ownerAndAdminItems,
                ...simStaffList,
              ].filter((item) => {
                if (!normalizedAccountSearch) return true;
                return (
                  item.name.toLowerCase().includes(normalizedAccountSearch) ||
                  item.nik.toLowerCase().includes(normalizedAccountSearch) ||
                  item.subtitle.toLowerCase().includes(normalizedAccountSearch)
                );
              });

              return (
                <div className="space-y-3.5">
                  {/* Kartu Profil Akun Aktif & Sesi Login Terpadu */}
                  <div className="p-4 rounded-xl bg-white border border-slate-200 space-y-3.5">
                    <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-3">
                      <div className="flex items-start gap-3 min-w-0">
                        <div className="w-11 h-11 rounded-full bg-teal-800 text-white font-extrabold text-sm flex items-center justify-center shrink-0">
                          {avatarInitials}
                        </div>

                        <div className="min-w-0 space-y-1">
                          <div className="text-[11px] font-bold uppercase tracking-wider text-teal-800">
                            Akun Aktif Saat Ini
                          </div>
                          <div className="text-sm sm:text-base font-extrabold text-slate-900 leading-snug break-words">
                            {profile.name}{' '}
                            <span className="text-xs font-mono font-semibold text-slate-500">
                              • {profile.nik || '-'}
                            </span>
                          </div>
                          <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-600">
                            <span className="font-semibold text-slate-700">
                              {profile.role}
                            </span>
                            <span className="px-2 py-0.5 rounded-md bg-teal-50 border border-teal-200 text-teal-800 font-mono text-[11px] font-bold">
                              v{APP_VERSION}
                            </span>
                          </div>
                          {activeEmail && (
                            <div className="text-[11px] text-teal-800 font-semibold pt-0.5 flex items-center gap-1.5 break-all">
                              <Mail className="w-3.5 h-3.5 shrink-0" />
                              <span>
                                Notifikasi Update Aktif: {activeEmail}
                              </span>
                            </div>
                          )}
                        </div>
                      </div>

                      <div className="flex flex-wrap items-center gap-2 shrink-0 sm:justify-end">
                        <button
                          type="button"
                          onClick={onCheckAppUpdate}
                          className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-white border border-slate-200 hover:border-teal-800 hover:bg-teal-50/40 text-teal-800 text-xs font-bold transition-colors cursor-pointer"
                        >
                          <RefreshCw className="w-3.5 h-3.5" />
                          <span>Cek Update</span>
                        </button>
                        <button
                          type="button"
                          onClick={onLogout}
                          className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-rose-700 hover:bg-rose-800 text-white text-xs font-bold transition-colors cursor-pointer"
                        >
                          <LogOut className="w-3.5 h-3.5" />
                          <span>Logout</span>
                        </button>
                      </div>
                    </div>

                    {/* Opsi Simpan Sesi Login Otomatis Terpadu */}
                    <div className="pt-3 border-t border-slate-100 flex items-center justify-between gap-3">
                      <div className="min-w-0">
                        <div className="text-xs font-bold text-slate-900">
                          Simpan Sesi Login Otomatis
                        </div>
                        <div className="text-[11px] text-slate-500 mt-0.5">
                          Tetap masuk tanpa perlu login berulang saat membuka
                          aplikasi
                        </div>
                      </div>
                      <button
                        type="button"
                        role="switch"
                        aria-checked={profile.saveSession !== false}
                        aria-label="Simpan Sesi Login Otomatis"
                        onClick={() =>
                          onToggleSaveSession(!(profile.saveSession !== false))
                        }
                        className={`relative inline-flex h-5 w-9 shrink-0 items-center rounded-full transition-colors cursor-pointer ${
                          profile.saveSession !== false
                            ? 'bg-teal-800'
                            : 'bg-slate-200'
                        }`}
                      >
                        <span
                          className={`inline-block h-3.5 w-3.5 transform rounded-full bg-white shadow-xs transition-transform ${
                            profile.saveSession !== false
                              ? 'translate-x-4.5'
                              : 'translate-x-1'
                          }`}
                        />
                      </button>
                    </div>
                  </div>

                  {/* Daftar Pratinjau Cepat Peran Lokal / Mode Simulasi */}
                  {isManagerView && (
                    <div className="p-3.5 sm:p-4 rounded-xl bg-white border border-slate-200 space-y-3">
                      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 pb-2 border-b border-slate-100">
                        <div>
                          <div className="text-xs font-extrabold text-slate-900">
                            Pratinjau Cepat Peran Lokal / Mode Simulasi
                          </div>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            Beralih peran secara cepat untuk meninjau tampilan
                            beranda dan hak akses staf.
                          </div>
                        </div>
                        <div className="relative sm:w-64">
                          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                          <input
                            type="text"
                            value={accountSearchQuery}
                            onChange={(e) =>
                              setAccountSearchQuery(e.target.value)
                            }
                            placeholder="Cari nama, NIK, atau jabatan..."
                            className="w-full text-xs pl-8 pr-7 py-1.5 rounded-lg border border-slate-200 bg-slate-50/70 focus:bg-white outline-none focus:border-teal-800"
                          />
                          {accountSearchQuery && (
                            <button
                              type="button"
                              onClick={() => setAccountSearchQuery('')}
                              className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                              aria-label="Hapus pencarian peran"
                            >
                              <X className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                      </div>

                      {allSimulationRoles.length === 0 ? (
                        <div className="p-5 rounded-lg bg-slate-50/70 border border-slate-200 text-center text-xs text-slate-500">
                          Tidak ada akun staf yang cocok dengan pencarian Anda.
                        </div>
                      ) : (
                        <div className="grid grid-cols-1 md:grid-cols-2 gap-2 max-h-[300px] overflow-y-auto pr-0.5">
                          {allSimulationRoles.map((item) => (
                            <div
                              key={item.key}
                              className={`p-3 rounded-xl border flex items-center justify-between gap-2.5 transition-colors ${
                                item.isActive
                                  ? 'border-teal-300 bg-teal-50/25'
                                  : 'border-slate-200 bg-white hover:border-slate-300'
                              }`}
                            >
                              <div className="min-w-0 space-y-1">
                                <div className="flex flex-wrap items-center gap-1.5">
                                  <span className="font-extrabold text-xs sm:text-sm text-slate-900 truncate">
                                    {item.name}
                                  </span>
                                  <span className="text-[11px] font-mono text-slate-500">
                                    • {item.nik}
                                  </span>
                                  {item.isActive && (
                                    <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800 text-[10px] font-bold">
                                      Sedang Aktif
                                    </span>
                                  )}
                                </div>
                                <div className="text-[11px] text-slate-500 leading-snug">
                                  {item.subtitle}
                                </div>
                              </div>

                              <button
                                type="button"
                                onClick={item.onClick}
                                className="px-3 py-1.5 rounded-lg bg-teal-800 hover:bg-teal-900 text-white text-[11px] font-bold transition-colors cursor-pointer shrink-0"
                              >
                                Masuk
                              </button>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  )}
                </div>
              );
            })()}
        </div>

        {/* Dialog Konfirmasi Logout Staf */}
        {confirmStaffLogoutOpen &&
          createPortal(
            <div
              className="fixed inset-0 z-50 flex items-center justify-center p-3"
              role="alertdialog"
              aria-modal="true"
              aria-labelledby="staff-logout-confirm-title"
            >
              <div className="w-full max-w-md max-h-[85vh] overflow-y-auto overflow-x-hidden bg-white border border-slate-200 shadow-2xl rounded-2xl p-5 space-y-4 animate-view">
                <div className="flex items-start gap-3">
                  <div className="w-10 h-10 rounded-xl bg-rose-50 text-rose-700 flex items-center justify-center shrink-0">
                    <LogOut className="w-5 h-5" />
                  </div>
                  <div className="space-y-1">
                    <h3
                      id="staff-logout-confirm-title"
                      className="text-base font-extrabold text-slate-900"
                    >
                      Konfirmasi Logout
                    </h3>
                    <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                      Apakah Anda yakin ingin keluar dari akun?
                    </p>
                  </div>
                </div>
                <div className="flex items-center justify-end gap-2 pt-1">
                  <button
                    type="button"
                    onClick={() => setConfirmStaffLogoutOpen(false)}
                    className="px-4 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-bold cursor-pointer"
                  >
                    Batal
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setConfirmStaffLogoutOpen(false);
                      onLogout();
                    }}
                    className="px-4 py-2 rounded-xl bg-rose-700 hover:bg-rose-800 text-white text-xs font-bold inline-flex items-center gap-1.5 cursor-pointer"
                  >
                    <LogOut className="w-3.5 h-3.5" />
                    <span>Ya, Keluar</span>
                  </button>
                </div>
              </div>
            </div>,
            document.body
          )}
      </div>
    </div>,
    document.body
  );
}

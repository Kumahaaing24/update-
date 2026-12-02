import { useEffect, useState } from 'react';
import {
  AlertCircle,
  ArrowLeft,
  BarChart3,
  Bell,
  BellRing,
  ChevronRight,
  Check,
  CloudUpload,
  Copy,
  FileText,
  KeyRound,
  LogOut,
  Mail,
  RefreshCw,
  Send,
  Settings,
  Trash2,
  Upload,
  UserCheck,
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
  AdminNotification,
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
  isMsaOrFsaPosition,
  isMsaOrFsaProfile,
} from '../utils/excelParser';
import { OfflineReadinessBadge, PWAInstallButton } from './PWAInstallButton';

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
  staffList: StaffMember[];
  marginTables: MarginTables;
  adminNotifications: AdminNotification[];
  cloudUserEmail: string | null;
  cloudAccessStatus: 'GUEST' | 'ADMIN' | 'APPROVED' | 'PENDING' | 'REJECTED';
  isPrimaryOwner?: boolean;
  canManageCloudBranch?: boolean;
  cloudMembers: CloudApprovedMemberDoc[];
  cloudRequests: CloudAccessRequestDoc[];
  registeredAccounts: RegisteredAccount[];
  branchAccessCode: string;
  onUpdateAccessCode: (nextCode: string, isReset?: boolean) => Promise<boolean> | boolean;
  onUpdateOwner: (next: { nik: string; name: string; email?: string }) => boolean;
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
  onBroadcastResultsToStaff?: () => void | Promise<void>;
  isBroadcastingResults?: boolean;
  onClearExcelData: () => void;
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
  staffList,
  marginTables,
  adminNotifications,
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
  onBroadcastResultsToStaff,
  isBroadcastingResults = false,
  onClearExcelData,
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
  const [editMotivation, setEditMotivation] = useState(profile.motivation);

  const [newNik, setNewNik] = useState('');
  const [newName, setNewName] = useState('');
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
  const [staffAddError, setStaffAddError] = useState<string | null>(null);
  const [editingOwner, setEditingOwner] = useState(false);
  const [draftOwnerNik, setDraftOwnerNik] = useState(ownerConfig.nik);
  const [draftOwnerName, setDraftOwnerName] = useState(ownerConfig.name);
  const [draftOwnerEmail, setDraftOwnerEmail] = useState(
    ownerConfig.email || ''
  );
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
  const [repairIndexFeedback, setRepairIndexFeedback] = useState<{
    ok: boolean;
    message: string;
  } | null>(null);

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

  useEffect(() => {
    setConfirmDeleteCloudUid(null);
    setConfirmDeleteLocalIdx(null);
    setConfirmResetStaff(false);
    setConfirmStaffLogoutOpen(false);
    setRepairIndexFeedback(null);
    setBrowserNotifPermission(readBrowserNotificationPermission());
    setStaffAddError(null);
    setAccessCodeError(null);
    setEditingOwner(false);
    setTransferPickNik('');
    setDraftOwnerNik(ownerConfig.nik);
    setDraftOwnerName(ownerConfig.name);
    setDraftOwnerEmail(ownerConfig.email || '');
    setDraftAccessCode(branchAccessCode);
    if (section === 'texthome') {
      setEditMotivation(profile.motivation);
    } else if (
      section === 'notif' &&
      (cloudAccessStatus === 'ADMIN' ||
        normalizeNik(profile.nik) === normalizeNik(ownerConfig.nik) ||
        String(profile.role || '').toUpperCase().includes('MANAGER') ||
        String(profile.role || '').toUpperCase().includes('MANAJER') ||
        String(profile.role || '').toUpperCase().includes('ADMIN') ||
        String(profile.position || '').toUpperCase().includes('MANAGER') ||
        String(profile.position || '').toUpperCase().includes('MANAJER') ||
        String(profile.position || '').toUpperCase().includes('ADMIN') ||
        profile.accessMode === 'FULL')
    ) {
      onMarkAllNotifRead();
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
    profile,
    marginTables,
    ownerConfig,
    branchAccessCode,
    onMarkAllNotifRead,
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

  if (!open) return null;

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
    texthome: 'Text Home',
    staff: 'Daftar Staf & Kode Akses',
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
      } else {
        onUpdateNotificationSettings({ notifyDueReminder: false });
      }
    } catch {
      setBrowserNotifPermission(readBrowserNotificationPermission());
    } finally {
      setRequestingNotifPerm(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-40 bg-slate-900/50 backdrop-blur-xs flex items-end sm:items-center justify-center p-0 sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-label={
        section === 'menu' && !hasFullAccessOrManager
          ? 'Pengaturan Staf'
          : sectionTitles[section]
      }
    >
      <div className="bg-white w-full max-w-2xl rounded-t-3xl sm:rounded-2xl border border-slate-200 shadow-2xl overflow-hidden max-h-[90vh] flex flex-col animate-view relative">
        {/* Header */}
        <div className="px-5 py-4 flex items-center justify-between bg-[#0f5c63] text-white">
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
        <div className="p-4 sm:p-5 overflow-y-auto flex-1 space-y-3 bg-white">
          {section === 'menu' && (
            <div className="space-y-2.5">
              {/* 1. Text home (Khusus Manajer) */}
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
                    <div className="min-w-0">
                      <div className="font-bold text-white text-sm">
                        Text home
                      </div>
                      <div className="text-xs text-cyan-100/85">
                        Ubah teks di bawah kalimat Selamat datang
                      </div>
                    </div>
                  </div>
                  <ChevronRight className="w-5 h-5 text-[#5eead4] shrink-0" />
                </button>
              )}

              {/* 3. Daftar staf & Kode Akses (Khusus Manajer) */}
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
                    <div className="min-w-0">
                      <div className="font-bold text-white text-sm">
                        Daftar staf &amp; Kode Akses{' '}
                        {hasCloudManagerAccess && pendingCloudRequests.length > 0 && (
                          <span className="ml-1 text-amber-300 font-mono">
                            ({pendingCloudRequests.length} permintaan)
                          </span>
                        )}
                      </div>
                      <div className="text-xs text-cyan-100/85">
                        Atur Kode Akses login, tambah/hapus staf resmi &amp; cek
                        status login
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
                    <div className="min-w-0">
                      <div className="font-bold text-white text-sm">
                        Upload data excel / CSV
                      </div>
                      <div className="text-xs text-cyan-100/85">
                        Unggah Excel/CSV &amp; bagikan hasil real-time ke semua staf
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
                    <div className="min-w-0">
                      <div className="font-bold text-white text-sm">
                        Notifikasi{' '}
                        {unreadCount > 0 && (
                          <span className="ml-1 text-amber-300 font-mono">
                            ({unreadCount} baru)
                          </span>
                        )}
                      </div>
                      <div className="text-xs text-cyan-100/85">
                        Pengaturan pengingat &amp; tes notifikasi real-time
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
                    <div className="min-w-0">
                      <div className="font-bold text-white text-sm">
                        Table margin
                      </div>
                      <div className="text-xs text-cyan-100/85">
                        Ubah persentase margin Pinjaman Biasa &amp; Khusus
                      </div>
                    </div>
                  </div>
                  <ChevronRight className="w-5 h-5 text-[#5eead4] shrink-0" />
                </button>
              )}

              {/* 6. Logout / Ganti Akun (Khusus Manajer Cabang / Akses Full) */}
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
                    <div className="min-w-0">
                      <div className="font-bold text-[#c53030] text-sm">
                        Logout / Ganti Akun
                      </div>
                      <div className="text-xs text-[#a16161]">
                        {cloudUserEmail
                          ? `Terhubung: ${cloudUserEmail} · Logout atau ganti akun`
                          : 'Logout ke halaman login atau ganti akun aktif'}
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
                  </div>
                </div>
              )}

              {/* Bagikan & Instal PWA di HP Staf */}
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
            (section === 'texthome' ||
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
          {isManagerView && section === 'staff' && (
            <div className="space-y-4">
              {/* Pengaturan Kode Akses Login Aplikasi (Khusus Manajer Cabang) */}
              {isManagerView && (
                <div className="p-4 rounded-xl bg-amber-50/60 border border-amber-200 space-y-3">
                  <div className="flex flex-wrap items-start justify-between gap-2">
                    <div className="flex items-start gap-2.5">
                      <div className="w-9 h-9 rounded-lg bg-[#0f5c63] text-white flex items-center justify-center shrink-0">
                        <KeyRound className="w-4 h-4" />
                      </div>
                      <div>
                        <div className="text-xs font-extrabold text-slate-900">
                          Pengaturan Kode Akses Masuk Aplikasi
                        </div>
                        <div className="text-[11px] text-slate-600 mt-0.5">
                          Bagikan kode ini kepada staf resmi cabang untuk masuk
                          di halaman Login.
                        </div>
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <span className="px-2.5 py-1 rounded-lg bg-white border border-amber-300 font-mono text-xs font-extrabold text-[#0f5c63] tracking-wider">
                        {branchAccessCode}
                      </span>
                      <button
                        type="button"
                        onClick={async () => {
                          try {
                            await navigator.clipboard.writeText(branchAccessCode);
                            setCopiedAccessCode(true);
                            setTimeout(() => setCopiedAccessCode(false), 2000);
                          } catch {
                            // ignore clipboard error
                          }
                        }}
                        className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 text-[11px] font-bold cursor-pointer"
                        title="Salin Kode Akses"
                      >
                        {copiedAccessCode ? (
                          <>
                            <Check className="w-3 h-3 text-[#0f5c63]" />
                            <span>Tersalin</span>
                          </>
                        ) : (
                          <>
                            <Copy className="w-3 h-3" />
                            <span>Salin</span>
                          </>
                        )}
                      </button>
                    </div>
                  </div>

                  {accessCodeError && (
                    <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-xs flex items-center gap-2">
                      <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
                      <span>{accessCodeError}</span>
                    </div>
                  )}

                  <div className="flex flex-col sm:flex-row gap-2">
                    <input
                      type="text"
                      value={draftAccessCode}
                      onChange={(e) => {
                        setDraftAccessCode(e.target.value.toUpperCase());
                        if (accessCodeError) setAccessCodeError(null);
                      }}
                      placeholder="Contoh: KMD2026"
                      maxLength={32}
                      className="flex-1 text-xs font-mono font-bold tracking-wider uppercase px-3 py-2.5 rounded-xl border border-slate-300 bg-white outline-none focus:border-[#0f5c63]"
                    />
                    <div className="flex items-center gap-2">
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
                        className="px-3.5 py-2.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-60 text-white text-xs font-bold transition-colors cursor-pointer"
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
                            const ok = await onUpdateAccessCode(resetCode, true);
                            if (ok) {
                              setDraftAccessCode(resetCode);
                              setAccessCodeError(null);
                            }
                          } finally {
                            setSavingAccessCode(false);
                          }
                        }}
                        className="inline-flex items-center gap-1 px-3 py-2.5 rounded-xl bg-white border border-amber-300 hover:bg-amber-100/70 disabled:opacity-60 text-amber-900 text-xs font-bold transition-colors cursor-pointer"
                        title="Buat Kode Akses baru secara otomatis"
                      >
                        <RefreshCw className="w-3.5 h-3.5" />
                        <span>Reset Kode</span>
                      </button>
                    </div>
                  </div>
                </div>
              )}

              {/* Pemilik Aplikasi & Manajer Cabang */}
              <div className="p-4 rounded-xl bg-[#eaf6f7] border border-teal-200 space-y-3">
                <div className="flex flex-wrap items-start justify-between gap-2">
                  <div>
                    <div className="text-xs font-extrabold text-[#0f5c63]">
                      Pemilik Aplikasi &amp; Manajer Cabang
                    </div>
                    <div className="text-sm font-extrabold text-slate-900 mt-1">
                      {ownerConfig.name}{' '}
                      <span className="text-xs font-mono font-semibold text-teal-800">
                        · NIK: {ownerConfig.nik}
                      </span>
                    </div>
                    {(ownerConfig.email || (hasPrimaryOwnerAuthority ? cloudUserEmail : '')) && (
                      <div className="text-[11px] text-teal-900 mt-0.5 inline-flex items-center gap-1">
                        <Mail className="w-3 h-3 text-[#0f5c63]" />
                        <span>
                          {ownerConfig.email ||
                            (hasPrimaryOwnerAuthority
                              ? cloudUserEmail
                              : BOOTSTRAP_ADMIN_EMAIL)}
                        </span>
                      </div>
                    )}
                    {!hasPrimaryOwnerAuthority && (
                      <div className="text-[11px] text-teal-800 mt-1">
                        Hak kepemilikan utama terkunci khusus untuk akun Google Manajer ({BOOTSTRAP_ADMIN_EMAIL}).
                      </div>
                    )}
                  </div>
                  {hasPrimaryOwnerAuthority ? (
                    <button
                      type="button"
                      onClick={() => {
                        setDraftOwnerNik(ownerConfig.nik);
                        setDraftOwnerName(ownerConfig.name);
                        setDraftOwnerEmail(
                          ownerConfig.email || cloudUserEmail || ''
                        );
                        setTransferPickNik('');
                        setEditingOwner((prev) => !prev);
                      }}
                      className="px-3 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] text-white text-xs font-bold transition-colors cursor-pointer shrink-0"
                    >
                      {editingOwner ? 'Tutup Form' : 'Ganti / Pindah Pemilik'}
                    </button>
                  ) : (
                    <span className="px-2.5 py-1 rounded-lg bg-white border border-teal-300 text-[#0f5c63] text-[11px] font-bold shrink-0">
                      Pemilik Utama Terkunci
                    </span>
                  )}
                </div>

                {hasPrimaryOwnerAuthority && editingOwner && (
                  <div className="p-3 rounded-xl bg-white border border-teal-200 space-y-2.5 text-xs">
                    <div>
                      <label className="block text-[11px] font-bold text-slate-700 mb-1">
                        Pindahkan ke Staf Terdaftar (Opsional)
                      </label>
                      <select
                        value={transferPickNik}
                        onChange={(e) => {
                          const pickedNik = e.target.value;
                          setTransferPickNik(pickedNik);
                          const found = staffList.find(
                            (st) =>
                              normalizeNik(st.nik) === normalizeNik(pickedNik)
                          );
                          if (found) {
                            setDraftOwnerNik(found.nik);
                            setDraftOwnerName(found.name);
                            if (found.email) {
                              setDraftOwnerEmail(found.email);
                            }
                          }
                        }}
                        className="w-full text-xs px-3 py-2 rounded-lg border border-slate-300 bg-slate-50 outline-none focus:border-[#0f5c63]"
                      >
                        <option value="">
                          -- Pilih staf untuk memindahkan kepemilikan atau isi manual di bawah --
                        </option>
                        {staffList
                          .filter(
                            (st) =>
                              Boolean(st.nik) &&
                              normalizeNik(st.nik) !==
                                normalizeNik(ownerConfig.nik)
                          )
                          .map((st, idx) => (
                            <option key={`${st.nik}_${idx}`} value={st.nik}>
                              {st.name} (NIK: {st.nik} · {st.position})
                            </option>
                          ))}
                      </select>
                    </div>

                    <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                      <div>
                        <label className="block text-[11px] font-bold text-slate-700 mb-1">
                          NIK Pemilik
                        </label>
                        <input
                          type="text"
                          value={draftOwnerNik}
                          onChange={(e) => setDraftOwnerNik(e.target.value)}
                          placeholder="Contoh: 002446/2016"
                          className="w-full text-xs font-mono px-3 py-2 rounded-lg border border-slate-300 bg-white outline-none focus:border-[#0f5c63]"
                        />
                      </div>
                      <div>
                        <label className="block text-[11px] font-bold text-slate-700 mb-1">
                          Nama Lengkap Pemilik
                        </label>
                        <input
                          type="text"
                          value={draftOwnerName}
                          onChange={(e) => setDraftOwnerName(e.target.value)}
                          placeholder="Contoh: Indra Ramadhan"
                          className="w-full text-xs px-3 py-2 rounded-lg border border-slate-300 bg-white outline-none focus:border-[#0f5c63]"
                        />
                      </div>
                      <div>
                        <label className="block text-[11px] font-bold text-slate-700 mb-1">
                          Email Pemilik (Validasi Login)
                        </label>
                        <input
                          type="email"
                          value={draftOwnerEmail}
                          onChange={(e) => setDraftOwnerEmail(e.target.value)}
                          placeholder="email@gmail.com"
                          className="w-full text-xs px-3 py-2 rounded-lg border border-slate-300 bg-white outline-none focus:border-[#0f5c63]"
                        />
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center justify-end gap-2 pt-1">
                      <button
                        type="button"
                        onClick={() => {
                          setEditingOwner(false);
                          setTransferPickNik('');
                        }}
                        className="px-3 py-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold cursor-pointer"
                      >
                        Batal
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          const ok = onUpdateOwner({
                            nik: draftOwnerNik,
                            name: draftOwnerName,
                            email: draftOwnerEmail,
                          });
                          if (ok) {
                            setEditingOwner(false);
                            setTransferPickNik('');
                          }
                        }}
                        className="px-3.5 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] text-white font-bold cursor-pointer"
                      >
                        Simpan / Pindahkan Pemilik
                      </button>
                    </div>
                  </div>
                )}
              </div>

              {/* Perbaiki Indeks Login (Khusus Pemilik Utama / Manajer Cabang) */}
              {hasPrimaryOwnerAuthority && onRepairLoginIndexes && (
                <div className="p-4 rounded-xl bg-white border border-teal-200 space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div className="min-w-0 flex-1">
                      <div className="text-xs font-extrabold text-slate-900">
                        Pemulihan Indeks Login Normal
                      </div>
                      <div className="text-[11px] text-slate-600 mt-0.5 leading-relaxed">
                        Bangun ulang{' '}
                        <span className="font-mono">accessCodeIndex</span>,{' '}
                        <span className="font-mono">staffLoginIndex</span>, dan{' '}
                        <span className="font-mono">googleEmailIndex</span> dari{' '}
                        <span className="font-mono">branchConfig</span>,{' '}
                        <span className="font-mono">branchAccess</span>, dan{' '}
                        <span className="font-mono">staffDirectory</span> tanpa
                        menghapus data yang ada, serta samakan email pemilik.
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
                              message: `Berhasil: ${res.staffLoginIndexCount} staffLoginIndex, ${res.googleEmailIndexCount} googleEmailIndex, dan ${res.accessCodeIndexCount} accessCodeIndex diperbarui. Email pemilik seragam: ${res.ownerEmail}.`,
                            });
                          } else {
                            setRepairIndexFeedback({
                              ok: false,
                              message:
                                'Pastikan akun Google Admin Utama sedang terhubung untuk memperbaiki indeks login.',
                            });
                          }
                        } catch {
                          setRepairIndexFeedback({
                            ok: false,
                            message:
                              'Gagal membangun ulang indeks login. Periksa koneksi internet Anda lalu coba lagi.',
                          });
                        } finally {
                          setRepairingLoginIndexes(false);
                        }
                      }}
                      className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-60 text-white text-xs font-bold transition-colors cursor-pointer shrink-0"
                    >
                      <RefreshCw
                        className={`w-3.5 h-3.5 ${
                          repairingLoginIndexes ? 'animate-spin' : ''
                        }`}
                      />
                      <span>
                        {repairingLoginIndexes
                          ? 'Memperbaiki Indeks...'
                          : 'Perbaiki Indeks Login'}
                      </span>
                    </button>
                  </div>

                  {repairIndexFeedback && (
                    <div
                      className={`p-2.5 rounded-lg border text-[11px] font-semibold flex items-start gap-2 ${
                        repairIndexFeedback.ok
                          ? 'bg-teal-50 border-teal-200 text-[#0f5c63]'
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

              {/* Permintaan Akses Staf Online (Real-Time) */}
              {hasCloudManagerAccess && (
                <div className="p-4 rounded-xl bg-amber-50/70 border border-amber-200 space-y-3">
                  <div className="text-xs font-extrabold text-amber-950">
                    Permintaan Akses Staf Online ({pendingCloudRequests.length})
                  </div>
                  {pendingCloudRequests.length === 0 ? (
                    <div className="text-xs text-amber-800">
                      Belum ada permintaan akses staf baru yang menunggu
                      persetujuan.
                    </div>
                  ) : (
                    <div className="space-y-2.5">
                      {pendingCloudRequests.map((req) => {
                        const pos = reqPositions[req.uid] || 'STAF LAPANG';
                        const isMsaFsaReq = isMsaOrFsaPosition(pos);
                        const mode = isMsaFsaReq
                          ? 'FULL'
                          : reqAccessModes[req.uid] || 'SELECTED';
                        const tgt = mode === 'FULL' ? 'ALL' : req.name;
                        const reqNikInfo = getNikLoginStatus(req.nik);
                        return (
                          <div
                            key={req.uid}
                            className="p-3 rounded-xl bg-white border border-amber-200 space-y-2 text-xs"
                          >
                            <div className="flex flex-wrap items-start justify-between gap-2">
                              <div>
                                <div className="font-extrabold text-slate-900">
                                  {req.name}{' '}
                                  <span className="font-mono text-slate-500">
                                    · NIK: {req.nik}
                                  </span>
                                </div>
                                <div className="text-slate-500">{req.email}</div>
                                {reqNikInfo.exists && (
                                  <div className="mt-1.5 px-2.5 py-1.5 rounded-lg bg-amber-50 border border-amber-200 text-[11px] font-semibold text-amber-900 flex items-center gap-1.5">
                                    <AlertCircle className="w-3.5 h-3.5 shrink-0 text-amber-700" />
                                    <span>
                                      NIK {req.nik} sudah terdaftar ({reqNikInfo.name})
                                      {reqNikInfo.loggedIn
                                        ? ` dan sudah login (${reqNikInfo.lastLogin})`
                                        : ' — belum login'}
                                      .
                                    </span>
                                  </div>
                                )}
                              </div>
                              <label className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#0f5c63] cursor-pointer select-none shrink-0">
                                <input
                                  type="checkbox"
                                  checked={mode === 'FULL'}
                                  disabled={isMsaFsaReq}
                                  onChange={(e) => {
                                    if (isMsaFsaReq) return;
                                    setReqAccessModes((p) => ({
                                      ...p,
                                      [req.uid]: e.target.checked
                                        ? 'FULL'
                                        : 'SELECTED',
                                    }));
                                  }}
                                  className="w-4 h-4 accent-[#0f5c63] rounded cursor-pointer disabled:cursor-not-allowed"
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
                                    nextPos === 'MANAJER' ||
                                    nextPos === 'ASMEN'
                                  ) {
                                    setReqAccessModes((p) => ({
                                      ...p,
                                      [req.uid]: 'FULL',
                                    }));
                                  } else if (nextPos === 'STAF LAPANG') {
                                    setReqAccessModes((p) => ({
                                      ...p,
                                      [req.uid]: 'SELECTED',
                                    }));
                                  }
                                }}
                                className="text-xs px-2.5 py-1.5 rounded-lg border border-slate-200 bg-slate-50"
                              >
                                <option value="MANAJER">MANAJER</option>
                                <option value="ASMEN">ASMEN</option>
                                <option value="MSA/FSA">MSA/FSA</option>
                                <option value="STAF LAPANG">STAF LAPANG</option>
                              </select>
                              <div className="flex gap-2">
                                <button
                                  type="button"
                                  onClick={() =>
                                    onApproveCloudRequest(req, pos, mode, tgt)
                                  }
                                  className="px-3 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] text-white font-bold cursor-pointer"
                                >
                                  Setujui Akses
                                </button>
                                <button
                                  type="button"
                                  onClick={() => onRejectCloudRequest(req.uid)}
                                  className="px-3 py-1.5 rounded-lg bg-rose-100 hover:bg-rose-200 text-rose-800 font-bold cursor-pointer"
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

              {/* Staf Terdaftar Online (Firestore) */}
              {hasCloudManagerAccess && cloudMembers.length > 0 && (
                <div className="p-4 rounded-xl bg-teal-50/40 border border-teal-200 space-y-2.5">
                  <div className="text-xs font-extrabold text-teal-950">
                    Staf Terhubung Online ({cloudMembers.length})
                  </div>
                  <div className="space-y-2 max-h-64 overflow-y-auto">
                    {cloudMembers.map((m) => {
                      const cloudHasLoggedIn = isRealLoginTimestamp(m.lastLogin);
                      const isConfirmingDelete = confirmDeleteCloudUid === m.uid;
                      const isOwnerCloudRow =
                        m.email?.trim().toLowerCase() ===
                          BOOTSTRAP_ADMIN_EMAIL.toLowerCase() ||
                        (Boolean(m.nik) &&
                          normalizeNik(m.nik) === normalizeNik(ownerConfig.nik));
                      const isMsaFsaMember = isMsaOrFsaPosition(m.position);
                      const hasStandardPos =
                        m.position === 'MANAJER' ||
                        m.position === 'ASMEN' ||
                        m.position === 'MSA/FSA' ||
                        m.position === 'STAF LAPANG';
                      return (
                        <div
                          key={m.uid}
                          className="p-3 rounded-xl bg-white border border-slate-200 text-xs space-y-2"
                        >
                          <div className="flex flex-wrap items-start justify-between gap-2">
                            <div className="min-w-0">
                              <div className="font-bold text-slate-900">
                                {m.name}{' '}
                                <span className="font-mono text-slate-500">
                                  ({m.nik})
                                </span>
                              </div>
                              <div className="text-slate-500 flex flex-wrap items-center gap-1.5 mt-0.5">
                                <span>{m.email} ·</span>
                                {isOwnerCloudRow ? (
                                  <span className="font-semibold text-[#0f5c63]">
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
                                        nextPos === 'MANAJER';
                                      onUpdateCloudMember(m, {
                                        position: nextPos,
                                        ...(forceFull
                                          ? {
                                              accessMode: 'FULL',
                                              assignedStaff: 'ALL',
                                            }
                                          : {}),
                                      });
                                    }}
                                    className="text-[11px] font-bold px-2 py-0.5 rounded-md border border-slate-200 bg-slate-50 text-slate-800 outline-none focus:border-[#0f5c63]"
                                  >
                                    {!hasStandardPos && m.position && (
                                      <option value={m.position}>
                                        {m.position}
                                      </option>
                                    )}
                                    <option value="MANAJER">MANAJER</option>
                                    <option value="ASMEN">ASMEN</option>
                                    <option value="MSA/FSA">MSA/FSA</option>
                                    <option value="STAF LAPANG">
                                      STAF LAPANG
                                    </option>
                                  </select>
                                )}
                              </div>
                              <div className="mt-1">
                                {cloudHasLoggedIn ? (
                                  <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-teal-50 text-teal-800 border border-teal-200 text-[11px] font-semibold">
                                    <UserCheck className="w-3 h-3 shrink-0" />
                                    <span>
                                      NIK {m.nik} Sudah Login · {m.lastLogin} (
                                      {m.device || 'Perangkat'})
                                    </span>
                                  </span>
                                ) : (
                                  <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-amber-50 text-amber-800 border border-amber-200 text-[11px] font-semibold">
                                    <span>
                                      Terdaftar · Belum Login (
                                      {m.lastLogin || 'Baru Disetujui'})
                                    </span>
                                  </span>
                                )}
                              </div>
                            </div>
                            {isOwnerCloudRow ? (
                              <span className="px-2.5 py-1 rounded-lg bg-teal-50 border border-teal-200 text-[#0f5c63] text-[11px] font-bold shrink-0">
                                Pemilik Utama · Terkunci
                              </span>
                            ) : (
                              <div className="flex flex-col items-end gap-1.5 shrink-0">
                                <div className="flex items-center gap-1.5">
                                  <button
                                    type="button"
                                    onClick={() =>
                                      onUpdateCloudMember(m, { active: !m.active })
                                    }
                                    className={`px-2.5 py-1 rounded-lg font-bold cursor-pointer ${
                                      m.active
                                        ? 'bg-teal-100 text-teal-800'
                                        : 'bg-rose-100 text-rose-700'
                                    }`}
                                  >
                                    {m.active ? 'Aktif' : 'Nonaktif'}
                                  </button>
                                  {!isConfirmingDelete && (
                                    <button
                                      type="button"
                                      onClick={() => setConfirmDeleteCloudUid(m.uid)}
                                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 font-bold transition-colors cursor-pointer"
                                      title="Hapus staf terdaftar"
                                    >
                                      <Trash2 className="w-3.5 h-3.5" />
                                      <span>Hapus</span>
                                    </button>
                                  )}
                                </div>
                                <label
                                  className={`inline-flex items-center gap-1.5 text-[11px] font-semibold text-[#0f5c63] select-none ${
                                    isMsaFsaMember
                                      ? 'opacity-80 cursor-not-allowed'
                                      : 'cursor-pointer'
                                  }`}
                                >
                                  <input
                                    type="checkbox"
                                    checked={isMsaFsaMember || m.accessMode === 'FULL'}
                                    disabled={isMsaFsaMember}
                                    onChange={(e) => {
                                      if (isMsaFsaMember) return;
                                      const isFull = e.target.checked;
                                      onUpdateCloudMember(m, {
                                        accessMode: isFull ? 'FULL' : 'SELECTED',
                                        assignedStaff: isFull ? 'ALL' : m.name,
                                      });
                                    }}
                                    className="w-3.5 h-3.5 accent-[#0f5c63] rounded cursor-pointer disabled:cursor-not-allowed"
                                  />
                                  <span>Akses Semua Fitur</span>
                                </label>
                              </div>
                            )}
                          </div>

                          {!isOwnerCloudRow && isConfirmingDelete && (
                            <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 flex flex-wrap items-center justify-between gap-2">
                              <span className="text-[11px] font-semibold text-rose-900">
                                Hapus akses staf <strong>{m.name}</strong> (NIK:{' '}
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
                                  onClick={() => setConfirmDeleteCloudUid(null)}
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
                </div>
              )}

              {/* Pendaftaran Staf Resmi Cabang */}
              <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <div className="text-xs font-extrabold text-slate-800">
                      Pendaftaran Staf Baru (Data Resmi Cabang)
                    </div>
                    <div className="text-[11px] text-slate-500 mt-0.5">
                      Wajib isi NIK dan Nama Staf. Email dibiarkan kosong hingga
                      staf login pertama kali menggunakan Kode Akses.
                    </div>
                  </div>
                  <div className="flex flex-wrap items-center gap-3">
                    <label
                      className={`inline-flex items-center gap-1.5 text-xs font-semibold text-[#0f5c63] select-none ${
                        isMsaOrFsaPosition(newPosition)
                          ? 'opacity-80 cursor-not-allowed'
                          : 'cursor-pointer'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={
                          isMsaOrFsaPosition(newPosition) || newAccess === 'FULL'
                        }
                        disabled={isMsaOrFsaPosition(newPosition)}
                        onChange={(e) => {
                          if (isMsaOrFsaPosition(newPosition)) return;
                          setNewAccess(e.target.checked ? 'FULL' : 'SELECTED');
                        }}
                        className="w-4 h-4 accent-[#0f5c63] rounded cursor-pointer disabled:cursor-not-allowed"
                      />
                      <span>Akses Semua Fitur</span>
                    </label>
                    <label className="inline-flex items-center gap-1.5 text-xs font-semibold text-teal-800 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={newRemember}
                        onChange={(e) => setNewRemember(e.target.checked)}
                        className="w-4 h-4 accent-teal-800 rounded cursor-pointer"
                      />
                      <span>Simpan sesi otomatis</span>
                    </label>
                  </div>
                </div>

                {staffAddError && (
                  <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-800 text-xs flex items-center gap-2">
                    <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
                    <span>{staffAddError}</span>
                  </div>
                )}

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  <input
                    type="text"
                    value={newNik}
                    onChange={(e) => {
                      setNewNik(e.target.value);
                      if (staffAddError) setStaffAddError(null);
                    }}
                    placeholder="NIK Wajib Diisi (contoh: 00245/2026)..."
                    className="text-xs px-3 py-2.5 rounded-xl border border-slate-300 bg-white outline-none focus:border-teal-700 font-mono"
                  />
                  <input
                    type="text"
                    value={newName}
                    onChange={(e) => {
                      setNewName(e.target.value);
                      if (staffAddError) setStaffAddError(null);
                    }}
                    placeholder="Nama staf wajib diisi..."
                    className="text-xs px-3 py-2.5 rounded-xl border border-slate-300 bg-white outline-none focus:border-teal-700"
                  />
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  <select
                    value={newPosition}
                    onChange={(e) => {
                      const val = e.target.value;
                      setNewPosition(val);
                      if (
                        isMsaOrFsaPosition(val) ||
                        val === 'MANAJER' ||
                        val === 'ASMEN'
                      ) {
                        setNewAccess('FULL');
                      } else if (val === 'STAF LAPANG') {
                        setNewAccess('SELECTED');
                      }
                    }}
                    className="text-xs px-3 py-2.5 rounded-xl border border-slate-300 outline-none bg-white focus:border-teal-700"
                  >
                    <option value="MANAJER">JABATAN: MANAJER</option>
                    <option value="ASMEN">JABATAN: ASMEN</option>
                    <option value="MSA/FSA">JABATAN: MSA/FSA</option>
                    <option value="STAF LAPANG">JABATAN: STAF LAPANG</option>
                  </select>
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
                      setStaffAddError(null);
                      const effectiveAccess: 'FULL' | 'SELECTED' =
                        isMsaOrFsaPosition(newPosition) ? 'FULL' : newAccess;
                      const added = onAddStaff({
                        nik: newNik.trim(),
                        name: newName.trim(),
                        position: newPosition,
                        accessMode: effectiveAccess,
                        assignedStaff:
                          effectiveAccess === 'FULL' ? 'ALL' : newName.trim(),
                        savedSession: newRemember,
                      });
                      if (added) {
                        setNewNik('');
                        setNewName('');
                        setNewPosition('STAF LAPANG');
                        setNewAccess('SELECTED');
                      }
                    }}
                    className="text-xs font-bold py-2.5 px-3 rounded-xl bg-teal-800 text-white hover:bg-teal-900 transition-colors cursor-pointer"
                  >
                    + Daftarkan Staf
                  </button>
                </div>

                {newNikStatus.exists && (
                  <div
                    className={`p-3 rounded-xl border text-xs flex items-start gap-2 ${
                      newNikStatus.loggedIn
                        ? 'bg-rose-50 border-rose-200 text-rose-900'
                        : 'bg-amber-50 border-amber-200 text-amber-900'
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
                          ? `Login terakhir: ${newNikStatus.lastLogin} · ${newNikStatus.device}. Jika ada kesalahan pendaftaran, hapus entri sebelumnya dengan modul Hapus di bawah.`
                          : 'Status saat ini: belum login. Jika ada kesalahan input, hapus entri lama dengan modul Hapus di bawah terlebih dahulu.'}
                      </div>
                    </div>
                  </div>
                )}
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                <div className="text-xs font-extrabold text-slate-800">
                  Daftar Staf Terdaftar ({staffList.length})
                </div>
                {staffList.some(
                  (st) =>
                    !st.isOwner &&
                    normalizeNik(st.nik) !== normalizeNik(ownerConfig.nik)
                ) &&
                  !confirmResetStaff && (
                    <button
                      type="button"
                      onClick={() => setConfirmResetStaff(true)}
                      className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 text-xs font-bold transition-colors cursor-pointer"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      <span>Reset Daftar Staf</span>
                    </button>
                  )}
              </div>

              {confirmResetStaff && (
                <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                  <span className="font-semibold text-rose-900">
                    Kosongkan seluruh staf non-pemilik &amp; akun staf terdaftar
                    (Pemilik tetap tersimpan)?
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

              <div className="space-y-2.5 max-h-80 overflow-y-auto">
                {staffList.map((st, idx) => {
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
                  const staffEmail = matchedReg?.email || st.email || matchedCloud?.email;
                  const cloudLoggedIn = matchedCloud
                    ? isRealLoginTimestamp(matchedCloud.lastLogin)
                    : false;
                  const localLoggedIn = isRealLoginTimestamp(st.lastLogin);
                  const isLoggedIn = cloudLoggedIn || localLoggedIn;
                  const displayLogin = cloudLoggedIn
                    ? matchedCloud!.lastLogin
                    : st.lastLogin || '-';
                  const displayDevice = cloudLoggedIn
                    ? matchedCloud!.device || st.device || '-'
                    : st.device || '-';
                  const isConfirmingLocalDelete = confirmDeleteLocalIdx === idx;
                  const isOwnerRow =
                    Boolean(st.isOwner) ||
                    (Boolean(st.nik) &&
                      normalizeNik(st.nik) === normalizeNik(ownerConfig.nik)) ||
                    (staffEmail || '').trim().toLowerCase() ===
                      BOOTSTRAP_ADMIN_EMAIL.toLowerCase();
                  const isMsaFsaStaff = isMsaOrFsaPosition(st.position);
                  const hasStandardPosOption =
                    st.position === 'MANAJER' ||
                    st.position === 'ASMEN' ||
                    st.position === 'MSA/FSA' ||
                    st.position === 'STAF LAPANG';

                  return (
                    <div
                      key={`${st.nik}_${st.name}_${idx}`}
                      className={`p-3.5 rounded-xl border space-y-2.5 text-xs ${
                        isOwnerRow
                          ? 'border-teal-300 bg-teal-50/30'
                          : 'border-slate-200 bg-white'
                      }`}
                    >
                      <div className="flex flex-wrap items-start justify-between gap-2">
                        <div>
                          <div className="font-extrabold text-slate-900 text-sm flex flex-wrap items-center gap-1.5">
                            <span>{st.name}</span>
                            <span className="text-xs font-mono font-medium text-slate-500">
                              · NIK: {st.nik || '-'}
                            </span>
                            {isOwnerRow && (
                              <span className="text-[11px] font-bold px-2 py-0.5 rounded-md bg-[#0f5c63] text-white">
                                Pemilik · Manajer
                              </span>
                            )}
                          </div>
                          <div className="text-xs text-slate-600 mt-1 flex flex-wrap items-center gap-1.5">
                            <span>Jabatan:</span>
                            {isOwnerRow ? (
                              <strong>MANAGER CABANG</strong>
                            ) : (
                              <select
                                aria-label={`Edit jabatan ${st.name}`}
                                value={st.position || 'STAF LAPANG'}
                                onChange={(e) => {
                                  if (onUpdateStaffPosition) {
                                    onUpdateStaffPosition(idx, e.target.value);
                                  }
                                }}
                                className="text-xs font-bold px-2 py-0.5 rounded-lg border border-slate-300 bg-slate-50 text-slate-900 outline-none focus:border-[#0f5c63]"
                              >
                                {!hasStandardPosOption && st.position && (
                                  <option value={st.position}>
                                    {st.position}
                                  </option>
                                )}
                                <option value="MANAJER">MANAJER</option>
                                <option value="ASMEN">ASMEN</option>
                                <option value="MSA/FSA">MSA/FSA</option>
                                <option value="STAF LAPANG">STAF LAPANG</option>
                              </select>
                            )}
                            <span>·</span>
                            <span
                              className={
                                isOwnerRow ||
                                isMsaFsaStaff ||
                                st.accessMode === 'FULL'
                                  ? 'text-teal-700 font-semibold'
                                  : 'text-slate-500 font-medium'
                              }
                            >
                              {isOwnerRow ||
                              isMsaFsaStaff ||
                              st.accessMode === 'FULL'
                                ? 'Akses Semua Fitur'
                                : 'Akses Standar'}
                            </span>
                          </div>
                          {staffEmail ? (
                            <div className="text-[11px] text-slate-600 mt-0.5 inline-flex items-center gap-1">
                              <Mail className="w-3 h-3 text-[#0f5c63]" />
                              <span>{staffEmail}</span>
                            </div>
                          ) : (
                            !isOwnerRow && (
                              <div className="text-[11px] text-amber-700 mt-0.5 inline-flex items-center gap-1">
                                <Mail className="w-3 h-3 text-amber-600" />
                                <span>
                                  Email: Belum diisi (menunggu staf login)
                                </span>
                              </div>
                            )
                          )}
                          <div className="mt-1.5">
                            {isLoggedIn ? (
                              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-teal-50 text-teal-800 border border-teal-200 text-[11px] font-semibold">
                                <UserCheck className="w-3 h-3 shrink-0" />
                                <span>
                                  NIK {st.nik || '-'} Sudah Login · {displayLogin}
                                </span>
                              </span>
                            ) : (
                              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-amber-50 text-amber-800 border border-amber-200 text-[11px] font-semibold">
                                <span>Terdaftar · Belum Login</span>
                              </span>
                            )}
                          </div>
                        </div>

                        <div className="flex flex-col items-end gap-2 shrink-0">
                          {(!isOwnerRow || hasPrimaryOwnerAuthority) && (
                            <button
                              type="button"
                              onClick={() => onLoginAsStaff(idx)}
                              className="px-3 py-1.5 rounded-lg bg-teal-800 hover:bg-teal-900 text-white font-bold text-xs transition-colors cursor-pointer"
                            >
                              Pratinjau Lokal
                            </button>
                          )}
                          <label
                            className={`inline-flex items-center gap-1.5 text-xs font-semibold text-[#0f5c63] select-none ${
                              isOwnerRow || isMsaFsaStaff
                                ? 'opacity-80 cursor-not-allowed'
                                : 'cursor-pointer'
                            }`}
                          >
                            <input
                              type="checkbox"
                              checked={
                                isOwnerRow ||
                                isMsaFsaStaff ||
                                st.accessMode === 'FULL'
                              }
                              disabled={isOwnerRow || isMsaFsaStaff}
                              onChange={(e) => {
                                if (isOwnerRow || isMsaFsaStaff) return;
                                const isFull = e.target.checked;
                                onUpdateStaffAccess(
                                  idx,
                                  isFull ? 'FULL' : 'SELECTED',
                                  isFull ? 'ALL' : st.name
                                );
                              }}
                              className="w-4 h-4 accent-[#0f5c63] rounded cursor-pointer disabled:cursor-not-allowed"
                            />
                            <span>Akses Semua Fitur</span>
                          </label>
                        </div>
                      </div>

                      <div className="text-[11px] text-slate-500 flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
                        <span>
                          Login terakhir:{' '}
                          <strong className="text-slate-700">
                            {displayLogin}
                          </strong>{' '}
                          · Device:{' '}
                          <strong className="text-slate-700">
                            {displayDevice}
                          </strong>
                        </span>
                        {(!isOwnerRow || hasPrimaryOwnerAuthority) && (
                          <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
                            <input
                              type="checkbox"
                              checked={st.savedSession !== false}
                              onChange={(e) =>
                                onToggleStaffSession(idx, e.target.checked)
                              }
                              className="w-3.5 h-3.5 accent-teal-800 rounded cursor-pointer"
                            />
                            <span>Simpan sesi</span>
                          </label>
                        )}
                      </div>

                      <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                        <div className="flex flex-wrap items-center gap-2">
                          {(!isOwnerRow || hasPrimaryOwnerAuthority) && (
                            <button
                              type="button"
                              onClick={() => onResetStaffDevice(idx)}
                              className="px-2.5 py-1.5 rounded-lg bg-slate-100 text-slate-700 font-bold hover:bg-slate-200 transition-colors cursor-pointer"
                            >
                              Reset Device
                            </button>
                          )}
                          {!isOwnerRow && (
                            <button
                              type="button"
                              onClick={() => onResetStaffEmail(idx)}
                              className="px-2.5 py-1.5 rounded-lg bg-amber-50 text-amber-800 border border-amber-200 font-bold hover:bg-amber-100 transition-colors cursor-pointer"
                            >
                              Reset Email
                            </button>
                          )}
                        </div>
                        {isOwnerRow ? (
                          <span className="text-[11px] font-semibold text-[#0f5c63]">
                            {hasPrimaryOwnerAuthority
                              ? 'Pemilik Aktif (Ganti/Pindah di atas)'
                              : 'Pemilik Utama Terkunci'}
                          </span>
                        ) : (
                          !isConfirmingLocalDelete && (
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteLocalIdx(idx)}
                              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-rose-50 text-rose-700 font-bold hover:bg-rose-100 transition-colors cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                              <span>Hapus</span>
                            </button>
                          )
                        )}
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
                              onClick={() => setConfirmDeleteLocalIdx(null)}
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
            </div>
          )}

          {/* SUB-PANEL: UPLOAD EXCEL / CSV */}
          {isManagerView && section === 'upload' && (
            <div className="space-y-4">
              <div className="p-6 rounded-2xl border-2 border-dashed border-teal-500/70 bg-teal-50/40 text-center space-y-3">
                <div className="w-12 h-12 rounded-xl bg-teal-800 text-white mx-auto flex items-center justify-center">
                  <Upload className="w-6 h-6" />
                </div>
                <div>
                  <div className="font-extrabold text-slate-900 text-sm">
                    Unggah File FORMAT LAPORAN.xlsx / CSV
                  </div>
                  <p className="text-xs text-slate-500 mt-1">
                    Mendukung multi-sheet otomatis:{' '}
                    <strong>
                      DETAIL PAR, DETAIL MONITORING, DETAIL PENCAIRAN DAN TPK,
                      ADM, BULANAN, TAHUNAN, LAIN-LAIN
                    </strong>
                    .
                    {isCloudAdmin &&
                      ' Data akan otomatis disinkronkan ke Firebase dan dibagikan ke semua HP staf.'}
                  </p>
                </div>
                <label className="inline-block cursor-pointer px-5 py-2.5 rounded-xl bg-teal-800 hover:bg-teal-900 text-white font-bold text-xs sm:text-sm transition-colors">
                  Pilih File Excel / CSV
                  <input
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

              <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-2.5 text-xs">
                <div className="font-bold text-slate-800">
                  Status Database Laporan Saat Ini:
                </div>
                {excelData.fileName ? (
                  <div className="text-slate-600 space-y-0.5">
                    <div>
                      File aktif: <strong>{excelData.fileName}</strong>
                    </div>
                    <div>
                      Waktu unggah: <strong>{excelData.uploadedAt}</strong>
                    </div>
                    {excelData.sharedAtLabel && (
                      <div className="text-[#0f5c63] font-semibold">
                        Terakhir dibagikan ke semua staf:{' '}
                        <strong>{excelData.sharedAtLabel}</strong>
                      </div>
                    )}
                    <div>
                      Rincian: PAR ({excelData.sheets['DETAIL PAR'].length}),
                      Pencairan (
                      {excelData.sheets['DETAIL PENCAIRAN DAN TPK'].length}),
                      Monitoring ({excelData.sheets['DETAIL MONITORING'].length}),
                      ADM ({excelData.sheets['ADM'].length}), Bulanan (
                      {excelData.sheets['BULANAN'].length}), Tahunan (
                      {excelData.sheets['TAHUNAN'].length})
                    </div>
                  </div>
                ) : (
                  <div className="text-slate-500">Belum ada file diunggah.</div>
                )}

                {onBroadcastResultsToStaff && (
                  <div className="pt-1">
                    <button
                      type="button"
                      disabled={!excelData.fileName || isBroadcastingResults}
                      onClick={() => void onBroadcastResultsToStaff()}
                      className="w-full inline-flex items-center justify-center gap-2 px-4 py-3 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-50 text-white font-extrabold text-xs sm:text-sm transition-colors cursor-pointer"
                    >
                      <Send className="w-4 h-4" />
                      <span>
                        {isBroadcastingResults
                          ? 'Mengirim Hasil ke Semua Staf...'
                          : 'Kirim / Bagikan Hasil ke Semua Staf'}
                      </span>
                    </button>
                  </div>
                )}

                <div className="pt-1 flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={onClearExcelData}
                    className="px-3.5 py-2 rounded-xl bg-rose-100 text-rose-700 font-bold hover:bg-rose-200 transition-colors cursor-pointer"
                  >
                    Hapus Data Lama
                  </button>
                </div>
              </div>
            </div>
          )}

          {/* SUB-PANEL: NOTIFIKASI */}
          {hasFullAccessOrManager && section === 'notif' && (
            <div className="space-y-4">
              <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3">
                <label className="flex items-center justify-between gap-3 cursor-pointer">
                  <div>
                    <div className="text-xs sm:text-sm font-bold text-slate-800">
                      Notifikasi Penyelesaian Staf ke Admin &amp; Manajer
                    </div>
                    <div className="text-xs text-slate-500">
                      Munculkan pop-up mengambang, suara &amp; log saat staf
                      mencentang Selesai di ADM/Monitoring
                    </div>
                  </div>
                  <input
                    type="checkbox"
                    checked={notificationSettings.notifyStaffCompletion}
                    onChange={(e) =>
                      onUpdateNotificationSettings({
                        notifyStaffCompletion: e.target.checked,
                      })
                    }
                    className="w-4 h-4 accent-teal-800 cursor-pointer shrink-0"
                  />
                </label>

                <label className="flex items-center justify-between gap-3 cursor-pointer pt-2 border-t border-slate-200">
                  <div>
                    <div className="text-xs sm:text-sm font-bold text-slate-800">
                      Pengingat Jatuh Tempo PAR &amp; Berkas ADM
                    </div>
                    <div className="text-xs text-slate-500">
                      Tampilkan pop-up notifikasi &amp; suara pengingat saat ada
                      berkas ADM atau PAR aktif
                    </div>
                  </div>
                  <input
                    type="checkbox"
                    checked={notificationSettings.notifyDueReminder}
                    onChange={(e) =>
                      onUpdateNotificationSettings({
                        notifyDueReminder: e.target.checked,
                      })
                    }
                    className="w-4 h-4 accent-teal-800 cursor-pointer shrink-0"
                  />
                </label>

                <label className="flex items-center justify-between gap-3 cursor-pointer pt-2 border-t border-slate-200">
                  <div>
                    <div className="text-xs sm:text-sm font-bold text-slate-800">
                      Notifikasi Update Versi Aplikasi
                    </div>
                    <div className="text-xs text-slate-500">
                      Munculkan pop-up mengambang di atas bar HP &amp; suara
                      notifikasi saat update aplikasi tersedia
                    </div>
                  </div>
                  <input
                    type="checkbox"
                    checked={notificationSettings.notifyAppUpdate}
                    onChange={(e) =>
                      onUpdateNotificationSettings({
                        notifyAppUpdate: e.target.checked,
                      })
                    }
                    className="w-4 h-4 accent-teal-800 cursor-pointer shrink-0"
                  />
                </label>
              </div>

              {/* Pilihan Suara Notifikasi (Disinkronkan ke Semua Perangkat Terinstal) */}
              <div className="p-4 rounded-xl bg-[#eaf6f7] border border-teal-200 space-y-2.5">
                <div className="flex items-start justify-between gap-2">
                  <div>
                    <div className="text-xs sm:text-sm font-extrabold text-[#0f5c63] flex items-center gap-1.5">
                      <Volume2 className="w-4 h-4 shrink-0" />
                      <span>Pilihan Suara Notifikasi</span>
                    </div>
                    <p className="text-[11px] text-slate-600 mt-0.5 leading-relaxed">
                      Suara yang dipilih otomatis disinkronkan dan digunakan
                      sama di semua HP yang menginstal aplikasi ini saat ada
                      update, pengingat, maupun laporan staf.
                    </p>
                  </div>
                </div>

                <div className="space-y-1.5">
                  {NOTIFICATION_SOUND_OPTIONS.map((opt) => {
                    const selected = notificationSettings.sound === opt.id;
                    return (
                      <div
                        key={opt.id}
                        className={`p-2.5 rounded-xl border flex items-center justify-between gap-2 transition-colors ${
                          selected
                            ? 'bg-white border-[#0f5c63]'
                            : 'bg-white/75 border-slate-200 hover:bg-white'
                        }`}
                      >
                        <label className="flex items-start gap-2.5 cursor-pointer flex-1 min-w-0">
                          <input
                            type="radio"
                            name="notif-sound-option"
                            checked={selected}
                            onChange={() => {
                              onUpdateNotificationSettings({ sound: opt.id });
                              void playNotificationSound(opt.id);
                            }}
                            className="mt-0.5 w-4 h-4 accent-[#0f5c63] cursor-pointer shrink-0"
                          />
                          <div className="min-w-0">
                            <div className="text-xs font-bold text-slate-900">
                              {opt.label}
                            </div>
                            <div className="text-[11px] text-slate-500">
                              {opt.description}
                            </div>
                          </div>
                        </label>

                        <button
                          type="button"
                          onClick={() => {
                            void playNotificationSound(opt.id);
                          }}
                          className="px-2.5 py-1 rounded-lg bg-teal-50 hover:bg-teal-100 text-[#0f5c63] text-[11px] font-bold inline-flex items-center gap-1 shrink-0 cursor-pointer"
                        >
                          <Volume2 className="w-3 h-3" />
                          <span>Dengar</span>
                        </button>
                      </div>
                    );
                  })}
                </div>
              </div>

              {typeof window !== 'undefined' &&
                'Notification' in window &&
                Notification.permission !== 'granted' && (
                  <div className="p-3 rounded-xl bg-amber-50 border border-amber-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                    <span className="text-amber-900 font-semibold">
                      Aktifkan izin notifikasi perangkat agar pop-up juga muncul
                      di bar notifikasi HP.
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        void Notification.requestPermission();
                      }}
                      className="px-3 py-1.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white font-bold cursor-pointer"
                    >
                      Izinkan Notifikasi HP
                    </button>
                  </div>
                )}

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                <button
                  type="button"
                  onClick={onTestNotification}
                  className="py-2.5 px-3 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white font-bold text-xs cursor-pointer"
                >
                  Tes Notifikasi &amp; Suara
                </button>
                <button
                  type="button"
                  onClick={onTestReminderNotification}
                  className="py-2.5 px-3 rounded-xl bg-amber-600 hover:bg-amber-700 text-white font-bold text-xs inline-flex items-center justify-center gap-1.5 cursor-pointer"
                >
                  <BellRing className="w-3.5 h-3.5" />
                  <span>Tes Pengingat</span>
                </button>
                <button
                  type="button"
                  onClick={onTestUpdateNotification}
                  className="py-2.5 px-3 rounded-xl bg-slate-800 hover:bg-slate-900 text-white font-bold text-xs inline-flex items-center justify-center gap-1.5 cursor-pointer"
                >
                  <RefreshCw className="w-3.5 h-3.5" />
                  <span>Tes Update</span>
                </button>
              </div>

              <div className="pt-2 border-t border-slate-200 space-y-2">
                <div className="flex items-center justify-between">
                  <div className="text-xs font-extrabold text-slate-800">
                    Riwayat Laporan Penyelesaian Staf
                  </div>
                  <button
                    type="button"
                    onClick={onClearNotifications}
                    className="text-xs font-semibold text-rose-600 hover:underline cursor-pointer"
                  >
                    Bersihkan Log
                  </button>
                </div>
                <div className="space-y-2 max-h-60 overflow-y-auto">
                  {adminNotifications.length === 0 ? (
                    <div className="p-4 rounded-xl bg-slate-50 text-center text-xs text-slate-400">
                      Belum ada notifikasi penyelesaian dari staf.
                    </div>
                  ) : (
                    adminNotifications.map((n) => (
                      <div
                        key={n.id}
                        className="p-3 rounded-xl bg-teal-50/70 border border-teal-200 text-xs space-y-1"
                      >
                        <div className="flex items-center justify-between gap-2">
                          <span className="font-bold text-teal-900">
                            {n.category}
                          </span>
                          <span className="text-[11px] font-mono text-slate-500">
                            {n.time}
                          </span>
                        </div>
                        <div className="font-bold text-slate-800">
                          {n.anggota}{' '}
                          <span className="font-normal text-slate-500">
                            (Center {n.center || '-'})
                          </span>
                        </div>
                        <div className="text-xs text-teal-900 font-semibold">
                          Diselesaikan oleh: {n.staffName}{' '}
                          <span className="text-slate-500 font-normal">
                            (Dicentang oleh {n.checkedBy})
                          </span>
                        </div>
                        <div className="text-xs text-slate-700 bg-white/90 p-2 rounded-lg border border-teal-100">
                          <strong>Keterangan:</strong>{' '}
                          {n.manualNote || n.systemNote || 'Sudah dikerjakan'}
                        </div>
                      </div>
                    ))
                  )}
                </div>
              </div>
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

              <div className="table-scroll-x border border-slate-200 rounded-xl">
                <table className="w-full min-w-[540px] text-xs text-left border-collapse">
                  <thead className="bg-amber-400 text-slate-900 font-extrabold">
                    <tr>
                      <th className="py-2.5 px-3 border-b border-amber-500">
                        JENIS PINJAMAN
                      </th>
                      {TENORS.map((t) => (
                        <th
                          key={t}
                          className="py-2.5 px-2 text-center border-b border-amber-500 font-mono"
                        >
                          {t} Mgg
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {PRODUCTS.map((prod) => (
                      <tr key={prod}>
                        <td className="py-2 px-3 font-bold text-slate-800 bg-slate-50">
                          {prod}
                        </td>
                        {TENORS.map((t) => (
                          <td key={t} className="p-1.5 text-center">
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
                              className="w-14 text-center py-1.5 px-1 rounded-lg border border-slate-200 focus:border-teal-700 outline-none font-mono font-bold text-slate-800"
                            />
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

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
          {hasFullAccessOrManager && section === 'account' && (
            <div className="space-y-4">
              {/* Active Account & Logout Card */}
              <div className="p-4 rounded-xl bg-rose-50/60 border border-rose-200 space-y-3">
                <div className="flex flex-wrap items-start justify-between gap-3">
                  <div className="space-y-0.5">
                    <div className="text-xs font-extrabold text-slate-900">
                      Akun Aktif Saat Ini
                    </div>
                    <div className="text-sm font-extrabold text-[#0f5c63]">
                      {profile.name}{' '}
                      <span className="text-xs font-mono font-medium text-slate-500">
                        ({profile.nik || '-'})
                      </span>
                    </div>
                    <div className="text-xs text-slate-600">
                      {profile.role} · Versi Aplikasi{' '}
                      <strong className="font-mono">v{APP_VERSION}</strong>
                    </div>
                    {(() => {
                      const activeReg = registeredAccounts.find(
                        (acc) =>
                          normalizeNik(acc.nik) === normalizeNik(profile.nik)
                      );
                      const activeEmail = activeReg?.email || cloudUserEmail;
                      if (!activeEmail) return null;
                      return (
                        <div className="text-[11px] text-[#0f5c63] font-medium pt-0.5 flex items-center gap-1">
                          <Mail className="w-3.5 h-3.5 shrink-0" />
                          <span>
                            Notifikasi Update Aktif: {activeEmail}
                          </span>
                        </div>
                      );
                    })()}
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={onCheckAppUpdate}
                      className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-white border border-teal-300 hover:bg-teal-50 text-[#0f5c63] text-xs font-bold cursor-pointer"
                    >
                      <RefreshCw className="w-3.5 h-3.5" />
                      <span>Cek Update</span>
                    </button>
                    <button
                      type="button"
                      onClick={onLogout}
                      className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-rose-700 hover:bg-rose-800 text-white text-xs font-bold cursor-pointer"
                    >
                      <LogOut className="w-3.5 h-3.5" />
                      <span>Logout</span>
                    </button>
                  </div>
                </div>
              </div>

              <div className="p-3.5 rounded-xl bg-teal-50/70 border border-teal-200 flex items-center justify-between gap-3">
                <div>
                  <div className="text-xs font-extrabold text-teal-950">
                    Simpan Sesi Login Otomatis
                  </div>
                  <div className="text-xs text-teal-800">
                    Tetap masuk tanpa perlu login berulang saat membuka aplikasi
                  </div>
                </div>
                <input
                  type="checkbox"
                  checked={profile.saveSession !== false}
                  onChange={(e) => onToggleSaveSession(e.target.checked)}
                  className="w-4 h-4 accent-teal-800 rounded cursor-pointer"
                />
              </div>

              {isManagerView && (
                <>
                  <p className="text-xs text-slate-500">
                    Pratinjau cepat peran lokal / mode simulasi:
                  </p>

                  <div className="space-y-2 max-h-64 overflow-y-auto">
                    {hasPrimaryOwnerAuthority && (
                      <>
                        <button
                          type="button"
                          onClick={() =>
                            onSwitchAccountRole(
                              ownerConfig.name.toUpperCase(),
                              `${ownerConfig.nik} · Manager Cabang`,
                              'Manager Cabang',
                              ownerConfig.nik,
                              'FULL',
                              'ALL',
                              profile.saveSession !== false
                            )
                          }
                          className="w-full text-left p-3.5 rounded-xl border border-teal-200 bg-teal-50/30 hover:border-teal-700 hover:bg-teal-50/70 flex items-center justify-between cursor-pointer"
                        >
                          <div>
                            <div className="font-bold text-sm text-slate-900">
                              {ownerConfig.name.toUpperCase()}{' '}
                              <span className="text-xs font-mono text-slate-500">
                                ({ownerConfig.nik})
                              </span>
                            </div>
                            <div className="text-xs text-[#0f5c63] font-semibold">
                              Pemilik · Manager Cabang · Akses Full
                            </div>
                          </div>
                          <span className="text-xs font-bold text-teal-800">
                            Masuk
                          </span>
                        </button>

                        <button
                          type="button"
                          onClick={() =>
                            onSwitchAccountRole(
                              'ADMIN CABANG',
                              'ADM-001 Admin Cabang',
                              'Admin Cabang',
                              'ADM-001',
                              'FULL',
                              'ADMIN CABANG',
                              profile.saveSession !== false
                            )
                          }
                          className="w-full text-left p-3.5 rounded-xl border border-slate-200 hover:border-teal-700 hover:bg-teal-50/50 flex items-center justify-between cursor-pointer"
                        >
                          <div>
                            <div className="font-bold text-sm text-slate-900">
                              ADMIN CABANG{' '}
                              <span className="text-xs font-mono text-slate-500">
                                (ADM-001)
                              </span>
                            </div>
                            <div className="text-xs text-slate-500">
                              Admin Cabang · Akses Full
                            </div>
                          </div>
                          <span className="text-xs font-bold text-teal-800">
                            Masuk
                          </span>
                        </button>
                      </>
                    )}

                    {staffList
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
                        return (
                          <button
                            key={`${st.nik}_${st.name}`}
                            type="button"
                            onClick={() => onLoginAsStaff(originalIdx)}
                            className="w-full text-left p-3.5 rounded-xl border border-slate-200 hover:border-teal-700 hover:bg-teal-50/50 flex items-center justify-between cursor-pointer"
                          >
                            <div>
                              <div className="font-bold text-sm text-slate-900">
                                {st.name}{' '}
                                <span className="text-xs font-mono text-slate-500">
                                  ({st.nik || '-'})
                                </span>
                              </div>
                              <div className="text-xs text-slate-500">
                                {st.position || 'STAF'} · {accLabel} · Login:{' '}
                                {st.lastLogin || '-'}
                              </div>
                            </div>
                            <span className="text-xs font-bold text-teal-800">
                              Masuk
                            </span>
                          </button>
                        );
                      })}
                  </div>
                </>
              )}
            </div>
          )}
        </div>

        {/* Dialog Konfirmasi Logout Staf */}
        {confirmStaffLogoutOpen && (
          <div
            className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-4"
            role="alertdialog"
            aria-modal="true"
            aria-labelledby="staff-logout-confirm-title"
          >
            <div className="bg-white w-full max-w-sm rounded-2xl border border-slate-200 shadow-2xl p-5 space-y-4 animate-view">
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
                    onClose();
                    onLogout();
                  }}
                  className="px-4 py-2 rounded-xl bg-rose-700 hover:bg-rose-800 text-white text-xs font-bold inline-flex items-center gap-1.5 cursor-pointer"
                >
                  <LogOut className="w-3.5 h-3.5" />
                  <span>Ya, Keluar</span>
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

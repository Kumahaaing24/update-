export type ViewId =
  | 'home'
  | 'kalkulator'
  | 'progres'
  | 'pencairan'
  | 'par'
  | 'adm'
  | 'lainlain';

export type LoanCategory = 'BIASA' | 'KHUSUS_SUDAH' | 'KHUSUS_BELUM';

export type LoanProduct =
  | 'UMUM/MIKRO'
  | 'PENDIDIKAN'
  | 'SANITASI'
  | 'RENOVASI'
  | 'ARTA';

export type TenorWeeks = 13 | 25 | 50 | 75 | 100 | 125 | 150;

export type MarginMatrix = Record<LoanProduct, Record<TenorWeeks, number | null>>;
export type MarginTables = Record<LoanCategory, MarginMatrix>;

export type ProgresPeriod = 'BULANAN' | 'TAHUNAN';
export type ProgresChartMetric =
  | 'OS_PERUBAHAN'
  | 'PAR_KASUS'
  | 'POIN'
  | 'AGT'
  | 'TPK';
export type PencairanFilter = 'ALL' | 'NON_UMUM' | 'KHUSUS';

export type SettingsSection =
  | 'menu'
  | 'texthome'
  | 'staff'
  | 'upload'
  | 'notif'
  | 'margin'
  | 'account';

export interface UserProfile {
  name: string;
  nik: string;
  position: string;
  idTitle: string;
  role: string;
  accessMode: 'FULL' | 'SELECTED';
  assignedStaff: string;
  saveSession: boolean;
  motivation: string;
  lastUpdate: string;
}

export interface OwnerConfig {
  nik: string;
  name: string;
  email?: string;
}

export interface StaffMember {
  nik: string;
  name: string;
  position: string;
  team?: string;
  email?: string;
  notifyAppUpdates?: boolean;
  isOwner?: boolean;
  accessMode: 'FULL' | 'SELECTED';
  assignedStaff: string;
  savedSession: boolean;
  passwordResetAt: string;
  device: string;
  lastLogin: string;
}

export interface RegisteredAccount {
  nik: string;
  name: string;
  email: string;
  position?: string;
  passwordHash: string;
  notifyAppUpdates: boolean;
  registeredAt: string;
  lastSeenVersion: string;
}

export interface RekapRow {
  _sheet?: string;
  _rowIndex?: number;
  _cols: (string | number)[];
  _colHeaders?: string[];
  [key: string]: unknown;
}

export interface GenericSheetRow {
  _rowIndex?: number;
  _cols?: (string | number)[];
  [key: string]: unknown;
}

export interface ExcelSheetsMap {
  'DETAIL PAR': GenericSheetRow[];
  'DETAIL MONITORING': GenericSheetRow[];
  'DETAIL PENCAIRAN DAN TPK': GenericSheetRow[];
  'ADM': GenericSheetRow[];
  'BULANAN': RekapRow[];
  'TAHUNAN': RekapRow[];
  'LAIN-LAIN': GenericSheetRow[];
}

export interface ExcelDataState {
  fileName: string;
  uploadedAt: string;
  shareRevision?: number;
  sharedAtLabel?: string;
  sharedByName?: string;
  sheets: ExcelSheetsMap;
}

export interface AdmChecklistItem {
  done: boolean;
  note: string;
}

export type AdmChecklistMap = Record<string, AdmChecklistItem>;

export interface AdminNotification {
  id: number;
  rowKey: string;
  category: string;
  anggota: string;
  center: string;
  staffName: string;
  checkedBy: string;
  systemNote: string;
  manualNote: string;
  time: string;
  readByAdmin: boolean;
}

export interface ScheduleRow {
  week: number;
  startBal: number;
  pokokWeek: number;
  marginWeek: number;
  pmWeek: number;
  swPerWeek: number;
  totalWeek: number;
  endBal: number;
}

export interface ToastMessage {
  id: number;
  title: string;
  message: string;
  type: 'success' | 'warning' | 'error' | 'info';
}

export type StaffTargetStatus = 'DRAFT' | 'SENT';

export interface ParEstimationEntry {
  namaAnggota: string;
  center: string;
  outstanding: string;
  keterangan: string;
}

export interface StaffTargetReport {
  id: string;
  createdByUid: string;
  staffName: string;
  staffNik: string;
  am: string;
  ak: string;
  monitoring: string;
  tpk: string;
  parNaikAgt?: string;
  parNaikOs?: string;
  parNaikItems?: ParEstimationEntry[];
  parTurunAgt?: string;
  parTurunOs?: string;
  parTurunItems?: ParEstimationEntry[];
  netParAgt?: string;
  netParOs?: string;
  rencanaTarget: string;
  status: StaffTargetStatus;
  sentAtLabel: string;
  createdAtLabel?: string;
  createdAtMs?: number;
}

export type NotificationSoundId =
  | 'chime'
  | 'bell'
  | 'alert'
  | 'soft'
  | 'silent';

export interface NotificationSettings {
  sound: NotificationSoundId;
  notifyStaffCompletion: boolean;
  notifyDueReminder: boolean;
  notifyAppUpdate: boolean;
}

export interface FloatingNotificationItem {
  id: number;
  kind: 'update' | 'reminder' | 'staff' | 'info';
  badge: string;
  title: string;
  message: string;
  soundLabel: string;
  actionLabel?: string;
  targetView?: ViewId;
  targetSection?: SettingsSection;
  isUpdateAction?: boolean;
}

export interface StaffMissionItem {
  id: string;
  text: string;
  completed: boolean;
  createdAtLabel: string;
}

export interface StaffMissionBoard {
  id: string;
  staffName: string;
  missions: StaffMissionItem[];
  updatedAtMs?: number;
}

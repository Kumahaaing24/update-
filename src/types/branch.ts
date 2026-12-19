export type ViewId =
  | 'home'
  | 'kalkulator'
  | 'progres'
  | 'pencairan'
  | 'par'
  | 'adm'
  | 'analisa'
  | 'sampling'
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
  | 'profile'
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
  isLocalPreview?: boolean;
}

export interface OwnerConfig {
  nik: string;
  name: string;
  email?: string;
  branchName?: string;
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
  _colHeaders?: string[];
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
  'SPL': GenericSheetRow[];
  'CTAP': GenericSheetRow[];
  'MASTER': GenericSheetRow[];
}

export interface ExcelDataState {
  fileName: string;
  uploadedAt: string;
  shareRevision?: number;
  sharedAtLabel?: string;
  sharedByName?: string;
  sheets: ExcelSheetsMap;
}

export type AnnualMonthKey =
  | 'JANUARI'
  | 'FEBRUARI'
  | 'MARET'
  | 'APRIL'
  | 'MEI'
  | 'JUNI'
  | 'JULI'
  | 'AGUSTUS'
  | 'SEPTEMBER'
  | 'OKTOBER'
  | 'NOVEMBER'
  | 'DESEMBER';

export interface AnnualStaffMonthRecord {
  staffName: string;
  normalizedName: string;
  team: string;
  parBaru: number;
  osBerkurang: number;
  parSelesai: number;
  osPerubahan: number;
  nonUmum: number;
  tpk: number;
  osPokokTpk: number;
  netAnggota: number;
  jumlahMonitoring: number;
  transPar: number;
  totalPoin: number;
  pctOsPar: number;
  targetPar: number;
  osPar: number;
  disburse: number;
  outstanding: number;
  klien: number;
  colZValue: number | string | null;
  rekapStafOsPerubahan?: number;
}

export interface AnnualMonthSummary {
  monthKey: AnnualMonthKey;
  monthIndex: number;
  monthLabel: string;
  shortLabel: string;
  sheetName: string;
  hasData: boolean;
  staffCount: number;
  branchTotal: AnnualStaffMonthRecord;
  staffRows: AnnualStaffMonthRecord[];
  colZHeader: string;
  rekapOsPerubahan?: number;
  rekapHasRow?: boolean;
}

export interface AnnualRekapSheetInfo {
  sheetName: string;
  rowCount: number;
  summaryLabel?: string;
}

export interface AnnualDelinquencyBucket {
  naikParCount: number;
  naikParOs: number;
  turunParCount: number;
  turunParOs: number;
  osBerkurangCount: number;
  osBerkurangOs: number;
}

export interface AnnualDelinquencyStaffBucket extends AnnualDelinquencyBucket {
  staffName: string;
  normalizedName: string;
}

export interface AnnualDelinquencyMonthSummary {
  monthKey: AnnualMonthKey;
  branchTotal: AnnualDelinquencyBucket;
  staffBuckets: AnnualDelinquencyStaffBucket[];
}

export interface AnnualDelinquencySummary {
  sheetName: string;
  totalMatchedRows: number;
  hasMonthMapping: boolean;
  overallTotal: AnnualDelinquencyBucket;
  overallByStaff: AnnualDelinquencyStaffBucket[];
  byMonth: Partial<Record<AnnualMonthKey, AnnualDelinquencyMonthSummary>>;
}

export interface AnnualRekapStafTableRow {
  rowIndex: number;
  cols: (string | number)[];
}

export interface AnnualProgressData {
  fileName: string;
  uploadedAt: string;
  shareRevision?: number;
  sharedAtLabel?: string;
  sharedByName?: string;
  detectedYear?: string;
  months: AnnualMonthSummary[];
  populatedMonthKeys: AnnualMonthKey[];
  rekapSheets: AnnualRekapSheetInfo[];
  rekapBulananSheetName?: string;
  rekapStafSheetName?: string;
  rekapStafRows?: AnnualStaffMonthRecord[];
  rekapStafTableHeaders?: string[];
  rekapStafTableHeaderRow?: number;
  rekapStafTableRows?: AnnualRekapStafTableRow[];
  splSheetName?: string;
  splTableHeaders?: string[];
  splTableRows?: AnnualRekapStafTableRow[];
  delinquencySummary?: AnnualDelinquencySummary;
}

export interface LainLainRangeConfig {
  startCol: string;
  endCol: string;
  headerRow: number;
  dataStartRow: number;
  dataEndRow: number;
}

export interface MonitoringColumnsConfig {
  center: string;
  namaAnggota: string;
  jenisPinjaman: string;
  tanggalPencairan: string;
  namaStaf: string;
  poin: string;
  catatanAdmin: string;
  statusMonitoring: string;
}

export interface ParColumnsConfig {
  client: string;
  center: string;
  produk: string;
  tanggalCair: string;
  loanAmount: string;
  totalBalance: string;
  ketPar: string;
  meetingDay: string;
  officerName: string;
  poin: string;
  tanggal: string;
  alasanPar: string;
}

export interface ParThresholdsConfig {
  sehatMax: number;
  waspadaMax: number;
}

export interface TableCustomizationEntry {
  useRangeMode: boolean;
  sheet: string;
  startCol: string;
  endCol: string;
  headerRow: number;
  dataStartRow: number;
  customHeaders: Record<string, string>;
  customMapping: Record<string, string>;
}

export type TableCustomizationsMap = Record<string, TableCustomizationEntry>;

export interface CustomObrolanScriptOverride {
  label: string;
  text: string;
  updatedBy?: string;
  updatedAt?: string;
}

export type CustomObrolanScriptsMap = Record<
  string,
  CustomObrolanScriptOverride
>;

export interface TableBuiltinColumnDef {
  key: string;
  defaultLabel: string;
  colLetter?: string;
  mappingKey?: string;
  lockMapping?: boolean;
}

export interface PencairanColumnsConfig {
  center: string;
  namaAnggota: string;
  jenisPinjaman: string;
  jenisTopUp: string;
  statusPinjaman: string;
  namaStaf: string;
  jangkaWaktu: string;
  tanggalCair: string;
  jumlahPencairan: string;
  outstandingPokok: string;
  netDisburse: string;
  poin: string;
}

export interface RekapSheetConfig {
  startCol: string;
  endCol: string;
  headerRow: number;
  dataStartRow: number;
  namaStaf: string;
  parSelesai: string;
  osPerubahan: string;
  osPokokTpk: string;
  netAnggota: string;
  totalPoin: string;
}

export interface BulananColumnsConfig {
  namaStaf: string;
  parBaru: string;
  osBerkurang: string;
  parSelesai: string;
  osPerubahan: string;
  nonUmum: string;
  tpk: string;
  osPokokTpk: string;
  netAnggota: string;
  jumlahMonitoring: string;
  transParTab: string;
  totalPoinStaf: string;
  pctOutstandingPar: string;
  targetPar: string;
  outstandingPar: string;
  pctOutstandingLoan: string;
  totalOutstanding: string;
  targetAgt: string;
  keterangan: string;
  clien: string;
  outstanding: string;
}

export interface AdmChecklistItem {
  done: boolean;
  note: string;
  completedAt?: string;
  adminNote?: string;
  returnedByAdmin?: boolean;
  returnedAtMs?: number;
  returnedByName?: string;
  verifiedByAdmin?: boolean;
  verifiedAtMs?: number;
  verifiedByName?: string;
  monitoringKey?: string;
}

export type AdmChecklistMap = Record<string, AdmChecklistItem>;

export interface MonitoringCompletedEntry {
  key: string;
  status: 'OKE';
  updatedAt: string;
  manualNote?: string;
  adminNote?: string;
}

export type MonitoringCompletedMap = Record<string, MonitoringCompletedEntry>;

export interface AdmLocalDraftItem {
  rowKey: string;
  legacyKey?: string;
  monitoringKey?: string;
  category: 'Kekurangan Adm' | 'Monitoring';
  anggota: string;
  center: string;
  staffName: string;
  systemNote: string;
  manualNote: string;
  adminNote?: string;
  completedAt: string;
  checkedBy: string;
  createdAtMs: number;
}

export type AdmLocalDraftMap = Record<string, AdmLocalDraftItem>;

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
export type TargetWeekSlot = 1 | 2 | 3 | 4 | 5;

export interface ParEstimationEntry {
  namaAnggota: string;
  center: string;
  outstanding: string;
  keterangan: string;
}

export interface StaffTargetSnapshot {
  am: string;
  ak: string;
  pu: string;
  monitoring: string;
  tpk: string;
  tpkOs: string;
  parNaikAgt: string;
  parNaikOs: string;
  parTurunAgt: string;
  parTurunOs: string;
  netParAgt: string;
  netParOs: string;
  capturedAtLabel: string;
  capturedAtMs?: number;
}

export interface StaffTargetReport {
  id: string;
  createdByUid: string;
  staffName: string;
  staffNik: string;
  am: string;
  ak: string;
  pu?: string;
  monitoring: string;
  tpk: string;
  tpkOs?: string;
  parNaikAgt?: string;
  parNaikOs?: string;
  parNaikItems?: ParEstimationEntry[];
  parTurunAgt?: string;
  parTurunOs?: string;
  parTurunItems?: ParEstimationEntry[];
  netParAgt?: string;
  netParOs?: string;
  hiddenFromStaff?: boolean;
  weekSlot?: TargetWeekSlot;
  weekMonthKey?: string;
  weekRangeLabel?: string;
  targetDate?: string;
  lastSubmittedAtMs?: number;
  lastSubmittedDateKey?: string;
  previousSnapshot?: StaffTargetSnapshot;
  rencanaTarget: string;
  status: StaffTargetStatus;
  sentAtLabel: string;
  createdAtLabel?: string;
  createdAtMs?: number;
}

export interface ManagerAssignedTarget {
  id: string;
  staffName: string;
  staffNik: string;
  normalizedNik: string;
  netAnggota: number;
  monitoring: number;
  jumlahTpk: number;
  nominalTpk: number;
  pu: number;
  outstandingPar: number;
  assignedBy: string;
  assignedRole: 'MANAJER' | 'ASMEN';
  assignedByUid: string;
  updatedAtLabel?: string;
  updatedAtMs?: number;
}

export interface EligibleTargetStaffOption {
  nik: string;
  name: string;
  position: string;
  lastLogin: string;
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

export type StaffAccessOverridesMap = Record<string, 'FULL' | 'SELECTED'>;


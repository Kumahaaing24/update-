import type {
  ExcelSheetsMap,
  LoanProduct,
  MarginTables,
  NotificationSettings,
  OwnerConfig,
  StaffMember,
  TenorWeeks,
  UserProfile,
} from '../types/branch';

export const APP_VERSION = '1.0.1';

export const TENORS: TenorWeeks[] = [13, 25, 50, 75, 100, 125, 150];

export const PRODUCTS: LoanProduct[] = [
  'UMUM/MIKRO',
  'PENDIDIKAN',
  'SANITASI',
  'RENOVASI',
  'ARTA',
];

export const REKAP_COL_MAP = {
  namaStaf: 0, // Kolom A
  team: 1, // Kolom B
  parBaru: 2, // Kolom C
  osBerkurang: 3, // Kolom D
  parSelesai: 4, // Kolom E
  osPerubahan: 5, // Kolom F
  colG: 6, // Kolom G
  nonUmum: 7, // Kolom H
  tpk: 8, // Kolom I
  osPokokTpk: 9, // Kolom J
  bagian1: 10, // Kolom K
  agt: 11, // Kolom L
  jumlahMonitoring: 12, // Kolom M
  transPar: 13, // Kolom N
  bagian2: 14, // Kolom O
  totalPoinStaf: 15, // Kolom P
  pctOsPar: 16, // Kolom Q
  targetPar: 17, // Kolom R
  outstandingPar: 18, // Kolom S
} as const;

export const DEFAULT_MARGIN_TABLES: MarginTables = {
  BIASA: {
    'UMUM/MIKRO': { 13: null, 25: 12, 50: 24, 75: 36, 100: 48, 125: null, 150: null },
    PENDIDIKAN: { 13: null, 25: 6, 50: 12, 75: 18, 100: 24, 125: 30, 150: 36 },
    SANITASI: { 13: null, 25: 11, 50: 22, 75: 33, 100: 44, 125: null, 150: null },
    RENOVASI: { 13: null, 25: null, 50: 22, 75: null, 100: 40, 125: null, 150: 50 },
    ARTA: { 13: 5, 25: 10, 50: 20, 75: null, 100: null, 125: null, 150: null },
  },
  KHUSUS_SUDAH: {
    'UMUM/MIKRO': { 13: null, 25: 3, 50: 6, 75: 9, 100: 12, 125: 15, 150: 18 },
    PENDIDIKAN: { 13: null, 25: 1.5, 50: 3, 75: 4.5, 100: 6, 125: 7.5, 150: 9 },
    SANITASI: { 13: null, 25: 2.5, 50: 5, 75: 7.5, 100: 10, 125: 12.5, 150: 15 },
    RENOVASI: { 13: null, 25: 2.5, 50: 5, 75: 7.5, 100: 10, 125: 12.5, 150: 15 },
    ARTA: { 13: 1.25, 25: 2.5, 50: 5, 75: null, 100: null, 125: null, 150: null },
  },
  KHUSUS_BELUM: {
    'UMUM/MIKRO': { 13: null, 25: 6, 50: 12, 75: 18, 100: 24, 125: 30, 150: 36 },
    PENDIDIKAN: { 13: null, 25: 3, 50: 6, 75: 9, 100: 12, 125: 15, 150: 18 },
    SANITASI: { 13: null, 25: 5, 50: 10, 75: 15, 100: 20, 125: 25, 150: 30 },
    RENOVASI: { 13: null, 25: 5, 50: 10, 75: 15, 100: 20, 125: 25, 150: 30 },
    ARTA: { 13: 2.5, 25: 5, 50: 10, 75: null, 100: null, 125: null, 150: null },
  },
};

export const DEFAULT_OWNER: OwnerConfig = {
  nik: '002446/2016',
  name: 'Indra Ramadhan',
};

export const DEFAULT_ACCESS_CODE = 'KMD2026';

export const DEFAULT_PROFILE: UserProfile = {
  name: 'INDRA RAMADHAN',
  nik: '002446/2016',
  position: 'MANAGER CABANG',
  idTitle: '002446/2016 Manager Cabang',
  role: 'Manager Cabang',
  accessMode: 'FULL',
  assignedStaff: 'INDRA RAMADHAN',
  saveSession: true,
  motivation:
    'Selesaikan tugasmu hari ini, jika esok tak terulang kembali.\nKreasi untuk prestasi, percaya kemampuan sendiri, pastikan kamu menguasai.',
  lastUpdate: '',
};

export const DEFAULT_NOTIFICATION_SETTINGS: NotificationSettings = {
  sound: 'chime',
  notifyStaffCompletion: true,
  notifyDueReminder: true,
  notifyAppUpdate: true,
};

export const DEFAULT_STAFF_LIST: StaffMember[] = [
  {
    nik: '002446/2016',
    name: 'INDRA RAMADHAN',
    position: 'MANAGER CABANG',
    isOwner: true,
    accessMode: 'FULL',
    assignedStaff: 'ALL',
    savedSession: true,
    passwordResetAt: '-',
    device: 'Perangkat Manajer / Cabang',
    lastLogin: 'Terdaftar (Belum Login)',
  },
];

export const EMPTY_SHEETS: ExcelSheetsMap = {
  'DETAIL PAR': [],
  'DETAIL MONITORING': [],
  'DETAIL PENCAIRAN DAN TPK': [],
  ADM: [],
  BULANAN: [],
  TAHUNAN: [],
  'LAIN-LAIN': [],
  SPL: [],
  CTAP: [],
  MASTER: [],
};

export const DEFAULT_BRANCH_NOTES: string[] = [
  'Pastikan seluruh berkas ADM diselesaikan sebelum tutup buku akhir bulan.',
  'Target penurunan PAR mingguan cabang minimal 15% per minggu.',
];

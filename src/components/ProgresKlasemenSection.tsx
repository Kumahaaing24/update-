import {
  Fragment,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import { createPortal } from 'react-dom';
import {
  ArrowDownRight,
  ArrowUpRight,
  Award,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Crown,
  ExternalLink,
  Flame,
  Maximize2,
  Medal,
  Minimize2,
  RotateCw,
  Search,
  ShieldAlert,
  ShieldCheck,
  Target,
  TrendingDown,
  TrendingUp,
  Trophy,
  UserCheck,
  Users,
  X,
} from 'lucide-react';
import { REKAP_COL_MAP } from '../constants/loanMargins';
import type {
  AnnualProgressData,
  ExcelSheetsMap,
  RekapRow,
  RekapSheetConfig,
  UserProfile,
} from '../types/branch';
import { buildAnnualSplGenericRows } from '../utils/annualProgressParser';
import {
  createGlobalStaffSessionFilter,
  DEFAULT_BULANAN_COLUMNS,
  DEFAULT_REKAP_SHEET_CONFIG,
  extractRekapSheetData,
  getPencairanRowFields,
  getRekapCell,
  getRekapCellByCol,
  getSheetRowsCaseInsensitive,
  isSummaryRow,
  matchesStaffFilter,
  normalizeStaffName,
  sanitizeRekapSheetConfig,
} from '../utils/excelParser';
import {
  formatNumberID,
  formatRupiah,
  parseNumericValue,
} from '../utils/formatters';

export type KlasemenPeriod = 'BULANAN' | 'TAHUNAN';

export type KlasemenMetricFilter =
  | 'GABUNGAN'
  | 'POIN'
  | 'DELINKUENSI'
  | 'NET_ANGGOTA'
  | 'TPK'
  | 'OUTSTANDING'
  | 'DISBURSE';

export type KlasemenStatusTier =
  | 'Unggul'
  | 'Stabil'
  | 'Aktif'
  | 'Pantau'
  | 'Fokus';

export interface ActiveKlasemenStaffInfo {
  nik: string;
  name: string;
  assignedStaff?: string;
  position?: string;
}

interface SplStaffMetrics {
  rawName: string;
  normName: string;
  outstanding: number; // Kolom P - Outstanding
  outstandingBermasalah: number; // Kolom Q - Outstanding Bermasalah (Total OS PAR)
  parPct: number; // Kolom R - PAR %
  jumlahMember: number; // Kolom D - Jumlah Member
  jumlahClient: number; // Kolom K - Jumlah Klien
  disburseSpl: number; // Kolom O - Disburse SPL
}

interface DisburseDetailMetrics {
  normName: string;
  totalDisburse: number;
  totalNetDisburse: number;
  count: number;
}

interface KlasemenStaffEntry {
  id: string;
  nama: string;
  poin: number;
  delinkuensi: number;
  netAnggota: number;
  parBaru: number;
  osBerkurang: number;
  targetPar: number;
  targetAgt: number;
  outstanding: number;
  outstandingBermasalah: number;
  jumlahMember: number;
  jumlahClient: number;
  disburse: number;
  disburseSpl: number;
  disburseDetail: number;
  disburseCount: number;
  disburseSource: 'DETAIL' | 'SPL' | 'BULANAN' | 'NONE';
  osPokokTpk: number;
  tpkCount: number;
  nonUmum: number;
  parSelesai: number;
  parRatioPct: number; // OS Bermasalah / Outstanding (%)
  tpkRatioPct: number; // OS Pokok TPK / Outstanding (%)
  clientActiveRatioPct: number; // Jumlah Klien / Jumlah Member (%)
  disburseToOsPct: number; // Disburse / Outstanding (%)
  monitoringCount: number;
  // Pillar scores (0 - 100)
  poinScore: number;
  delinkuensiScore: number;
  parQualityScore: number;
  portfolioDisburseScore: number;
  memberClientScore: number;
  gabunganScore: number;
  status: KlasemenStatusTier;
  // Category ranks
  rankGabungan: number;
  rankPoin: number;
  rankDelinkuensi: number;
  rankNetAnggota: number;
  rankTpk: number;
  rankOutstanding: number;
  rankDisburse: number;
  isCurrentUser: boolean;
}

export interface KlasemenStaffPopupFallback {
  period: KlasemenPeriod;
  nama: string;
  poin: number;
  delinkuensi: number;
  netAnggota: number;
  parBaru: number;
  osBerkurang: number;
  parSelesai: number;
  osPokokTpk: number;
  tpkCount: number;
  nonUmum: number;
  outstanding: number;
  outstandingBermasalah: number;
  parRatioPct: number;
  disburse: number;
  jumlahMember: number;
  jumlahClient: number;
  monitoringCount: number;
  targetPar: number;
  targetAgt: number;
  gabunganScore: number;
  poinScore: number;
  parQualityScore: number;
  portfolioDisburseScore: number;
  memberClientScore: number;
  status: KlasemenStatusTier;
  rankGabungan: number;
  rankPoin: number;
  rankDelinkuensi: number;
  rankNetAnggota: number;
  rankTpk: number;
  rankOutstanding: number;
  rankDisburse: number;
  totalStaff: number;
}

interface ProgresKlasemenSectionProps {
  sheets: ExcelSheetsMap;
  annualProgressData?: AnnualProgressData;
  profile: UserProfile;
  period: KlasemenPeriod;
  sourceSheetName?: string;
  bulananConfig?: Partial<RekapSheetConfig> | null;
  tahunanConfig?: Partial<RekapSheetConfig> | null;
  activeLoggedInStaff?: ActiveKlasemenStaffInfo[];
  onOpenStaffDetail?: (
    staffName: string,
    fallback?: KlasemenStaffPopupFallback
  ) => void;
  canOpenStaffDetail?: (staffName: string) => boolean;
  getActiveMissionCount?: (staffName: string) => number;
  isStaffDetailOpen?: boolean;
  onFullscreenOrientationChange?: (isCssLandscape: boolean) => void;
}

function matchesActiveStaffAccount(
  rowStaffName: string,
  staff: ActiveKlasemenStaffInfo
): boolean {
  const normRow = normalizeStaffName(rowStaffName);
  if (!normRow || normRow === '-') return false;

  const candidates = [staff.name, staff.assignedStaff]
    .map((v) => normalizeStaffName(v))
    .filter((v) => Boolean(v) && v !== 'all' && v !== '-');

  return candidates.some((cand) => matchesStaffFilter(normRow, cand));
}

// Pemetaan kolom sheet SPL (Kolom A=0 .. AG=32)
const SPL_MAX_COL_COUNT = 33;
const SPL_COL = {
  nama: 0, // Kolom A - Dusun Name / Nama Staf
  jumlahMember: 3, // Kolom D - Jumlah Member
  jumlahClient: 10, // Kolom K - Jumlah Klien / Client
  disburse: 14, // Kolom O - Disburse
  os: 15, // Kolom P - Outstanding
  osBermasalah: 16, // Kolom Q - Outstanding Bermasalah (Total OS PAR)
  parPct: 17, // Kolom R - PAR %
} as const;

function normalizeHeaderKey(val: unknown): string {
  return String(val ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

function getSplCellValue(
  row: Record<string, unknown>,
  colIndex: number,
  fallbackHeaders: string[]
): unknown {
  // 1. Cocokkan nama header yang sesuai secara aman terlebih dahulu (tahan terhadap pergeseran kolom)
  if (fallbackHeaders.length > 0) {
    const normalizedFallbacks = fallbackHeaders.map((h) =>
      normalizeHeaderKey(h)
    );
    for (const [k, v] of Object.entries(row)) {
      if (k.startsWith('_')) continue;
      if (
        normalizedFallbacks.includes(normalizeHeaderKey(k)) &&
        v !== undefined &&
        v !== null &&
        v !== ''
      ) {
        return v;
      }
    }
  }

  // 2. Fallback aman ke posisi kolom SPL standar (A=0 .. AG=32) bila nama header kosong/berbeda format
  const cols = row._cols;
  if (Array.isArray(cols) && colIndex < SPL_MAX_COL_COUNT) {
    const val = cols[colIndex];
    if (val !== undefined && val !== null && val !== '') {
      return val;
    }
    if (colIndex < cols.length) {
      return val ?? '';
    }
  }
  return '';
}

function isSplNonStaffHeader(val: unknown): boolean {
  const s = normalizeHeaderKey(val);
  if (!s || s === '-' || isSummaryRow(s)) return true;
  if (
    s === 'NAMA' ||
    s === 'NAMA STAF' ||
    s === 'NAMA STAF LAPANG' ||
    s === 'NAMA OFFICER' ||
    s === 'OFFICER' ||
    s === 'OFFICER NAME' ||
    s === 'STAF' ||
    s === 'STAF LAPANG' ||
    s === 'DUSUN' ||
    s === 'DUSUN NAME' ||
    s === 'NAMA DUSUN' ||
    s === 'NO' ||
    s === 'NO.' ||
    s === 'CABANG' ||
    s === 'TOTAL CABANG' ||
    s.startsWith('TOTAL ') ||
    s.startsWith('SUBTOTAL ') ||
    s.startsWith('JUMLAH ') ||
    s.startsWith('GRAND TOTAL')
  ) {
    return true;
  }
  return false;
}

function parseSplParPercent(
  rawVal: unknown,
  os: number,
  osBermasalah: number
): number {
  const computed = os > 0 ? (osBermasalah / os) * 100 : 0;
  if (rawVal === null || rawVal === undefined) return computed;

  const str = String(rawVal).trim();
  if (!str) return computed;

  const hasPercentSymbol = str.includes('%');
  let num: number;
  if (typeof rawVal === 'number') {
    num = rawVal;
  } else {
    const normalizedStr =
      str.includes(',') && !str.includes('.')
        ? str.replace(',', '.')
        : str.replace(/,/g, '');
    const cleaned = normalizedStr.replace(/[^0-9.-]/g, '');
    num = parseFloat(cleaned);
  }

  if (!Number.isFinite(num)) return computed;
  if (hasPercentSymbol) return num;

  if (os > 0) {
    return Math.abs(num * 100 - computed) <= Math.abs(num - computed)
      ? num * 100
      : num;
  }
  return num > 0 && num <= 1 ? num * 100 : num;
}

function extractTahunanRowOutstandingFallback(
  row: Record<string, unknown>
): number {
  for (const [key, val] of Object.entries(row)) {
    if (key.startsWith('_')) continue;
    const normKey = normalizeHeaderKey(key);
    if (
      normKey === 'OUTSTANDING' ||
      normKey === 'OS' ||
      normKey === 'OS AKHIR' ||
      normKey === 'TOTAL OS' ||
      normKey === 'TOTAL OUTSTANDING' ||
      normKey === 'SALDO OS' ||
      normKey === 'SALDO OUTSTANDING'
    ) {
      const parsed = parseNumericValue(val);
      if (parsed > 0) return parsed;
    }
  }
  return 0;
}

// Pembacaan sel khusus dari sheet BULANAN: cocokkan nama header terlebih dahulu,
// lalu fallback aman ke huruf kolom bawaan sheet BULANAN jika tersedia.
function getBulananSheetValue(
  row: RekapRow,
  headerCells: string[],
  headerCandidates: string[],
  fallbackCols: string[] = []
): unknown {
  const cols = Array.isArray(row._cols) ? row._cols : [];
  const effectiveHeaders =
    headerCells.length > 0
      ? headerCells
      : Array.isArray(row._colHeaders)
      ? row._colHeaders.map((h) => String(h ?? ''))
      : [];

  if (headerCandidates.length > 0 && effectiveHeaders.length > 0) {
    const normalizedCandidates = headerCandidates.map((h) =>
      normalizeHeaderKey(h)
    );
    for (const cand of normalizedCandidates) {
      const colIdx = effectiveHeaders.findIndex(
        (h) => normalizeHeaderKey(h) === cand
      );
      if (colIdx >= 0 && colIdx < cols.length) {
        const val = cols[colIdx];
        if (val !== undefined && val !== null && String(val).trim() !== '') {
          return val;
        }
      }
    }
  }

  for (const colLetter of fallbackCols) {
    const val = getRekapCellByCol(row, colLetter, colLetter);
    if (val !== undefined && val !== null && String(val).trim() !== '') {
      return val;
    }
  }

  return '';
}

function normalizeHigherBetter(
  val: number,
  min: number,
  max: number,
  zeroNeutral = 50
): number {
  if (max === min) {
    return val > 0 ? 80 : val === 0 ? zeroNeutral : 30;
  }
  return Math.max(0, Math.min(100, ((val - min) / (max - min)) * 100));
}

function normalizeLowerBetter(
  val: number,
  min: number,
  max: number,
  zeroGood = 85
): number {
  if (max === min) {
    return val <= 0 ? zeroGood : 35;
  }
  return Math.max(0, Math.min(100, ((max - val) / (max - min)) * 100));
}

function formatCompactRpUnsigned(value: number): string {
  const abs = Math.abs(value);
  if (abs >= 1_000_000_000) {
    return `Rp ${(abs / 1_000_000_000).toFixed(2).replace('.', ',')} M`;
  }
  if (abs >= 1_000_000) {
    return `Rp ${(abs / 1_000_000).toFixed(1).replace('.', ',')} Jt`;
  }
  if (abs >= 1_000) {
    return `Rp ${(abs / 1_000).toFixed(0)} Rb`;
  }
  return `Rp ${formatNumberID(abs)}`;
}

const FILTER_TABS: {
  id: KlasemenMetricFilter;
  label: string;
  shortLabel: string;
  shortSubtitle: string;
}[] = [
  {
    id: 'GABUNGAN',
    label: 'Gabungan',
    shortLabel: 'Gabungan',
    shortSubtitle: 'Skor adil multi-indikator',
  },
  {
    id: 'POIN',
    label: 'Poin',
    shortLabel: 'Poin',
    shortSubtitle: 'Poin kinerja tertinggi',
  },
  {
    id: 'DELINKUENSI',
    label: 'Delinquency',
    shortLabel: 'PAR',
    shortSubtitle: 'Kendali OS PAR & Delinquency',
  },
  {
    id: 'NET_ANGGOTA',
    label: 'Net Anggota',
    shortLabel: 'Anggota',
    shortSubtitle: 'Pertumbuhan Anggota & Klien',
  },
  {
    id: 'TPK',
    label: 'OS TPK',
    shortLabel: 'TPK',
    shortSubtitle: 'Realisasi OS Pokok TPK bulan berjalan',
  },
  {
    id: 'OUTSTANDING',
    label: 'Outstanding',
    shortLabel: 'OS',
    shortSubtitle: 'Portofolio Outstanding',
  },
  {
    id: 'DISBURSE',
    label: 'Disburse',
    shortLabel: 'Disburse',
    shortSubtitle: 'Realisasi Disburse tertinggi',
  },
];

function getFilterSubtitle(
  filter: KlasemenMetricFilter,
  period: KlasemenPeriod
): string {
  if (period === 'BULANAN') {
    if (filter === 'GABUNGAN') {
      return 'Skor bulanan proporsional (Poin, OS Perubahan, Net Anggota, TPK)';
    }
    if (filter === 'POIN') return 'Total Poin kinerja bulan berjalan';
    if (filter === 'DELINKUENSI') {
      return 'Penurunan OS Perubahan & penyelesaian PAR bulan berjalan';
    }
    if (filter === 'NET_ANGGOTA') {
      return 'Pertumbuhan Net Anggota bulan berjalan';
    }
    if (filter === 'TPK') return 'Realisasi OS Pokok TPK bulan berjalan';
  }
  return (
    FILTER_TABS.find((t) => t.id === filter)?.shortSubtitle ||
    'Skor adil multi-indikator'
  );
}

function getStatusBadgeStyle(status: KlasemenStatusTier): {
  badgeClass: string;
  dotClass: string;
  icon: typeof ShieldCheck;
  hint: string;
} {
  switch (status) {
    case 'Unggul':
      return {
        badgeClass: 'bg-emerald-50 text-emerald-800 border-emerald-200/90',
        dotClass: 'bg-emerald-500',
        icon: Crown,
        hint: 'Performa unggul, PAR rendah terkendali, dan pertumbuhan sehat',
      };
    case 'Stabil':
      return {
        badgeClass: 'bg-teal-50 text-[#0f5c63] border-teal-200/90',
        dotClass: 'bg-teal-600',
        icon: ShieldCheck,
        hint: 'Capaian solid dengan rasio PAR & portofolio terjaga',
      };
    case 'Aktif':
      return {
        badgeClass: 'bg-sky-50 text-sky-800 border-sky-200/90',
        dotClass: 'bg-sky-500',
        icon: Flame,
        hint: 'Kontribusi aktif, dorong percepatan kualitas PAR & pencairan',
      };
    case 'Pantau':
      return {
        badgeClass: 'bg-amber-50 text-amber-800 border-amber-200/90',
        dotClass: 'bg-amber-500',
        icon: Target,
        hint: 'Perlu pemantauan rutin pada OS Bermasalah, PAR, & pertumbuhan',
      };
    case 'Fokus':
      return {
        badgeClass: 'bg-rose-50 text-rose-800 border-rose-200/90',
        dotClass: 'bg-rose-500',
        icon: ShieldAlert,
        hint: 'Prioritas pendampingan & penurunan OS Bermasalah segera',
      };
  }
}

function formatCompactRp(value: number): string {
  const sign = value > 0 ? '+' : value < 0 ? '-' : '';
  const abs = Math.abs(value);
  if (abs >= 1_000_000_000) {
    return `${sign}Rp ${(abs / 1_000_000_000).toFixed(2).replace('.', ',')} M`;
  }
  if (abs >= 1_000_000) {
    return `${sign}Rp ${(abs / 1_000_000).toFixed(1).replace('.', ',')} Jt`;
  }
  if (abs >= 1_000) {
    return `${sign}Rp ${(abs / 1_000).toFixed(0)} Rb`;
  }
  return `${sign}Rp ${formatNumberID(abs)}`;
}

function formatSignedRp(value: number): string {
  if (value > 0) return `+${formatRupiah(value)}`;
  if (value < 0) return `-${formatRupiah(Math.abs(value))}`;
  return 'Rp 0';
}

function formatSignedAgt(value: number): string {
  if (value > 0) return `+${formatNumberID(value)} Agt`;
  if (value < 0) return `-${formatNumberID(Math.abs(value))} Agt`;
  return '0 Agt';
}

function getInitials(name: string): string {
  const parts = String(name || '')
    .trim()
    .split(/\s+/)
    .filter(Boolean);
  if (parts.length === 0) return 'ST';
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return `${parts[0][0]}${parts[1][0]}`.toUpperCase();
}

function getStaffInsight(
  entry: KlasemenStaffEntry,
  period: KlasemenPeriod = 'BULANAN'
): string {
  if (period === 'BULANAN') {
    if (entry.delinkuensi > 0 && entry.netAnggota < 0) {
      return 'OS Perubahan naik dan Net Anggota minus bulan ini — fokus penagihan PAR dan tambah anggota baru.';
    }
    if (entry.delinkuensi > 0) {
      return 'OS Perubahan naik bulan ini — percepat penyelesaian PAR agar tren bulanan kembali negatif.';
    }
    if (entry.netAnggota < 0) {
      return 'Kendali PAR bulan ini terjaga — dorong penambahan anggota agar Net Anggota bulanan positif.';
    }
    if (entry.status === 'Unggul') {
      return 'Capaian bulan berjalan unggul: poin kuat, OS Perubahan terkendali, dan Net Anggota sehat.';
    }
    if (entry.status === 'Stabil') {
      return 'Kinerja bulanan stabil — optimalkan poin, Net Anggota, dan realisasi OS TPK menuju posisi puncak.';
    }
    return 'Pertahankan kendali OS Perubahan serta dorong poin, Net Anggota, dan realisasi OS TPK bulan ini.';
  }

  if (entry.parRatioPct > 5 && entry.delinkuensi > 0) {
    return `PAR ${formatNumberID(entry.parRatioPct, 2)}% dan Delinquency naik — prioritaskan penyelesaian OS Bermasalah.`;
  }
  if (entry.parRatioPct > 5) {
    return `Rasio PAR ${formatNumberID(entry.parRatioPct, 2)}% di atas 5% — fokus tekan saldo OS Bermasalah.`;
  }
  if (entry.delinkuensi > 0 && entry.netAnggota < 0) {
    return 'Delinquency naik dan Net Anggota minus — fokus penagihan PAR dan tambah anggota baru.';
  }
  if (entry.delinkuensi > 0) {
    return 'Delinquency naik — percepat penyelesaian tunggakan agar kualitas PAR kembali optimal.';
  }
  if (entry.netAnggota < 0) {
    return 'Kualitas PAR terjaga — dorong rekrutmen anggota & aktivasi klien agar Net Anggota positif.';
  }
  if (entry.status === 'Unggul') {
    return 'Performa seimbang: poin kuat, PAR terjaga, serta realisasi disburse dan basis anggota sehat.';
  }
  if (entry.status === 'Stabil') {
    return 'Tren kinerja stabil — optimalkan disburse, poin, dan pertumbuhan klien menuju posisi puncak.';
  }
  return 'Pertahankan kendali PAR dan tingkatkan poin, disburse, serta pertumbuhan anggota tahunan.';
}

function getActiveRank(
  entry: KlasemenStaffEntry,
  metric: KlasemenMetricFilter
): number {
  switch (metric) {
    case 'POIN':
      return entry.rankPoin;
    case 'DELINKUENSI':
      return entry.rankDelinkuensi;
    case 'NET_ANGGOTA':
      return entry.rankNetAnggota;
    case 'TPK':
      return entry.rankTpk;
    case 'OUTSTANDING':
      return entry.rankOutstanding;
    case 'DISBURSE':
      return entry.rankDisburse;
    case 'GABUNGAN':
    default:
      return entry.rankGabungan;
  }
}

function sortEntriesByMetric(
  entries: KlasemenStaffEntry[],
  metric: KlasemenMetricFilter
): KlasemenStaffEntry[] {
  return [...entries].sort((a, b) => {
    if (metric === 'POIN') {
      if (b.poin !== a.poin) return b.poin - a.poin;
      if (b.gabunganScore !== a.gabunganScore) {
        return b.gabunganScore - a.gabunganScore;
      }
      return a.nama.localeCompare(b.nama, 'id');
    }
    if (metric === 'DELINKUENSI') {
      if (b.parQualityScore !== a.parQualityScore) {
        return b.parQualityScore - a.parQualityScore;
      }
      if (a.parRatioPct !== b.parRatioPct) return a.parRatioPct - b.parRatioPct;
      if (a.delinkuensi !== b.delinkuensi) return a.delinkuensi - b.delinkuensi;
      if (b.parSelesai !== a.parSelesai) return b.parSelesai - a.parSelesai;
      return a.nama.localeCompare(b.nama, 'id');
    }
    if (metric === 'NET_ANGGOTA') {
      if (b.netAnggota !== a.netAnggota) return b.netAnggota - a.netAnggota;
      if (b.jumlahMember !== a.jumlahMember) {
        return b.jumlahMember - a.jumlahMember;
      }
      if (b.jumlahClient !== a.jumlahClient) {
        return b.jumlahClient - a.jumlahClient;
      }
      return a.nama.localeCompare(b.nama, 'id');
    }
    if (metric === 'TPK') {
      if (b.osPokokTpk !== a.osPokokTpk) return b.osPokokTpk - a.osPokokTpk;
      if (b.tpkCount !== a.tpkCount) return b.tpkCount - a.tpkCount;
      if (b.poin !== a.poin) return b.poin - a.poin;
      return a.nama.localeCompare(b.nama, 'id');
    }
    if (metric === 'OUTSTANDING') {
      if (b.outstanding !== a.outstanding) return b.outstanding - a.outstanding;
      if (a.parRatioPct !== b.parRatioPct) return a.parRatioPct - b.parRatioPct;
      return a.nama.localeCompare(b.nama, 'id');
    }
    if (metric === 'DISBURSE') {
      if (b.disburse !== a.disburse) return b.disburse - a.disburse;
      if (b.poin !== a.poin) return b.poin - a.poin;
      return a.nama.localeCompare(b.nama, 'id');
    }
    if (b.gabunganScore !== a.gabunganScore) {
      return b.gabunganScore - a.gabunganScore;
    }
    if (b.parQualityScore !== a.parQualityScore) {
      return b.parQualityScore - a.parQualityScore;
    }
    if (b.poin !== a.poin) return b.poin - a.poin;
    return a.nama.localeCompare(b.nama, 'id');
  });
}

function classifyStatus(
  period: KlasemenPeriod,
  gabunganScore: number,
  delinkuensi: number,
  parRatioPct: number,
  netAnggota: number,
  disburse: number,
  poin: number,
  osPokokTpk: number,
  rankGabungan: number,
  totalCount: number
): KlasemenStatusTier {
  const topCutoff = Math.max(1, Math.ceil(totalCount * 0.22));

  if (period === 'BULANAN') {
    if (
      delinkuensi <= 0 &&
      (gabunganScore >= 72 || (rankGabungan <= topCutoff && gabunganScore >= 65))
    ) {
      return 'Unggul';
    }
    if (delinkuensi <= 0 && gabunganScore >= 56) {
      return 'Stabil';
    }
    if (
      gabunganScore >= 44 &&
      (delinkuensi <= 0 || netAnggota > 0 || poin > 0 || osPokokTpk > 0)
    ) {
      return 'Aktif';
    }
    if (gabunganScore >= 30) {
      return 'Pantau';
    }
    return 'Fokus';
  }

  const isParHealthy = parRatioPct <= 3.5;
  const isParModerate = parRatioPct <= 5.5;
  const isParSevere = parRatioPct > 10;

  if (
    !isParSevere &&
    isParHealthy &&
    delinkuensi <= 0 &&
    (gabunganScore >= 72 || (rankGabungan <= topCutoff && gabunganScore >= 66))
  ) {
    return 'Unggul';
  }
  if (!isParSevere && isParModerate && gabunganScore >= 58 && delinkuensi <= 0) {
    return 'Stabil';
  }
  if (
    !isParSevere &&
    gabunganScore >= 46 &&
    (delinkuensi <= 0 || netAnggota > 0 || disburse > 0)
  ) {
    return 'Aktif';
  }
  if (gabunganScore >= 32 && !(isParSevere && delinkuensi > 0)) {
    return 'Pantau';
  }
  return 'Fokus';
}

export function ProgresKlasemenSection({
  sheets,
  annualProgressData,
  profile,
  period,
  sourceSheetName,
  bulananConfig,
  tahunanConfig,
  activeLoggedInStaff = [],
  onOpenStaffDetail,
  canOpenStaffDetail,
  getActiveMissionCount,
  isStaffDetailOpen = false,
  onFullscreenOrientationChange,
}: ProgresKlasemenSectionProps) {
  const [activeFilter, setActiveFilter] =
    useState<KlasemenMetricFilter>('GABUNGAN');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [expandedStaffId, setExpandedStaffId] = useState<string | null>(null);
  const [isDetailTableOpen, setIsDetailTableOpen] = useState<boolean>(false);
  const [isTableFullscreen, setIsTableFullscreen] = useState<boolean>(false);
  const [isPortraitViewport, setIsPortraitViewport] = useState<boolean>(() =>
    typeof window !== 'undefined'
      ? window.innerHeight > window.innerWidth
      : false
  );
  const [isCssLandscape, setIsCssLandscape] = useState<boolean>(false);

  const fsTableScrollRef = useRef<HTMLDivElement | null>(null);
  const isStaffDetailOpenRef = useRef<boolean>(isStaffDetailOpen);
  isStaffDetailOpenRef.current = isStaffDetailOpen;

  const exitNativeFullscreenAndOrientation = useCallback(() => {
    try {
      const orient = window.screen?.orientation as
        | { unlock?: () => void }
        | undefined;
      if (orient && typeof orient.unlock === 'function') {
        orient.unlock();
      }
    } catch {
      // Ignore browsers that restrict orientation unlock
    }
    try {
      if (
        typeof document !== 'undefined' &&
        document.fullscreenElement &&
        typeof document.exitFullscreen === 'function'
      ) {
        void document.exitFullscreen().catch(() => {});
      }
    } catch {
      // Ignore exitFullscreen errors
    }
  }, []);

  const handleCloseFullscreen = useCallback(() => {
    setIsCssLandscape(false);
    setIsTableFullscreen(false);
    exitNativeFullscreenAndOrientation();
  }, [exitNativeFullscreenAndOrientation]);

  const handleToggleFullscreenOrientation = useCallback(async () => {
    if (isCssLandscape) {
      setIsCssLandscape(false);
      try {
        const orient = window.screen?.orientation as
          | { unlock?: () => void }
          | undefined;
        if (orient && typeof orient.unlock === 'function') {
          orient.unlock();
        }
      } catch {
        // Ignore unlock errors
      }
      return;
    }

    let lockedNatively = false;
    try {
      const orient = window.screen?.orientation as
        | { lock?: (orientation: string) => Promise<void> }
        | undefined;
      if (orient && typeof orient.lock === 'function') {
        await orient.lock('landscape');
        lockedNatively = true;
      }
    } catch {
      // iOS Safari & desktop/iframe browsers may block screen.orientation.lock
    }

    if (
      !lockedNatively &&
      typeof window !== 'undefined' &&
      window.innerHeight > window.innerWidth
    ) {
      setIsCssLandscape(true);
    }
  }, [isCssLandscape]);

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const handleResize = () => {
      const portrait = window.innerHeight > window.innerWidth;
      setIsPortraitViewport(portrait);
      if (!portrait) {
        setIsCssLandscape(false);
      }
    };
    window.addEventListener('resize', handleResize);
    window.addEventListener('orientationchange', handleResize);
    return () => {
      window.removeEventListener('resize', handleResize);
      window.removeEventListener('orientationchange', handleResize);
    };
  }, []);

  useEffect(() => {
    onFullscreenOrientationChange?.(isTableFullscreen && isCssLandscape);
    return () => {
      onFullscreenOrientationChange?.(false);
    };
  }, [isTableFullscreen, isCssLandscape, onFullscreenOrientationChange]);

  useEffect(() => {
    if (!isTableFullscreen) {
      setIsCssLandscape(false);
      return;
    }

    const prevOverflow =
      typeof document !== 'undefined' ? document.body.style.overflow : '';
    if (typeof document !== 'undefined') {
      document.body.style.overflow = 'hidden';
    }

    const tryNativeFs = async () => {
      try {
        if (
          typeof document !== 'undefined' &&
          !document.fullscreenElement &&
          typeof document.documentElement?.requestFullscreen === 'function'
        ) {
          await document.documentElement.requestFullscreen();
        }
      } catch {
        // Ignore if browser/iframe blocks native requestFullscreen
      }
    };
    void tryNativeFs();

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isStaffDetailOpenRef.current) {
        handleCloseFullscreen();
      }
    };
    window.addEventListener('keydown', handleKeyDown);

    return () => {
      window.removeEventListener('keydown', handleKeyDown);
      if (typeof document !== 'undefined') {
        document.body.style.overflow = prevOverflow;
      }
      exitNativeFullscreenAndOrientation();
    };
  }, [isTableFullscreen, handleCloseFullscreen, exitNativeFullscreenAndOrientation]);

  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const isStaffRestricted = sessionFilter.isStaffRestricted;

  const effectiveBulananConfig = useMemo(
    () => sanitizeRekapSheetConfig(bulananConfig),
    [bulananConfig]
  );
  const effectiveTahunanConfig = useMemo(
    () => sanitizeRekapSheetConfig(tahunanConfig),
    [tahunanConfig]
  );

  // Daftar staf aktif dari sheet BULANAN sebagai cadangan filter staf aktif
  // untuk akun staf biasa yang tidak memiliki izin baca direktori akun.
  const activeBulananStaffNames = useMemo<string[]>(() => {
    const rawBulanan = getSheetRowsCaseInsensitive(sheets, 'BULANAN');
    const { dataRows } = extractRekapSheetData(
      rawBulanan,
      'BULANAN',
      effectiveBulananConfig
    );
    const names = new Set<string>();
    dataRows.forEach((r) => {
      const nama = String(
        getRekapCellByCol(
          r,
          effectiveBulananConfig.namaStaf,
          DEFAULT_REKAP_SHEET_CONFIG.namaStaf
        ) ?? ''
      )
        .replace(/\s+/g, ' ')
        .trim();
      if (!nama || isSummaryRow(nama)) return;
      const norm = normalizeStaffName(nama);
      if (norm && norm !== '-') {
        names.add(norm);
      }
    });
    return Array.from(names);
  }, [sheets, effectiveBulananConfig]);

  // Ekstraksi lengkap metrik SPL per staf:
  // - Mode TAHUNAN: dibaca MURNI dari sheet SPL pada file Progres Tahunan (tanpa fallback file bulanan)
  // - Mode BULANAN: tetap tidak mengubah sumber bulanan
  const splMetricsLookup = useMemo(() => {
    const exactMap = new Map<string, SplStaffMetrics>();
    const list: SplStaffMetrics[] = [];

    const rawSplRows =
      period === 'TAHUNAN'
        ? buildAnnualSplGenericRows(annualProgressData)
        : getSheetRowsCaseInsensitive(sheets, 'SPL');

    rawSplRows.forEach((r) => {
      const rowObj = r as Record<string, unknown>;
      const rawNama = String(
        getSplCellValue(rowObj, SPL_COL.nama, [
          'DUSUN NAME',
          'NAMA DUSUN',
          'NAMA STAF',
          'NAMA STAF LAPANG',
          'NAMA OFFICER',
          'OFFICER NAME',
        ]) ?? ''
      )
        .replace(/[\r\n]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();

      if (!rawNama || isSplNonStaffHeader(rawNama)) return;

      const rawOsVal = getSplCellValue(rowObj, SPL_COL.os, [
        'OUTSTANDING',
        'OS',
      ]);
      const rawOsCell = String(rawOsVal ?? '').trim();
      if (
        rawOsCell &&
        /[A-Za-z]{2,}/.test(rawOsCell) &&
        !/^Rp/i.test(rawOsCell)
      ) {
        return;
      }

      const normName = normalizeStaffName(rawNama);
      if (!normName || normName === '-') return;

      const outstanding = parseNumericValue(rawOsVal);
      const outstandingBermasalah = parseNumericValue(
        getSplCellValue(rowObj, SPL_COL.osBermasalah, [
          'OUTSTANDING BERMASALAH',
          'OS BERMASALAH',
          'OUTSTANDING PAR',
          'OS PAR',
          'TOTAL PAR',
          'TOTAL OS PAR',
          'SALDO PAR',
        ])
      );
      const jumlahMember = parseNumericValue(
        getSplCellValue(rowObj, SPL_COL.jumlahMember, [
          'JUMLAH MEMBER',
          'TOTAL MEMBER',
          'JML MEMBER',
          'MEMBER',
        ])
      );
      const jumlahClient = parseNumericValue(
        getSplCellValue(rowObj, SPL_COL.jumlahClient, [
          'JUMLAH CLIENT',
          'JUMLAH KLIEN',
          'TOTAL CLIENT',
          'TOTAL KLIEN',
          'JML CLIENT',
          'JML KLIEN',
          'CLIENT',
          'KLIEN',
        ])
      );
      const disburseSpl = parseNumericValue(
        getSplCellValue(rowObj, SPL_COL.disburse, [
          'DISBURSE',
          'TOTAL DISBURSE',
          'PENCAIRAN',
          'TOTAL PENCAIRAN',
          'JUMLAH PENCAIRAN',
        ])
      );
      const rawParPctVal = getSplCellValue(rowObj, SPL_COL.parPct, [
        'PAR %',
        'PAR%',
        '% PAR',
        'PERSEN PAR',
        'RASIO PAR',
        'PAR',
      ]);

      const existing = exactMap.get(normName);
      if (existing) {
        existing.outstanding += outstanding;
        existing.outstandingBermasalah += outstandingBermasalah;
        existing.jumlahMember += jumlahMember;
        existing.jumlahClient += jumlahClient;
        existing.disburseSpl += disburseSpl;
        existing.parPct =
          existing.outstanding > 0
            ? (existing.outstandingBermasalah / existing.outstanding) * 100
            : existing.parPct;
      } else {
        const entry: SplStaffMetrics = {
          rawName: rawNama,
          normName,
          outstanding,
          outstandingBermasalah,
          parPct: parseSplParPercent(
            rawParPctVal,
            outstanding,
            outstandingBermasalah
          ),
          jumlahMember,
          jumlahClient,
          disburseSpl,
        };
        exactMap.set(normName, entry);
        list.push(entry);
      }
    });

    // Untuk Mode BULANAN saja: cadangan Outstanding dari sheet TAHUNAN bila diperlukan
    if (period !== 'TAHUNAN') {
      const rawTahunanRows = getSheetRowsCaseInsensitive(sheets, 'TAHUNAN');
      const { dataRows: tahunanRows } = extractRekapSheetData(
        rawTahunanRows,
        'TAHUNAN',
        effectiveTahunanConfig
      );
      tahunanRows.forEach((r) => {
        const nama = String(
          getRekapCellByCol(
            r,
            effectiveTahunanConfig.namaStaf,
            DEFAULT_REKAP_SHEET_CONFIG.namaStaf
          ) ?? ''
        )
          .replace(/\s+/g, ' ')
          .trim();
        if (!nama || isSummaryRow(nama)) return;
        const normName = normalizeStaffName(nama);
        if (!normName || normName === '-' || exactMap.has(normName)) return;
        const fallbackOs = extractTahunanRowOutstandingFallback(
          r as Record<string, unknown>
        );
        if (fallbackOs > 0) {
          const entry: SplStaffMetrics = {
            rawName: nama,
            normName,
            outstanding: fallbackOs,
            outstandingBermasalah: 0,
            parPct: 0,
            jumlahMember: 0,
            jumlahClient: 0,
            disburseSpl: 0,
          };
          exactMap.set(normName, entry);
          list.push(entry);
        }
      });
    }

    const resolve = (staffName: string): SplStaffMetrics | null => {
      const norm = normalizeStaffName(staffName);
      if (!norm || norm === '-') return null;
      const direct = exactMap.get(norm);
      if (direct) return direct;
      return (
        list.find((entry) => matchesStaffFilter(entry.normName, norm)) || null
      );
    };

    return { resolve, entries: list };
  }, [sheets, period, annualProgressData, effectiveTahunanConfig]);

  // Pelengkap metrik kinerja (Poin dari kolom M, OS Perubahan/Delinkuensi, Net Anggota, TPK, PAR Selesai, Monitoring)
  // KHUSUS dari sheet REKAP STAF pada file Progres Tahunan yang sama (header baris ke-2, data mulai baris ke-3, tanpa fallback file/sheet bulanan)
  const annualRekapStafLookup = useMemo(() => {
    interface AnnualRekapMetrics {
      normName: string;
      poin: number;
      delinkuensi: number;
      netAnggota: number;
      parBaru: number;
      osBerkurang: number;
      parSelesai: number;
      nonUmum: number;
      tpkCount: number;
      osPokokTpk: number;
      monitoringCount: number;
    }

    const exactMap = new Map<string, AnnualRekapMetrics>();
    const list: AnnualRekapMetrics[] = [];

    if (period !== 'TAHUNAN' || !annualProgressData) {
      return {
        resolve: (_staffName: string): AnnualRekapMetrics | null => null,
      };
    }

    const headers = Array.isArray(annualProgressData.rekapStafTableHeaders)
      ? annualProgressData.rekapStafTableHeaders.map((h) =>
          normalizeHeaderKey(h)
        )
      : [];
    const tableRows = Array.isArray(annualProgressData.rekapStafTableRows)
      ? annualProgressData.rekapStafTableRows
      : [];

    const findColIdx = (candidates: string[], fallbackIdx = -1): number => {
      if (headers.length > 0) {
        for (const cand of candidates) {
          const normCand = normalizeHeaderKey(cand);
          const exact = headers.findIndex((h) => h === normCand);
          if (exact >= 0) return exact;
        }
      }
      return fallbackIdx;
    };

    if (tableRows.length > 0) {
      const COL_A_NAME_IDX = 0; // Kolom A — Nama Staf pada sheet REKAP STAF
      const COL_M_POIN_IDX = 12; // Kolom M — Poin Staf pada sheet REKAP STAF

      const parBaruIdx = findColIdx(['PAR BARU'], 2);
      const osBerkurangIdx = findColIdx(['OS BERKURANG'], 3);
      const parSelesaiIdx = findColIdx(['PAR SELESAI'], 4);
      const delinqIdx = findColIdx(
        [
          'PERUBAHAN OS PAR',
          'OS PERUBAHAN',
          'PERUBAHAN OS',
          'DELINKUENSI',
        ],
        5
      );
      const nonUmumIdx = findColIdx(['NON UMUM'], 6);
      const tpkIdx = findColIdx(
        [
          'TPK',
          'JML TPK',
          'JUMLAH TPK',
          'KLIEN TPK',
          'JUMLAH KLIEN TPK',
          'JML KLIEN TPK',
          'CLIENT TPK',
        ],
        7
      );
      const osTpkIdx = findColIdx(['OS POKOK TPK', 'POKOK TPK', 'OS TPK'], 8);
      const netAgtIdx = findColIdx(
        ['NET ANGGOTA', 'NET AGT', 'PERTUMBUHAN ANGGOTA'],
        9
      );
      const monIdx = findColIdx(
        ['JUMLAH MONITORING', 'JML MONITORING', 'MONITORING'],
        10
      );

      const readNum = (cols: (string | number)[], idx: number): number =>
        idx >= 0 && idx < cols.length ? parseNumericValue(cols[idx]) : 0;

      tableRows.forEach((tr) => {
        // Data staf pada sheet REKAP STAF dimulai dari baris ke-3
        if (typeof tr.rowIndex === 'number' && tr.rowIndex > 0 && tr.rowIndex < 3) {
          return;
        }
        const cols = Array.isArray(tr.cols) ? tr.cols : [];
        const rawNama = String(cols[COL_A_NAME_IDX] ?? '')
          .replace(/[\r\n]+/g, ' ')
          .replace(/\s+/g, ' ')
          .trim();
        if (
          !rawNama ||
          rawNama === '-' ||
          isSummaryRow(rawNama) ||
          isSplNonStaffHeader(rawNama)
        ) {
          return;
        }
        const normName = normalizeStaffName(rawNama);
        if (!normName || normName === '-') return;

        const entry: AnnualRekapMetrics = {
          normName,
          // Poin dibaca langsung & murni dari kolom M (index 12) sheet REKAP STAF file Tahunan
          poin: readNum(cols, COL_M_POIN_IDX),
          delinkuensi: readNum(cols, delinqIdx),
          netAnggota: readNum(cols, netAgtIdx),
          parBaru: readNum(cols, parBaruIdx),
          osBerkurang: readNum(cols, osBerkurangIdx),
          parSelesai: readNum(cols, parSelesaiIdx),
          nonUmum: readNum(cols, nonUmumIdx),
          tpkCount: readNum(cols, tpkIdx),
          osPokokTpk: readNum(cols, osTpkIdx),
          monitoringCount: readNum(cols, monIdx),
        };

        if (!exactMap.has(normName)) {
          exactMap.set(normName, entry);
          list.push(entry);
        }
      });
    }

    const resolve = (staffName: string): AnnualRekapMetrics | null => {
      const norm = normalizeStaffName(staffName);
      if (!norm || norm === '-') return null;
      const direct = exactMap.get(norm);
      if (direct) return direct;
      return (
        list.find((entry) => matchesStaffFilter(entry.normName, norm)) || null
      );
    };

    return { resolve };
  }, [period, annualProgressData]);

  // Ekstraksi Disburse per staf dari sheet DETAIL PENCAIRAN DAN TPK
  const disburseDetailLookup = useMemo(() => {
    const exactMap = new Map<string, DisburseDetailMetrics>();
    const list: DisburseDetailMetrics[] = [];

    const rawPencairanRows = getSheetRowsCaseInsensitive(
      sheets,
      'DETAIL PENCAIRAN DAN TPK'
    );

    rawPencairanRows.forEach((r) => {
      const fields = getPencairanRowFields(r);
      const rawStaff = String(fields.namaStaf || '').trim();
      if (!rawStaff || rawStaff === '-' || isSplNonStaffHeader(rawStaff)) {
        return;
      }

      const jumlahPencairan = parseNumericValue(fields.rawJumlahPencairan);
      const netDisburse = parseNumericValue(fields.rawNetDisburse);
      if (jumlahPencairan <= 0 && netDisburse <= 0) return;

      const normName = normalizeStaffName(rawStaff);
      if (!normName || normName === '-') return;

      const existing = exactMap.get(normName);
      if (existing) {
        existing.totalDisburse += jumlahPencairan;
        existing.totalNetDisburse += netDisburse;
        existing.count += 1;
      } else {
        const entry: DisburseDetailMetrics = {
          normName,
          totalDisburse: jumlahPencairan,
          totalNetDisburse: netDisburse,
          count: 1,
        };
        exactMap.set(normName, entry);
        list.push(entry);
      }
    });

    const resolve = (staffName: string): DisburseDetailMetrics | null => {
      const norm = normalizeStaffName(staffName);
      if (!norm || norm === '-') return null;
      const direct = exactMap.get(norm);
      if (direct) return direct;
      return (
        list.find((entry) => matchesStaffFilter(entry.normName, norm)) || null
      );
    };

    return { resolve };
  }, [sheets]);

  // Ekstraksi & penilaian klasemen terpisah sesuai periode:
  // - Mode BULANAN: mengambil & menghitung 100% metrik capaian bulan berjalan khusus dari sheet BULANAN aktif
  // - Mode TAHUNAN: dibaca murni dari sheet SPL pada file Progres Tahunan (+ pelengkap kinerja dari sheet REKAP STAF pada file Tahunan yang sama, tanpa fallback file bulanan)
  const {
    allScoredEntries,
    excludedInactiveCount,
    rawPeriodStaffCount,
    hasOsData,
    hasDisburseData,
    hasMemberData,
    hasClientData,
    hasTpkData,
    hasParSelesaiData,
    hasMonitoringData,
    hasPortfolioPillar,
  } = useMemo<{
    allScoredEntries: KlasemenStaffEntry[];
    excludedInactiveCount: number;
    rawPeriodStaffCount: number;
    hasOsData: boolean;
    hasDisburseData: boolean;
    hasMemberData: boolean;
    hasClientData: boolean;
    hasTpkData: boolean;
    hasParSelesaiData: boolean;
    hasMonitoringData: boolean;
    hasPortfolioPillar: boolean;
  }>(() => {
    const isTahunan = period === 'TAHUNAN';
    const sheetName =
      (sourceSheetName || '').trim() || (isTahunan ? 'SPL' : 'BULANAN');

    let finalExtracted: Array<{
      id: string;
      nama: string;
      poin: number;
      delinkuensi: number;
      netAnggota: number;
      parBaru: number;
      osBerkurang: number;
      targetPar: number;
      targetAgt: number;
      outstanding: number;
      outstandingBermasalah: number;
      jumlahMember: number;
      jumlahClient: number;
      disburse: number;
      disburseSpl: number;
      disburseDetail: number;
      disburseCount: number;
      disburseSource: 'DETAIL' | 'SPL' | 'BULANAN' | 'NONE';
      osPokokTpk: number;
      tpkCount: number;
      nonUmum: number;
      parSelesai: number;
      parRatioPct: number;
      tpkRatioPct: number;
      clientActiveRatioPct: number;
      disburseToOsPct: number;
      monitoringCount: number;
      isCurrentUser: boolean;
    }> = [];

    if (isTahunan) {
      // MODE TAHUNAN: sumber tunggal dari sheet SPL pada file Progres Tahunan
      // (diperkaya dengan metrik Poin, OS Perubahan, Net Anggota, TPK, PAR Selesai, Monitoring dari REKAP STAF file Tahunan yang sama).
      // Jika sheet SPL file Tahunan belum ada / kosong -> tampilkan keadaan kosong tanpa fallback file bulanan.
      if (splMetricsLookup.entries.length > 0) {
        finalExtracted = splMetricsLookup.entries.map((spl, idx) => {
          const rekap = annualRekapStafLookup.resolve(spl.rawName);
          const poin = rekap?.poin ?? 0;
          const delinkuensi = rekap?.delinkuensi ?? 0;
          const netAnggota = rekap?.netAnggota ?? 0;
          const parBaru = rekap?.parBaru ?? 0;
          const osBerkurang = rekap?.osBerkurang ?? 0;
          const parSelesai = rekap?.parSelesai ?? 0;
          const nonUmum = rekap?.nonUmum ?? 0;
          const tpkCount = rekap?.tpkCount ?? 0;
          const osPokokTpk = rekap?.osPokokTpk ?? 0;
          const monitoringCount = rekap?.monitoringCount ?? 0;

          const outstanding = spl.outstanding;
          const outstandingBermasalah = spl.outstandingBermasalah;
          const jumlahMember = spl.jumlahMember;
          const jumlahClient = spl.jumlahClient;
          const disburseSpl = spl.disburseSpl;
          const disburse = disburseSpl;
          const disburseSource: 'DETAIL' | 'SPL' | 'BULANAN' | 'NONE' =
            disburseSpl > 0 ? 'SPL' : 'NONE';

          const parRatioPct =
            outstanding > 0
              ? (outstandingBermasalah / outstanding) * 100
              : spl.parPct;
          const tpkRatioPct =
            outstanding > 0 && osPokokTpk > 0
              ? (osPokokTpk / outstanding) * 100
              : 0;
          const clientActiveRatioPct =
            jumlahMember > 0 && jumlahClient > 0
              ? Math.min(100, (jumlahClient / jumlahMember) * 100)
              : 0;
          const disburseToOsPct =
            outstanding > 0 && disburse > 0
              ? (disburse / outstanding) * 100
              : 0;
          const isCurrentUser = isStaffRestricted
            ? sessionFilter.matches(spl.rawName)
            : false;

          return {
            id: `ANNUAL_SPL_${idx}_${spl.rawName.toUpperCase()}`,
            nama: spl.rawName,
            poin,
            delinkuensi,
            netAnggota,
            parBaru,
            osBerkurang,
            targetPar: 0,
            targetAgt: 0,
            outstanding,
            outstandingBermasalah,
            jumlahMember,
            jumlahClient,
            disburse,
            disburseSpl,
            disburseDetail: 0,
            disburseCount: 0,
            disburseSource,
            osPokokTpk,
            tpkCount,
            nonUmum,
            parSelesai,
            parRatioPct,
            tpkRatioPct,
            clientActiveRatioPct,
            disburseToOsPct,
            monitoringCount,
            isCurrentUser,
          };
        });
      }
    } else {
      // MODE BULANAN: 100% metrik capaian bulan berjalan khusus dari sheet BULANAN aktif
      // (dari akhir bulan sebelumnya ke bulan ini, tanpa mencampur saldo akumulatif Tahunan/SPL)
      const activeCfg = effectiveBulananConfig;
      const rawRows = getSheetRowsCaseInsensitive(sheets, sheetName);
      const { headerCells, dataRows } = extractRekapSheetData(
        rawRows,
        period,
        activeCfg
      );

      finalExtracted = dataRows
        .map((r, idx) => {
          const nama = String(
            getRekapCellByCol(
              r,
              activeCfg.namaStaf,
              DEFAULT_REKAP_SHEET_CONFIG.namaStaf
            ) ?? ''
          )
            .replace(/\s+/g, ' ')
            .trim();

          if (!nama || isSummaryRow(nama)) return null;

          const poin = parseNumericValue(
            getRekapCellByCol(
              r,
              activeCfg.totalPoin,
              DEFAULT_REKAP_SHEET_CONFIG.totalPoin
            )
          );
          const delinkuensi = parseNumericValue(
            getRekapCellByCol(
              r,
              activeCfg.osPerubahan,
              DEFAULT_REKAP_SHEET_CONFIG.osPerubahan
            )
          );
          const netAnggota = parseNumericValue(
            getRekapCellByCol(
              r,
              activeCfg.netAnggota,
              DEFAULT_REKAP_SHEET_CONFIG.netAnggota
            )
          );
          const osPokokTpk = parseNumericValue(
            getRekapCellByCol(
              r,
              activeCfg.osPokokTpk,
              DEFAULT_REKAP_SHEET_CONFIG.osPokokTpk
            )
          );
          const parSelesai = parseNumericValue(
            getRekapCellByCol(
              r,
              activeCfg.parSelesai,
              DEFAULT_REKAP_SHEET_CONFIG.parSelesai
            )
          );
          const isCurrentUser = isStaffRestricted
            ? sessionFilter.matches(nama)
            : false;

          const parBaru = parseNumericValue(
            getBulananSheetValue(
              r,
              headerCells,
              ['PAR BARU'],
              [DEFAULT_BULANAN_COLUMNS.parBaru]
            )
          );
          const osBerkurang = parseNumericValue(
            getBulananSheetValue(
              r,
              headerCells,
              ['OS BERKURANG'],
              [DEFAULT_BULANAN_COLUMNS.osBerkurang]
            )
          );
          const nonUmum = parseNumericValue(
            getBulananSheetValue(
              r,
              headerCells,
              ['NON UMUM'],
              [DEFAULT_BULANAN_COLUMNS.nonUmum]
            )
          );
          const tpkCount = parseNumericValue(
            getBulananSheetValue(
              r,
              headerCells,
              ['TPK', 'JML TPK', 'JUMLAH TPK'],
              [DEFAULT_BULANAN_COLUMNS.tpk]
            )
          );
          const monitoringCount = parseNumericValue(
            getBulananSheetValue(
              r,
              headerCells,
              ['JUMLAH MONITORING', 'MONITORING'],
              [DEFAULT_BULANAN_COLUMNS.jumlahMonitoring]
            )
          );

          return {
            id: `${sheetName}_${idx}_${nama.toUpperCase()}`,
            nama,
            poin,
            delinkuensi,
            netAnggota,
            parBaru,
            osBerkurang,
            targetPar: 0,
            targetAgt: 0,
            outstanding: 0,
            outstandingBermasalah: 0,
            jumlahMember: 0,
            jumlahClient: 0,
            disburse: 0,
            disburseSpl: 0,
            disburseDetail: 0,
            disburseCount: 0,
            disburseSource: 'NONE' as 'DETAIL' | 'SPL' | 'BULANAN' | 'NONE',
            osPokokTpk,
            tpkCount,
            nonUmum,
            parSelesai,
            parRatioPct: 0,
            tpkRatioPct: 0,
            clientActiveRatioPct: 0,
            disburseToOsPct: 0,
            monitoringCount,
            isCurrentUser,
          };
        })
        .filter((item): item is NonNullable<typeof item> => item !== null);
    }

    const rawCount = finalExtracted.length;
    if (rawCount === 0) {
      return {
        allScoredEntries: [],
        excludedInactiveCount: 0,
        rawPeriodStaffCount: 0,
        hasOsData: false,
        hasDisburseData: false,
        hasMemberData: false,
        hasClientData: false,
        hasTpkData: false,
        hasParSelesaiData: false,
        hasMonitoringData: false,
        hasPortfolioPillar: false,
      };
    }

    // Khusus mode TAHUNAN: tampilkan hanya staf yang masih aktif / terdaftar & login
    // (kecualikan staf lama/non-aktif agar klasemen tahunan akurat)
    let parsed = finalExtracted;
    if (isTahunan) {
      if (activeLoggedInStaff.length > 0) {
        parsed = finalExtracted.filter(
          (item) =>
            activeLoggedInStaff.some((st) =>
              matchesActiveStaffAccount(item.nama, st)
            ) || (isStaffRestricted && item.isCurrentUser)
        );
      } else if (activeBulananStaffNames.length > 0) {
        const matchedFromBulanan = finalExtracted.filter((item) => {
          const normRow = normalizeStaffName(item.nama);
          return (
            activeBulananStaffNames.some((bn) =>
              matchesStaffFilter(normRow, bn)
            ) || (isStaffRestricted && item.isCurrentUser)
          );
        });
        if (matchedFromBulanan.length > 0) {
          parsed = matchedFromBulanan;
        }
      }
    }

    const excludedCount = Math.max(0, rawCount - parsed.length);
    if (parsed.length === 0) {
      return {
        allScoredEntries: [],
        excludedInactiveCount: excludedCount,
        rawPeriodStaffCount: rawCount,
        hasOsData: false,
        hasDisburseData: false,
        hasMemberData: false,
        hasClientData: false,
        hasTpkData: false,
        hasParSelesaiData: false,
        hasMonitoringData: false,
        hasPortfolioPillar: false,
      };
    }

    // Cek ketersediaan masing-masing dimensi data pada periode aktif agar pembobotan adil & adaptif
    const periodHasOsData = isTahunan && parsed.some((p) => p.outstanding > 0);
    const periodHasOsParData =
      isTahunan &&
      parsed.some((p) => p.outstandingBermasalah > 0 || p.parRatioPct > 0);
    const periodHasTpkData = parsed.some((p) => p.osPokokTpk > 0);
    const periodHasParSelesaiData = parsed.some((p) => p.parSelesai > 0);
    const periodHasMonitoringData = parsed.some((p) => p.monitoringCount > 0);
    const periodHasDisburseData =
      isTahunan && parsed.some((p) => p.disburse > 0);
    const periodHasMemberData =
      isTahunan && parsed.some((p) => p.jumlahMember > 0);
    const periodHasClientData =
      isTahunan && parsed.some((p) => p.jumlahClient > 0);
    const periodHasPortfolioPillar = isTahunan
      ? periodHasOsData || periodHasDisburseData
      : periodHasTpkData || periodHasMonitoringData;

    const minPoin = Math.min(...parsed.map((p) => p.poin));
    const maxPoin = Math.max(...parsed.map((p) => p.poin));
    const minDel = Math.min(...parsed.map((p) => p.delinkuensi));
    const maxDel = Math.max(...parsed.map((p) => p.delinkuensi));
    const minParSelesai = Math.min(...parsed.map((p) => p.parSelesai));
    const maxParSelesai = Math.max(...parsed.map((p) => p.parSelesai));
    const minNet = Math.min(...parsed.map((p) => p.netAnggota));
    const maxNet = Math.max(...parsed.map((p) => p.netAnggota));
    const minTpk = Math.min(...parsed.map((p) => p.osPokokTpk));
    const maxTpk = Math.max(...parsed.map((p) => p.osPokokTpk));
    const minMon = Math.min(...parsed.map((p) => p.monitoringCount));
    const maxMon = Math.max(...parsed.map((p) => p.monitoringCount));
    const minOs = Math.min(...parsed.map((p) => p.outstanding));
    const maxOs = Math.max(...parsed.map((p) => p.outstanding));
    const minOsPar = Math.min(...parsed.map((p) => p.outstandingBermasalah));
    const maxOsPar = Math.max(...parsed.map((p) => p.outstandingBermasalah));
    const minParRatio = Math.min(...parsed.map((p) => p.parRatioPct));
    const maxParRatio = Math.max(...parsed.map((p) => p.parRatioPct));
    const minTpkRatio = Math.min(...parsed.map((p) => p.tpkRatioPct));
    const maxTpkRatio = Math.max(...parsed.map((p) => p.tpkRatioPct));
    const minDisb = Math.min(...parsed.map((p) => p.disburse));
    const maxDisb = Math.max(...parsed.map((p) => p.disburse));
    const minDisbRatio = Math.min(...parsed.map((p) => p.disburseToOsPct));
    const maxDisbRatio = Math.max(...parsed.map((p) => p.disburseToOsPct));
    const minMember = Math.min(...parsed.map((p) => p.jumlahMember));
    const maxMember = Math.max(...parsed.map((p) => p.jumlahMember));
    const minClient = Math.min(...parsed.map((p) => p.jumlahClient));
    const maxClient = Math.max(...parsed.map((p) => p.jumlahClient));
    const minClientRatio = Math.min(
      ...parsed.map((p) => p.clientActiveRatioPct)
    );
    const maxClientRatio = Math.max(
      ...parsed.map((p) => p.clientActiveRatioPct)
    );

    const withScores: KlasemenStaffEntry[] = parsed.map((item) => {
      // 1. Pilar Poin Kinerja (lebih tinggi lebih baik)
      const poinScoreRaw = normalizeHigherBetter(item.poin, minPoin, maxPoin);

      // 2. Pilar Kendali Delinquency / OS Perubahan (negatif/turun lebih baik, positif/naik perlu perhatian)
      const rawDelNorm = normalizeLowerBetter(item.delinkuensi, minDel, maxDel);
      const delinkuensiScoreRaw =
        item.delinkuensi > 0
          ? Math.min(55, rawDelNorm * 0.72)
          : item.delinkuensi < 0
          ? Math.min(100, rawDelNorm * 0.85 + 15)
          : Math.min(88, Math.max(55, rawDelNorm));

      // 3. Pilar Pertumbuhan Net Anggota (positif/naik lebih baik)
      const rawNetNorm = normalizeHigherBetter(
        item.netAnggota,
        minNet,
        maxNet,
        55
      );
      const netAnggotaScoreRaw =
        item.netAnggota < 0
          ? Math.min(52, rawNetNorm * 0.72)
          : item.netAnggota > 0
          ? Math.min(100, rawNetNorm * 0.88 + 12)
          : Math.min(72, Math.max(45, rawNetNorm));

      let parQualityScoreRaw = delinkuensiScoreRaw;
      let portfolioDisburseScoreRaw = 0;
      let memberClientScoreRaw = netAnggotaScoreRaw;
      let gabunganScore = 0;

      if (!isTahunan) {
        // SCORING KHUSUS BULANAN (murni metrik periode bulan berjalan dari sheet BULANAN)
        // Pilar PAR Bulanan: OS Perubahan (70%) + PAR Selesai (30% jika ada)
        if (periodHasParSelesaiData) {
          const parSelesaiSub = normalizeHigherBetter(
            item.parSelesai,
            minParSelesai,
            maxParSelesai,
            50
          );
          parQualityScoreRaw = delinkuensiScoreRaw * 0.7 + parSelesaiSub * 0.3;
        }

        // Pilar Realisasi OS Pokok TPK & Monitoring Bulanan (lebih tinggi lebih baik)
        const tpkScore = periodHasTpkData
          ? normalizeHigherBetter(item.osPokokTpk, minTpk, maxTpk, 50)
          : 0;
        const monScore = periodHasMonitoringData
          ? normalizeHigherBetter(item.monitoringCount, minMon, maxMon, 50)
          : 0;

        if (periodHasTpkData && periodHasMonitoringData) {
          portfolioDisburseScoreRaw = tpkScore * 0.75 + monScore * 0.25;
        } else if (periodHasTpkData) {
          portfolioDisburseScoreRaw = tpkScore;
        } else if (periodHasMonitoringData) {
          portfolioDisburseScoreRaw = monScore;
        }

        // Bobot adil Bulanan: Poin 30% + Kendali Delinquency/PAR 30% + Net Anggota 25% + Realisasi TPK/Monitoring 15%
        const wPoin = 0.3;
        const wPar = 0.3;
        const wMember = 0.25;
        const wTpk = periodHasPortfolioPillar ? 0.15 : 0;
        const totalWeight = wPoin + wPar + wMember + wTpk;

        gabunganScore = Number(
          (
            (poinScoreRaw * wPoin +
              parQualityScoreRaw * wPar +
              memberClientScoreRaw * wMember +
              portfolioDisburseScoreRaw * wTpk) /
            totalWeight
          ).toFixed(1)
        );
      } else {
        // SCORING KHUSUS TAHUNAN (sheet TAHUNAN + SPL + Detail Pencairan)
        if (periodHasOsParData) {
          const parRatioRel = normalizeLowerBetter(
            item.parRatioPct,
            minParRatio,
            maxParRatio,
            95
          );
          const parRatioAbs = Math.max(
            0,
            Math.min(100, 100 - item.parRatioPct * 12)
          );
          const parRatioSub = parRatioRel * 0.55 + parRatioAbs * 0.45;
          const absOsParSub = normalizeLowerBetter(
            item.outstandingBermasalah,
            minOsPar,
            maxOsPar,
            95
          );
          const osParLevelSub = parRatioSub * 0.65 + absOsParSub * 0.35;

          if (periodHasTpkData && periodHasOsData) {
            const tpkScaleSub = normalizeHigherBetter(
              item.tpkRatioPct,
              minTpkRatio,
              maxTpkRatio,
              50
            );
            parQualityScoreRaw =
              osParLevelSub * 0.5 +
              delinkuensiScoreRaw * 0.4 +
              tpkScaleSub * 0.1;
          } else {
            parQualityScoreRaw =
              osParLevelSub * 0.55 + delinkuensiScoreRaw * 0.45;
          }
        }

        const osScore = periodHasOsData
          ? normalizeHigherBetter(item.outstanding, minOs, maxOs)
          : 0;
        const disbNominalScore = periodHasDisburseData
          ? normalizeHigherBetter(item.disburse, minDisb, maxDisb)
          : 0;
        const disbRatioScore =
          periodHasDisburseData && periodHasOsData
            ? normalizeHigherBetter(
                item.disburseToOsPct,
                minDisbRatio,
                maxDisbRatio
              )
            : disbNominalScore;
        const disburseScore = disbNominalScore * 0.75 + disbRatioScore * 0.25;

        if (periodHasOsData && periodHasDisburseData) {
          portfolioDisburseScoreRaw = osScore * 0.5 + disburseScore * 0.5;
        } else if (periodHasOsData) {
          portfolioDisburseScoreRaw = osScore;
        } else if (periodHasDisburseData) {
          portfolioDisburseScoreRaw = disburseScore;
        }

        if (periodHasMemberData || periodHasClientData) {
          const memberSub = periodHasMemberData
            ? normalizeHigherBetter(item.jumlahMember, minMember, maxMember)
            : netAnggotaScoreRaw;
          const clientNominalSub = periodHasClientData
            ? normalizeHigherBetter(item.jumlahClient, minClient, maxClient)
            : memberSub;
          const clientActiveSub =
            periodHasClientData && periodHasMemberData
              ? normalizeHigherBetter(
                  item.clientActiveRatioPct,
                  minClientRatio,
                  maxClientRatio
                )
              : clientNominalSub;
          const clientSub = clientNominalSub * 0.75 + clientActiveSub * 0.25;

          if (periodHasMemberData && periodHasClientData) {
            memberClientScoreRaw =
              netAnggotaScoreRaw * 0.45 + memberSub * 0.3 + clientSub * 0.25;
          } else if (periodHasMemberData) {
            memberClientScoreRaw = netAnggotaScoreRaw * 0.6 + memberSub * 0.4;
          } else {
            memberClientScoreRaw = netAnggotaScoreRaw * 0.6 + clientSub * 0.4;
          }
        }

        const wPoin = 0.25;
        const wPar = 0.3;
        const wPortfolio = periodHasPortfolioPillar ? 0.2 : 0;
        const wMemberClient = 0.25;
        const totalWeight = wPoin + wPar + wPortfolio + wMemberClient;

        gabunganScore = Number(
          (
            (poinScoreRaw * wPoin +
              parQualityScoreRaw * wPar +
              portfolioDisburseScoreRaw * wPortfolio +
              memberClientScoreRaw * wMemberClient) /
            totalWeight
          ).toFixed(1)
        );
      }

      return {
        ...item,
        poinScore: Math.round(poinScoreRaw),
        delinkuensiScore: Math.round(delinkuensiScoreRaw),
        parQualityScore: Math.round(parQualityScoreRaw),
        portfolioDisburseScore: Math.round(portfolioDisburseScoreRaw),
        memberClientScore: Math.round(memberClientScoreRaw),
        gabunganScore,
        status: 'Aktif',
        rankGabungan: 1,
        rankPoin: 1,
        rankDelinkuensi: 1,
        rankNetAnggota: 1,
        rankTpk: 1,
        rankOutstanding: 1,
        rankDisburse: 1,
      };
    });

    const byGabungan = sortEntriesByMetric(withScores, 'GABUNGAN');
    byGabungan.forEach((item, idx) => {
      item.rankGabungan = idx + 1;
    });

    const byPoin = sortEntriesByMetric(withScores, 'POIN');
    byPoin.forEach((item, idx) => {
      item.rankPoin = idx + 1;
    });

    const byDelinkuensi = sortEntriesByMetric(withScores, 'DELINKUENSI');
    byDelinkuensi.forEach((item, idx) => {
      item.rankDelinkuensi = idx + 1;
    });

    const byNetAnggota = sortEntriesByMetric(withScores, 'NET_ANGGOTA');
    byNetAnggota.forEach((item, idx) => {
      item.rankNetAnggota = idx + 1;
    });

    const byTpk = sortEntriesByMetric(withScores, 'TPK');
    byTpk.forEach((item, idx) => {
      item.rankTpk = idx + 1;
    });

    const byOutstanding = sortEntriesByMetric(withScores, 'OUTSTANDING');
    byOutstanding.forEach((item, idx) => {
      item.rankOutstanding = idx + 1;
    });

    const byDisburse = sortEntriesByMetric(withScores, 'DISBURSE');
    byDisburse.forEach((item, idx) => {
      item.rankDisburse = idx + 1;
    });

    byGabungan.forEach((item) => {
      item.status = classifyStatus(
        period,
        item.gabunganScore,
        item.delinkuensi,
        item.parRatioPct,
        item.netAnggota,
        item.disburse,
        item.poin,
        item.osPokokTpk,
        item.rankGabungan,
        byGabungan.length
      );
    });

    return {
      allScoredEntries: byGabungan,
      excludedInactiveCount: excludedCount,
      rawPeriodStaffCount: rawCount,
      hasOsData: periodHasOsData,
      hasDisburseData: periodHasDisburseData,
      hasMemberData: periodHasMemberData,
      hasClientData: periodHasClientData,
      hasTpkData: periodHasTpkData,
      hasParSelesaiData: periodHasParSelesaiData,
      hasMonitoringData: periodHasMonitoringData,
      hasPortfolioPillar: periodHasPortfolioPillar,
    };
  }, [
    sheets,
    period,
    sourceSheetName,
    effectiveBulananConfig,
    splMetricsLookup,
    annualRekapStafLookup,
    activeLoggedInStaff,
    activeBulananStaffNames,
    isStaffRestricted,
    sessionFilter,
  ]);

  const buildPopupFallback = useCallback(
    (entry: KlasemenStaffEntry): KlasemenStaffPopupFallback => ({
      period,
      nama: entry.nama,
      poin: entry.poin,
      delinkuensi: entry.delinkuensi,
      netAnggota: entry.netAnggota,
      parBaru: entry.parBaru,
      osBerkurang: entry.osBerkurang,
      parSelesai: entry.parSelesai,
      osPokokTpk: entry.osPokokTpk,
      tpkCount: entry.tpkCount,
      nonUmum: entry.nonUmum,
      outstanding: entry.outstanding,
      outstandingBermasalah: entry.outstandingBermasalah,
      parRatioPct: entry.parRatioPct,
      disburse: entry.disburse,
      jumlahMember: entry.jumlahMember,
      jumlahClient: entry.jumlahClient,
      monitoringCount: entry.monitoringCount,
      targetPar: entry.targetPar,
      targetAgt: entry.targetAgt,
      gabunganScore: entry.gabunganScore,
      poinScore: entry.poinScore,
      parQualityScore: entry.parQualityScore,
      portfolioDisburseScore: entry.portfolioDisburseScore,
      memberClientScore: entry.memberClientScore,
      status: entry.status,
      rankGabungan: entry.rankGabungan,
      rankPoin: entry.rankPoin,
      rankDelinkuensi: entry.rankDelinkuensi,
      rankNetAnggota: entry.rankNetAnggota,
      rankTpk: entry.rankTpk,
      rankOutstanding: entry.rankOutstanding,
      rankDisburse: entry.rankDisburse,
      totalStaff: allScoredEntries.length,
    }),
    [period, allScoredEntries.length]
  );

  const availableFilterTabs = useMemo(() => {
    if (period === 'TAHUNAN') {
      return FILTER_TABS.filter((tab) => tab.id !== 'TPK');
    }
    return FILTER_TABS.filter((tab) => {
      if (tab.id === 'OUTSTANDING' || tab.id === 'DISBURSE') return false;
      if (tab.id === 'TPK') return hasTpkData;
      return true;
    });
  }, [period, hasTpkData]);

  const sortedAll = useMemo(
    () => sortEntriesByMetric(allScoredEntries, activeFilter),
    [allScoredEntries, activeFilter]
  );

  const visibleTableRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return sortedAll;
    return sortedAll.filter((item) => item.nama.toLowerCase().includes(q));
  }, [sortedAll, searchQuery]);

  const statusCounts = useMemo(() => {
    const counts: Record<KlasemenStatusTier, number> = {
      Unggul: 0,
      Stabil: 0,
      Aktif: 0,
      Pantau: 0,
      Fokus: 0,
    };
    allScoredEntries.forEach((e) => {
      counts[e.status] += 1;
    });
    return counts;
  }, [allScoredEntries]);

  const branchTotals = useMemo(() => {
    const totalPoin = allScoredEntries.reduce((s, r) => s + r.poin, 0);
    const totalDelinkuensi = allScoredEntries.reduce(
      (s, r) => s + r.delinkuensi,
      0
    );
    const totalNetAnggota = allScoredEntries.reduce(
      (s, r) => s + r.netAnggota,
      0
    );
    const totalParSelesai = allScoredEntries.reduce(
      (s, r) => s + r.parSelesai,
      0
    );
    const totalTpkCount = allScoredEntries.reduce((s, r) => s + r.tpkCount, 0);
    const totalMonitoringCount = allScoredEntries.reduce(
      (s, r) => s + r.monitoringCount,
      0
    );
    const totalOutstanding = allScoredEntries.reduce(
      (s, r) => s + r.outstanding,
      0
    );
    const totalOutstandingBermasalah = allScoredEntries.reduce(
      (s, r) => s + r.outstandingBermasalah,
      0
    );
    const totalMember = allScoredEntries.reduce(
      (s, r) => s + r.jumlahMember,
      0
    );
    const totalClient = allScoredEntries.reduce(
      (s, r) => s + r.jumlahClient,
      0
    );
    const totalDisburse = allScoredEntries.reduce((s, r) => s + r.disburse, 0);
    const totalOsPokokTpk = allScoredEntries.reduce(
      (s, r) => s + r.osPokokTpk,
      0
    );
    const branchParRatioPct =
      totalOutstanding > 0
        ? (totalOutstandingBermasalah / totalOutstanding) * 100
        : 0;
    const count = allScoredEntries.length;
    const avgScore =
      count > 0
        ? Number(
            (
              allScoredEntries.reduce((s, r) => s + r.gabunganScore, 0) / count
            ).toFixed(1)
          )
        : 0;
    const avgPoinScore =
      count > 0
        ? Math.round(
            allScoredEntries.reduce((s, r) => s + r.poinScore, 0) / count
          )
        : 0;
    const avgParQualityScore =
      count > 0
        ? Math.round(
            allScoredEntries.reduce((s, r) => s + r.parQualityScore, 0) / count
          )
        : 0;
    const avgPortfolioDisburseScore =
      count > 0
        ? Math.round(
            allScoredEntries.reduce((s, r) => s + r.portfolioDisburseScore, 0) /
              count
          )
        : 0;
    const avgMemberClientScore =
      count > 0
        ? Math.round(
            allScoredEntries.reduce((s, r) => s + r.memberClientScore, 0) /
              count
          )
        : 0;
    return {
      totalPoin,
      totalDelinkuensi,
      totalNetAnggota,
      totalParSelesai,
      totalTpkCount,
      totalMonitoringCount,
      totalOutstanding,
      totalOutstandingBermasalah,
      totalMember,
      totalClient,
      totalDisburse,
      totalOsPokokTpk,
      branchParRatioPct,
      avgScore,
      avgPoinScore,
      avgParQualityScore,
      avgPortfolioDisburseScore,
      avgMemberClientScore,
    };
  }, [allScoredEntries]);

  // Smooth FLIP row reordering animation when switching activeFilter
  const rowRefs = useRef<Record<string, HTMLTableRowElement | null>>({});
  const prevTopsRef = useRef<Record<string, number>>({});

  useLayoutEffect(() => {
    if (isStaffRestricted) return;
    const prefersReduced =
      typeof window !== 'undefined' &&
      window.matchMedia &&
      window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (prefersReduced) return;

    const nextTops: Record<string, number> = {};
    visibleTableRows.forEach((row) => {
      const el = rowRefs.current[row.id];
      if (!el) return;
      const rect = el.getBoundingClientRect();
      nextTops[row.id] = rect.top;
      const prevTop = prevTopsRef.current[row.id];
      if (prevTop !== undefined) {
        const deltaY = prevTop - rect.top;
        if (Math.abs(deltaY) > 1 && Math.abs(deltaY) < 900) {
          el.style.transition = 'none';
          el.style.transform = `translateY(${deltaY}px)`;
          requestAnimationFrame(() => {
            el.style.transition =
              'transform 340ms cubic-bezier(0.16, 1, 0.3, 1)';
            el.style.transform = 'translateY(0)';
          });
        }
      }
    });
    prevTopsRef.current = nextTops;
  }, [visibleTableRows, activeFilter, isStaffRestricted]);

  // Reset expanded row, filter & FLIP cache when switching Bulanan <-> Tahunan
  useEffect(() => {
    prevTopsRef.current = {};
    setExpandedStaffId(null);
    setIsDetailTableOpen(false);
    setActiveFilter('GABUNGAN');
  }, [period]);

  // Pastikan activeFilter selalu valid terhadap tab yang tersedia pada periode aktif
  useEffect(() => {
    if (!availableFilterTabs.some((t) => t.id === activeFilter)) {
      setActiveFilter('GABUNGAN');
    }
  }, [availableFilterTabs, activeFilter]);

  // Reset expanded row if filtered out
  useEffect(() => {
    if (
      expandedStaffId &&
      !visibleTableRows.some((r) => r.id === expandedStaffId)
    ) {
      setExpandedStaffId(null);
    }
  }, [expandedStaffId, visibleTableRows]);

  const activeFilterMeta =
    availableFilterTabs.find((t) => t.id === activeFilter) ||
    availableFilterTabs[0] ||
    FILTER_TABS[0];
  const activeFilterSubtitle = getFilterSubtitle(activeFilter, period);
  const isTahunanPeriod = period === 'TAHUNAN';
  const periodLabel = isTahunanPeriod ? 'Tahunan' : 'Bulanan';
  const showDisburseSlot = isTahunanPeriod || hasDisburseData;

  // Empty state when no BULANAN / TAHUNAN data or no active logged-in staff matched
  if (allScoredEntries.length === 0) {
    const filteredOutAllTahunan =
      isTahunanPeriod && rawPeriodStaffCount > 0 && excludedInactiveCount > 0;
    return (
      <div className="animate-klasemen bg-white rounded-2xl border border-slate-200 p-6 sm:p-10 text-center space-y-4">
        <div className="w-12 h-12 mx-auto rounded-xl bg-teal-50 text-[#0f5c63] flex items-center justify-center">
          <Trophy className="w-6 h-6" />
        </div>
        <div className="space-y-1.5">
          <h2 className="text-base sm:text-lg font-extrabold text-slate-900">
            {filteredOutAllTahunan
              ? 'Belum Ada Staf Aktif pada Klasemen Tahunan'
              : `Klasemen ${periodLabel} Belum Tersedia`}
          </h2>
          <p className="text-xs sm:text-sm text-slate-500 max-w-md mx-auto leading-relaxed">
            {filteredOutAllTahunan
              ? `Sheet SPL pada file Progres Tahunan memiliki ${rawPeriodStaffCount} nama staf, namun belum ada yang cocok dengan daftar staf aktif yang sudah terdaftar dan login.`
              : isTahunanPeriod
              ? annualProgressData?.fileName
                ? `Sheet SPL pada file Progres Tahunan (${annualProgressData.fileName}) belum ditemukan atau belum berisi data staf. Pastikan file Progres Tahunan memiliki sheet SPL lalu unggah ulang pada menu Pengaturan → Upload Data.`
                : 'File Progres Tahunan (sheet SPL) belum diunggah. Unggah file Progres Tahunan pada menu Pengaturan → Upload Data → Progres Tahunan untuk menampilkan Klasemen Tahunan.'
              : 'Data Ringkasan Capaian (sheet BULANAN) belum ditemukan. Unggah file Excel laporan cabang pada menu Pengaturan untuk menampilkan peringkat klasemen staf.'}
          </p>
        </div>
      </div>
    );
  }

  // =========================================================================
  // VIEW B: RESTRICTED STAFF MODE (NO FULL ACCESS) — PERSONAL FOCUS & CONTEXT
  // =========================================================================
  if (isStaffRestricted) {
    const myIndex = sortedAll.findIndex((item) => item.isCurrentUser);
    const myEntry = myIndex >= 0 ? sortedAll[myIndex] : null;
    const totalStaff = sortedAll.length;

    if (!myEntry) {
      return (
        <div className="animate-klasemen bg-white rounded-2xl border border-slate-200 p-6 sm:p-8 text-center space-y-4">
          <div className="w-12 h-12 mx-auto rounded-xl bg-teal-50 text-[#0f5c63] flex items-center justify-center">
            <UserCheck className="w-6 h-6" />
          </div>
          <div className="space-y-1.5">
            <h2 className="text-base sm:text-lg font-extrabold text-slate-900">
              Data Klasemen {periodLabel} Anda Belum Ditemukan
            </h2>
            <p className="text-xs sm:text-sm text-slate-500 max-w-md mx-auto leading-relaxed">
              Nama akun{' '}
              <strong className="text-slate-800">
                {sessionFilter.displayName || profile.name}
              </strong>{' '}
              belum tercatat pada{' '}
              {isTahunanPeriod
                ? 'sheet SPL (file Progres Tahunan)'
                : 'sheet BULANAN'}{' '}
              aktif. Hubungi Manajer Cabang jika ada perbedaan penulisan nama.
            </p>
          </div>
        </div>
      );
    }

    const myRank = myIndex + 1;
    const aboveEntry = myIndex > 0 ? sortedAll[myIndex - 1] : null;
    const belowEntry =
      myIndex < sortedAll.length - 1 ? sortedAll[myIndex + 1] : null;
    const statusMeta = getStatusBadgeStyle(myEntry.status);
    const StatusIcon = statusMeta.icon;

    // Build gap progress toward rank above (or lead margin if Rank #1)
    const gapInfo = (() => {
      if (!aboveEntry) {
        if (!belowEntry) {
          return {
            title: 'Posisi Puncak Cabang',
            headline: 'Anda berada di Peringkat #1',
            detail: isTahunanPeriod
              ? 'Pertahankan konsistensi Poin, kendali OS Bermasalah, Disburse, dan pertumbuhan anggota Anda.'
              : 'Pertahankan konsistensi Poin, kendali OS Perubahan, Net Anggota, dan realisasi OS TPK bulan ini.',
            progressPct: 100,
            isTop: true,
          };
        }
        if (activeFilter === 'POIN') {
          const lead = Math.max(0, myEntry.poin - belowEntry.poin);
          return {
            title: 'Memimpin Kategori Poin',
            headline: `Unggul +${formatNumberID(lead)} Poin di Peringkat #1`,
            detail: 'Jaga konsistensi poin Anda agar tetap berada di posisi teratas.',
            progressPct: 100,
            isTop: true,
          };
        }
        if (activeFilter === 'DELINKUENSI') {
          const lead = Math.max(
            0,
            myEntry.parQualityScore - belowEntry.parQualityScore
          );
          return {
            title: isTahunanPeriod
              ? 'Memimpin Kualitas & Kendali PAR'
              : 'Memimpin Kendali OS Perubahan',
            headline: `Unggul +${formatNumberID(lead)} skor PAR di Peringkat #1`,
            detail: isTahunanPeriod
              ? `Rasio OS Bermasalah Anda ${formatNumberID(myEntry.parRatioPct, 2)}% — terbaik di cabang pada periode ini.`
              : `OS Perubahan bulan ini ${formatSignedRp(myEntry.delinkuensi)}${hasParSelesaiData ? ` dengan ${formatNumberID(myEntry.parSelesai)} PAR selesai` : ''} — terbaik di cabang.`,
            progressPct: 100,
            isTop: true,
          };
        }
        if (activeFilter === 'NET_ANGGOTA') {
          const lead = Math.max(0, myEntry.netAnggota - belowEntry.netAnggota);
          return {
            title: isTahunanPeriod
              ? 'Memimpin Kategori Anggota & Klien'
              : 'Memimpin Kategori Net Anggota',
            headline: `Unggul +${formatNumberID(lead)} Agt di Peringkat #1`,
            detail: isTahunanPeriod
              ? 'Pertumbuhan anggota bersih dan basis member Anda memimpin cabang.'
              : 'Pertumbuhan Net Anggota bulan berjalan Anda memimpin cabang.',
            progressPct: 100,
            isTop: true,
          };
        }
        if (activeFilter === 'TPK') {
          const lead = Math.max(0, myEntry.osPokokTpk - belowEntry.osPokokTpk);
          return {
            title: 'Memimpin Kategori OS Pokok TPK',
            headline: `Unggul ${formatCompactRpUnsigned(lead)} di Peringkat #1`,
            detail: 'Realisasi OS Pokok TPK bulan berjalan Anda memimpin klasemen cabang.',
            progressPct: 100,
            isTop: true,
          };
        }
        if (activeFilter === 'OUTSTANDING') {
          const lead = Math.max(0, myEntry.outstanding - belowEntry.outstanding);
          return {
            title: 'Memimpin Portofolio Outstanding',
            headline: `Unggul ${formatCompactRpUnsigned(lead)} di Peringkat #1`,
            detail: 'Kelolaan Outstanding Anda terbesar di cabang; jaga rasio PAR tetap rendah.',
            progressPct: 100,
            isTop: true,
          };
        }
        if (activeFilter === 'DISBURSE') {
          const lead = Math.max(0, myEntry.disburse - belowEntry.disburse);
          return {
            title: 'Memimpin Kategori Disburse',
            headline: `Unggul ${formatCompactRpUnsigned(lead)} di Peringkat #1`,
            detail: 'Realisasi pencairan Anda memimpin klasemen cabang.',
            progressPct: 100,
            isTop: true,
          };
        }
        const leadScore = Math.max(
          0,
          Number((myEntry.gabunganScore - belowEntry.gabunganScore).toFixed(1))
        );
        return {
          title: 'Peringkat #1 Klasemen Gabungan',
          headline: `Unggul +${formatNumberID(leadScore, 1)} skor di atas Peringkat #2`,
          detail: isTahunanPeriod
            ? 'Pertahankan keseimbangan Poin, Kualitas PAR, Disburse, dan Anggota/Klien.'
            : 'Pertahankan keseimbangan Poin, OS Perubahan, Net Anggota, dan OS TPK bulan berjalan.',
          progressPct: 100,
          isTop: true,
        };
      }

      if (activeFilter === 'POIN') {
        const diff = Math.max(0, aboveEntry.poin - myEntry.poin);
        const pct =
          aboveEntry.poin > 0
            ? Math.min(99, Math.max(8, Math.round((myEntry.poin / aboveEntry.poin) * 100)))
            : 50;
        return {
          title: `Target Menuju Peringkat #${myRank - 1} (Poin)`,
          headline:
            diff > 0
              ? `Butuh +${formatNumberID(diff)} Poin lagi`
              : `Nilai Poin setara Peringkat #${myRank - 1}`,
          detail: `Capaian Anda saat ini ${formatNumberID(myEntry.poin)} Poin — tambah poin untuk naik ke posisi #${myRank - 1}.`,
          progressPct: pct,
          isTop: false,
        };
      }

      if (activeFilter === 'DELINKUENSI') {
        const diff = Math.max(
          0,
          aboveEntry.parQualityScore - myEntry.parQualityScore
        );
        const pct =
          aboveEntry.parQualityScore > 0
            ? Math.min(
                98,
                Math.max(
                  10,
                  Math.round(
                    (myEntry.parQualityScore / aboveEntry.parQualityScore) * 100
                  )
                )
              )
            : 50;
        return {
          title: isTahunanPeriod
            ? `Target Menuju Peringkat #${myRank - 1} (Kualitas PAR)`
            : `Target Menuju Peringkat #${myRank - 1} (OS Perubahan)`,
          headline:
            diff > 0
              ? `Selisih ${formatNumberID(diff)} skor PAR menuju #${myRank - 1}`
              : `Kendali PAR setara Peringkat #${myRank - 1}`,
          detail: isTahunanPeriod
            ? `OS Bermasalah Anda ${formatRupiah(myEntry.outstandingBermasalah)} (${formatNumberID(myEntry.parRatioPct, 2)}%) dengan perubahan ${formatSignedRp(myEntry.delinkuensi)}.`
            : `OS Perubahan bulan ini ${formatSignedRp(myEntry.delinkuensi)}${hasParSelesaiData ? ` · PAR Selesai ${formatNumberID(myEntry.parSelesai)}` : ''}.`,
          progressPct: pct,
          isTop: false,
        };
      }

      if (activeFilter === 'NET_ANGGOTA') {
        const diff = Math.max(0, aboveEntry.netAnggota - myEntry.netAnggota);
        const baseMin = Math.min(0, myEntry.netAnggota);
        const denom = Math.max(1, aboveEntry.netAnggota - baseMin);
        const pct = Math.min(
          98,
          Math.max(
            10,
            Math.round(((myEntry.netAnggota - baseMin) / denom) * 100)
          )
        );
        return {
          title: `Target Menuju Peringkat #${myRank - 1} (Net Anggota)`,
          headline:
            diff > 0
              ? `Tambah +${formatNumberID(diff)} Agt lagi`
              : `Net Anggota setara Peringkat #${myRank - 1}`,
          detail: isTahunanPeriod
            ? `Pertumbuhan bersih ${formatSignedAgt(myEntry.netAnggota)} · Member ${formatNumberID(myEntry.jumlahMember)} · Klien ${formatNumberID(myEntry.jumlahClient)}.`
            : `Pertumbuhan Net Anggota bulan berjalan Anda ${formatSignedAgt(myEntry.netAnggota)}.`,
          progressPct: pct,
          isTop: false,
        };
      }

      if (activeFilter === 'TPK') {
        const diff = Math.max(0, aboveEntry.osPokokTpk - myEntry.osPokokTpk);
        const pct =
          aboveEntry.osPokokTpk > 0
            ? Math.min(
                99,
                Math.max(
                  10,
                  Math.round((myEntry.osPokokTpk / aboveEntry.osPokokTpk) * 100)
                )
              )
            : 50;
        return {
          title: `Target Menuju Peringkat #${myRank - 1} (OS TPK)`,
          headline:
            diff > 0
              ? `Tambah ${formatCompactRpUnsigned(diff)} OS TPK lagi`
              : `OS Pokok TPK setara Peringkat #${myRank - 1}`,
          detail: `Realisasi OS Pokok TPK bulan ini ${formatRupiah(myEntry.osPokokTpk)}.`,
          progressPct: pct,
          isTop: false,
        };
      }

      if (activeFilter === 'OUTSTANDING') {
        const diff = Math.max(0, aboveEntry.outstanding - myEntry.outstanding);
        const pct =
          aboveEntry.outstanding > 0
            ? Math.min(
                99,
                Math.max(
                  10,
                  Math.round((myEntry.outstanding / aboveEntry.outstanding) * 100)
                )
              )
            : 50;
        return {
          title: `Target Menuju Peringkat #${myRank - 1} (Outstanding)`,
          headline:
            diff > 0
              ? `Selisih ${formatCompactRpUnsigned(diff)} menuju #${myRank - 1}`
              : `Outstanding setara Peringkat #${myRank - 1}`,
          detail: `Outstanding Anda: ${formatRupiah(myEntry.outstanding)}.`,
          progressPct: pct,
          isTop: false,
        };
      }

      if (activeFilter === 'DISBURSE') {
        const diff = Math.max(0, aboveEntry.disburse - myEntry.disburse);
        const pct =
          aboveEntry.disburse > 0
            ? Math.min(
                99,
                Math.max(
                  10,
                  Math.round((myEntry.disburse / aboveEntry.disburse) * 100)
                )
              )
            : 50;
        return {
          title: `Target Menuju Peringkat #${myRank - 1} (Disburse)`,
          headline:
            diff > 0
              ? `Tambah ${formatCompactRpUnsigned(diff)} pencairan lagi`
              : `Disburse setara Peringkat #${myRank - 1}`,
          detail: `Total Disburse Anda saat ini ${formatRupiah(myEntry.disburse)}.`,
          progressPct: pct,
          isTop: false,
        };
      }

      const diffScore = Math.max(
        0,
        Number((aboveEntry.gabunganScore - myEntry.gabunganScore).toFixed(1))
      );
      const pct =
        aboveEntry.gabunganScore > 0
          ? Math.min(
              99,
              Math.max(
                10,
                Math.round(
                  (myEntry.gabunganScore / aboveEntry.gabunganScore) * 100
                )
              )
            )
          : 50;
      return {
        title: `Progres Menuju Peringkat #${myRank - 1}`,
        headline:
          diffScore > 0
            ? `Selisih ${formatNumberID(diffScore, 1)} skor menuju #${myRank - 1}`
            : `Skor gabungan sangat dekat dengan #${myRank - 1}`,
        detail: getStaffInsight(myEntry, period),
        progressPct: pct,
        isTop: false,
      };
    })();

    // Surrounding rank bracket (anonymized for other staff to strictly respect access rules)
    const startIdx = Math.max(
      0,
      Math.min(myIndex - 1, Math.max(0, sortedAll.length - 3))
    );
    const nearbySlice = sortedAll
      .slice(startIdx, startIdx + 3)
      .map((entry, offset) => ({
        entry,
        rank: startIdx + offset + 1,
      }));

    return (
      <div className="animate-klasemen space-y-4">
        {/* Filter Segmented Control */}
        <div className="bg-white rounded-2xl border border-slate-200 p-3.5 sm:p-4 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
                Posisi Klasemen Anda
              </h2>
              <span className="text-xs font-semibold text-[#0f5c63]">
                · {periodLabel}
              </span>
            </div>
            <p className="text-[11px] sm:text-xs text-slate-500 mt-0.5 truncate">
              {isTahunanPeriod
                ? `Staf aktif · ${activeFilterSubtitle}`
                : `Periode Bulan Berjalan · ${activeFilterSubtitle}`}
            </p>
          </div>
          <div
            role="tablist"
            aria-label="Filter penilaian klasemen"
            className="inline-flex rounded-xl bg-slate-100 p-1 gap-0.5 shrink-0 max-w-full overflow-x-auto"
          >
            {availableFilterTabs.map((tab) => {
              const isActive = activeFilter === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  role="tab"
                  aria-selected={isActive}
                  onClick={() => setActiveFilter(tab.id)}
                  className={`px-2.5 sm:px-3 py-2 rounded-lg text-[11px] sm:text-xs font-bold transition-all whitespace-nowrap shrink-0 cursor-pointer min-h-[38px] ${
                    isActive
                      ? 'bg-[#0f5c63] text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <span className="sm:hidden">{tab.shortLabel}</span>
                  <span className="hidden sm:inline">{tab.label}</span>
                </button>
              );
            })}
          </div>
        </div>

        {/* Personal Spotlight Card + Next Rank Progress */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-stretch">
          {/* Kartu Capaian Pribadi */}
          <div className="lg:col-span-7 bg-[#0f5c63] text-white rounded-2xl p-5 sm:p-6 flex flex-col justify-between gap-5 shadow-sm">
            <div className="flex items-start justify-between gap-3">
              <div className="min-w-0 space-y-1">
                <div className="text-xs font-medium text-teal-200">
                  Capaian Pribadi · {periodLabel} · {activeFilterMeta.label}
                </div>
                <h3 className="text-xl sm:text-2xl font-extrabold tracking-tight text-white break-words">
                  {myEntry.nama}
                </h3>
                <div className="flex flex-wrap items-center gap-2 pt-1">
                  <span
                    className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border text-xs font-bold ${statusMeta.badgeClass}`}
                  >
                    <StatusIcon className="w-3.5 h-3.5 shrink-0" />
                    <span>{myEntry.status}</span>
                  </span>
                  <span className="text-xs text-teal-100/90 tabular-nums">
                    Skor Gabungan{' '}
                    <strong className="text-white font-mono">
                      {formatNumberID(myEntry.gabunganScore, 1)}
                    </strong>
                    /100
                  </span>
                  {onOpenStaffDetail &&
                    (!canOpenStaffDetail || canOpenStaffDetail(myEntry.nama)) && (
                      <button
                        type="button"
                        onClick={() =>
                          onOpenStaffDetail(
                            myEntry.nama,
                            buildPopupFallback(myEntry)
                          )
                        }
                        className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-white/15 hover:bg-white/25 border border-white/25 text-white text-xs font-bold transition-colors cursor-pointer whitespace-nowrap"
                      >
                        <ExternalLink className="w-3.5 h-3.5 shrink-0" />
                        <span>Detail &amp; Misi</span>
                        {(getActiveMissionCount?.(myEntry.nama) || 0) > 0 && (
                          <span className="px-1.5 py-0.2 rounded bg-amber-400 text-amber-950 text-[10px] font-extrabold tabular-nums">
                            {getActiveMissionCount?.(myEntry.nama)}
                          </span>
                        )}
                      </button>
                    )}
                </div>
              </div>

              <div className="text-right shrink-0 bg-white/10 border border-white/15 rounded-2xl px-4 py-3">
                <div className="text-[11px] font-medium text-teal-100">
                  Peringkat
                </div>
                <div className="text-2xl sm:text-3xl font-extrabold font-mono tabular-nums text-white leading-none mt-1">
                  #{myRank}
                </div>
                <div className="text-[11px] text-teal-200/90 mt-1 tabular-nums">
                  dari {totalStaff} staf
                </div>
              </div>
            </div>

            {/* Personal Metrics Grid: 4 metrik fokus bulan berjalan (Bulanan) vs 6 metrik akumulatif (Tahunan) */}
            {!isTahunanPeriod ? (
              <div className="grid grid-cols-2 gap-2.5 pt-3 border-t border-white/15">
                <div className="min-w-0 rounded-xl bg-white/10 p-3">
                  <div className="text-[11px] text-teal-100/90">Poin Bulanan</div>
                  <div className="text-sm sm:text-base font-extrabold font-mono tabular-nums text-white mt-0.5 break-words">
                    {formatNumberID(myEntry.poin)}
                  </div>
                  <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                    Peringkat #{myEntry.rankPoin}
                  </div>
                </div>
                <div
                  className="min-w-0 rounded-xl bg-white/10 p-3"
                  title={`OS Perubahan Bulanan: ${formatSignedRp(myEntry.delinkuensi)}`}
                >
                  <div className="text-[11px] text-teal-100/90">OS Perubahan</div>
                  <div
                    className={`text-sm sm:text-base font-extrabold font-mono tabular-nums mt-0.5 break-words ${
                      myEntry.delinkuensi > 0
                        ? 'text-rose-200'
                        : 'text-emerald-200'
                    }`}
                  >
                    {formatCompactRp(myEntry.delinkuensi)}
                  </div>
                  <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                    {hasParSelesaiData
                      ? `PAR Selesai ${formatNumberID(myEntry.parSelesai)} · #${myEntry.rankDelinkuensi}`
                      : `Kendali PAR #${myEntry.rankDelinkuensi}`}
                  </div>
                </div>
                <div className="min-w-0 rounded-xl bg-white/10 p-3">
                  <div className="text-[11px] text-teal-100/90">Net Anggota</div>
                  <div
                    className={`text-sm sm:text-base font-extrabold font-mono tabular-nums mt-0.5 break-words ${
                      myEntry.netAnggota < 0
                        ? 'text-rose-200'
                        : 'text-emerald-200'
                    }`}
                  >
                    {formatSignedAgt(myEntry.netAnggota)}
                  </div>
                  <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                    {hasMonitoringData
                      ? `Monitoring ${formatNumberID(myEntry.monitoringCount)} · #${myEntry.rankNetAnggota}`
                      : `Peringkat #${myEntry.rankNetAnggota}`}
                  </div>
                </div>
                {hasTpkData ? (
                  <div
                    className="min-w-0 rounded-xl bg-white/10 p-3"
                    title={formatRupiah(myEntry.osPokokTpk)}
                  >
                    <div className="text-[11px] text-teal-100/90">
                      OS Pokok TPK
                    </div>
                    <div className="text-sm sm:text-base font-extrabold font-mono tabular-nums text-white mt-0.5 break-words">
                      {myEntry.osPokokTpk > 0
                        ? formatCompactRpUnsigned(myEntry.osPokokTpk)
                        : 'Rp 0'}
                    </div>
                    <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                      Peringkat #{myEntry.rankTpk}
                      {myEntry.tpkCount > 0
                        ? ` · ${formatNumberID(myEntry.tpkCount)} TPK`
                        : ''}
                    </div>
                  </div>
                ) : (
                  <div className="min-w-0 rounded-xl bg-white/10 p-3">
                    <div className="text-[11px] text-teal-100/90">PAR Selesai</div>
                    <div className="text-sm sm:text-base font-extrabold font-mono tabular-nums text-white mt-0.5 break-words">
                      {formatNumberID(myEntry.parSelesai)}
                    </div>
                    <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                      Kasus bulan berjalan
                    </div>
                  </div>
                )}
              </div>
            ) : (
              <div className="grid grid-cols-2 sm:grid-cols-3 gap-2.5 pt-3 border-t border-white/15">
                <div className="min-w-0 rounded-xl bg-white/10 p-3">
                  <div className="text-[11px] text-teal-100/90">Poin</div>
                  <div className="text-sm sm:text-base font-extrabold font-mono tabular-nums text-white mt-0.5 break-words">
                    {formatNumberID(myEntry.poin)}
                  </div>
                  <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                    Peringkat #{myEntry.rankPoin}
                  </div>
                </div>
                <div
                  className="min-w-0 rounded-xl bg-white/10 p-3"
                  title={`Perubahan Delinquency: ${formatSignedRp(myEntry.delinkuensi)}`}
                >
                  <div className="text-[11px] text-teal-100/90">Delinquency</div>
                  <div
                    className={`text-sm sm:text-base font-extrabold font-mono tabular-nums mt-0.5 break-words ${
                      myEntry.delinkuensi > 0
                        ? 'text-rose-200'
                        : 'text-emerald-200'
                    }`}
                  >
                    {formatCompactRp(myEntry.delinkuensi)}
                  </div>
                  <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                    Kendali PAR #{myEntry.rankDelinkuensi}
                  </div>
                </div>
                <div
                  className="min-w-0 rounded-xl bg-white/10 p-3"
                  title={formatRupiah(myEntry.outstandingBermasalah)}
                >
                  <div className="text-[11px] text-teal-100/90">
                    OS Bermasalah
                  </div>
                  <div
                    className={`text-sm sm:text-base font-extrabold font-mono tabular-nums mt-0.5 break-words ${
                      myEntry.parRatioPct > 5
                        ? 'text-rose-200'
                        : 'text-emerald-200'
                    }`}
                  >
                    {myEntry.outstandingBermasalah > 0
                      ? formatCompactRpUnsigned(myEntry.outstandingBermasalah)
                      : 'Rp 0'}
                  </div>
                  <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                    Rasio PAR {formatNumberID(myEntry.parRatioPct, 2)}%
                  </div>
                </div>
                <div className="min-w-0 rounded-xl bg-white/10 p-3">
                  <div className="text-[11px] text-teal-100/90">
                    Anggota &amp; Klien
                  </div>
                  <div
                    className={`text-sm sm:text-base font-extrabold font-mono tabular-nums mt-0.5 break-words ${
                      myEntry.netAnggota < 0
                        ? 'text-rose-200'
                        : 'text-emerald-200'
                    }`}
                  >
                    {formatSignedAgt(myEntry.netAnggota)}
                  </div>
                  <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                    {hasMemberData
                      ? `Mbr ${formatNumberID(myEntry.jumlahMember)} · Klien ${formatNumberID(myEntry.jumlahClient)}`
                      : hasClientData
                      ? `Klien ${formatNumberID(myEntry.jumlahClient)} · #${myEntry.rankNetAnggota}`
                      : `Peringkat #${myEntry.rankNetAnggota}`}
                  </div>
                </div>
                <div
                  className="min-w-0 rounded-xl bg-white/10 p-3"
                  title={formatRupiah(myEntry.outstanding)}
                >
                  <div className="text-[11px] text-teal-100/90">
                    Outstanding
                  </div>
                  <div className="text-sm sm:text-base font-extrabold font-mono tabular-nums text-white mt-0.5 break-words">
                    {myEntry.outstanding > 0
                      ? formatCompactRpUnsigned(myEntry.outstanding)
                      : '-'}
                  </div>
                  <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                    Peringkat #{myEntry.rankOutstanding}
                  </div>
                </div>
                <div
                  className="min-w-0 rounded-xl bg-white/10 p-3"
                  title={formatRupiah(myEntry.disburse)}
                >
                  <div className="text-[11px] text-teal-100/90">Disburse</div>
                  <div className="text-sm sm:text-base font-extrabold font-mono tabular-nums text-white mt-0.5 break-words">
                    {myEntry.disburse > 0
                      ? formatCompactRpUnsigned(myEntry.disburse)
                      : '-'}
                  </div>
                  <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                    Peringkat #{myEntry.rankDisburse}
                  </div>
                </div>
              </div>
            )}
          </div>

          {/* Kartu Progres Menuju Peringkat Di Atasnya */}
          <div className="lg:col-span-5 bg-white rounded-2xl border border-slate-200 p-5 flex flex-col justify-between gap-4">
            <div className="space-y-2">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-bold text-[#0f5c63]">
                  {gapInfo.title}
                </span>
                <span className="text-xs font-mono font-bold tabular-nums text-slate-600">
                  {gapInfo.progressPct}%
                </span>
              </div>
              <div className="text-base sm:text-lg font-extrabold text-slate-900 leading-snug">
                {gapInfo.headline}
              </div>
              <p className="text-xs text-slate-600 leading-relaxed">
                {gapInfo.detail}
              </p>
            </div>

            <div className="space-y-3">
              <div className="h-2.5 w-full rounded-full bg-slate-100 overflow-hidden">
                <div
                  className={`h-full rounded-full transition-all duration-500 ease-out ${
                    gapInfo.isTop ? 'bg-emerald-500' : 'bg-[#0f5c63]'
                  }`}
                  style={{ width: `${gapInfo.progressPct}%` }}
                />
              </div>

              {/* Visualisasi Kinerja (Pilar vs Rata Cabang) */}
              <div className="space-y-2.5 pt-2.5 border-t border-slate-100">
                <div className="flex items-center justify-between gap-2 text-[11px]">
                  <span className="font-bold text-slate-800">
                    Visualisasi Kinerja
                  </span>
                  <span className="inline-flex items-center gap-1.5 text-[10px] text-slate-500">
                    <span className="inline-block w-0.5 h-2.5 bg-slate-700 rounded-full" />
                    <span>Rata cabang</span>
                  </span>
                </div>
                {(isTahunanPeriod
                  ? [
                      {
                        label: 'Poin Kinerja',
                        score: myEntry.poinScore,
                        avg: branchTotals.avgPoinScore,
                        barClass: 'bg-[#0f5c63]',
                      },
                      {
                        label: 'Kualitas & Kendali PAR',
                        score: myEntry.parQualityScore,
                        avg: branchTotals.avgParQualityScore,
                        barClass:
                          myEntry.parRatioPct > 5 || myEntry.delinkuensi > 0
                            ? 'bg-rose-500'
                            : 'bg-emerald-500',
                      },
                      ...(hasPortfolioPillar
                        ? [
                            {
                              label: showDisburseSlot
                                ? 'Portofolio OS & Disburse'
                                : 'Portofolio Outstanding',
                              score: myEntry.portfolioDisburseScore,
                              avg: branchTotals.avgPortfolioDisburseScore,
                              barClass: 'bg-teal-600',
                            },
                          ]
                        : []),
                      {
                        label: 'Anggota & Klien',
                        score: myEntry.memberClientScore,
                        avg: branchTotals.avgMemberClientScore,
                        barClass:
                          myEntry.netAnggota < 0 ? 'bg-amber-500' : 'bg-sky-500',
                      },
                    ]
                  : [
                      {
                        label: 'Poin Bulanan',
                        score: myEntry.poinScore,
                        avg: branchTotals.avgPoinScore,
                        barClass: 'bg-[#0f5c63]',
                      },
                      {
                        label: 'Kendali OS Perubahan & PAR',
                        score: myEntry.parQualityScore,
                        avg: branchTotals.avgParQualityScore,
                        barClass:
                          myEntry.delinkuensi > 0
                            ? 'bg-rose-500'
                            : 'bg-emerald-500',
                      },
                      {
                        label: 'Pertumbuhan Net Anggota',
                        score: myEntry.memberClientScore,
                        avg: branchTotals.avgMemberClientScore,
                        barClass:
                          myEntry.netAnggota < 0 ? 'bg-amber-500' : 'bg-sky-500',
                      },
                      ...(hasPortfolioPillar
                        ? [
                            {
                              label: hasTpkData
                                ? 'Realisasi OS TPK'
                                : 'Aktivitas Monitoring',
                              score: myEntry.portfolioDisburseScore,
                              avg: branchTotals.avgPortfolioDisburseScore,
                              barClass: 'bg-teal-600',
                            },
                          ]
                        : []),
                    ]
                ).map((bar) => (
                  <div key={bar.label} className="space-y-1">
                    <div className="flex items-center justify-between text-[11px] text-slate-600">
                      <span className="font-medium text-slate-700">
                        {bar.label}
                      </span>
                      <span className="font-mono font-bold tabular-nums text-slate-800">
                        {bar.score}
                        <span className="text-[10px] font-normal text-slate-400">
                          /100
                        </span>
                      </span>
                    </div>
                    <div
                      className="relative h-2 w-full rounded-full bg-slate-100 overflow-visible"
                      title={`${bar.label}: ${bar.score}/100 · Rata cabang ${bar.avg}/100`}
                    >
                      <div
                        className={`h-full rounded-full transition-all duration-500 ${bar.barClass}`}
                        style={{
                          width: `${Math.max(4, Math.min(100, bar.score))}%`,
                        }}
                      />
                      {bar.avg > 0 && (
                        <div
                          className="absolute -top-0.5 h-3 w-0.5 rounded-full bg-slate-700/80 pointer-events-none"
                          style={{
                            left: `${Math.max(2, Math.min(98, bar.avg))}%`,
                          }}
                        />
                      )}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>

        {/* Cuplikan Konteks Peringkat Sekitar (Anonim untuk rekan tim sesuai batasan hak akses) */}
        <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden">
          <div className="px-4 sm:px-5 py-3.5 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-extrabold text-slate-900">
                Konteks Peringkat Sekitar ({activeFilterMeta.label})
              </h3>
              <p className="text-[11px] text-slate-500 mt-0.5">
                Cuplikan posisi terdekat sebagai tolok ukur capaian tanpa menampilkan data pribadi staf lain.
              </p>
            </div>
            <span className="text-[11px] font-semibold text-slate-500 tabular-nums">
              {isTahunanPeriod
                ? `Total ${totalStaff} Staf Aktif`
                : `Total ${totalStaff} Staf Cabang`}
            </span>
          </div>

          <div className="divide-y divide-slate-100">
            {nearbySlice.map(({ entry, rank }) => {
              const isSelf = entry.isCurrentUser;
              const rowStatus = getStatusBadgeStyle(entry.status);
              const diffLabel = (() => {
                if (isSelf) return 'Posisi Anda';
                if (activeFilter === 'POIN') {
                  const delta = entry.poin - myEntry.poin;
                  return delta > 0
                    ? `+${formatNumberID(delta)} Poin di atas Anda`
                    : `${formatNumberID(Math.abs(delta))} Poin di bawah Anda`;
                }
                if (activeFilter === 'DELINKUENSI') {
                  const delta = entry.parQualityScore - myEntry.parQualityScore;
                  return delta > 0
                    ? `+${formatNumberID(delta)} skor PAR di atas Anda`
                    : `${formatNumberID(Math.abs(delta))} skor PAR di bawah Anda`;
                }
                if (activeFilter === 'NET_ANGGOTA') {
                  const delta = entry.netAnggota - myEntry.netAnggota;
                  return delta > 0
                    ? `+${formatNumberID(delta)} Agt di atas Anda`
                    : `${formatNumberID(Math.abs(delta))} Agt di bawah Anda`;
                }
                if (activeFilter === 'TPK') {
                  const delta = entry.osPokokTpk - myEntry.osPokokTpk;
                  return delta > 0
                    ? `${formatCompactRpUnsigned(delta)} OS TPK di atas Anda`
                    : `${formatCompactRpUnsigned(Math.abs(delta))} OS TPK di bawah Anda`;
                }
                if (activeFilter === 'OUTSTANDING') {
                  const delta = entry.outstanding - myEntry.outstanding;
                  return delta > 0
                    ? `${formatCompactRpUnsigned(delta)} OS di atas Anda`
                    : `${formatCompactRpUnsigned(Math.abs(delta))} OS di bawah Anda`;
                }
                if (activeFilter === 'DISBURSE') {
                  const delta = entry.disburse - myEntry.disburse;
                  return delta > 0
                    ? `${formatCompactRpUnsigned(delta)} Disburse di atas Anda`
                    : `${formatCompactRpUnsigned(Math.abs(delta))} Disburse di bawah Anda`;
                }
                const deltaScore = Number(
                  (entry.gabunganScore - myEntry.gabunganScore).toFixed(1)
                );
                return deltaScore > 0
                  ? `+${formatNumberID(deltaScore, 1)} skor di atas Anda`
                  : `${formatNumberID(Math.abs(deltaScore), 1)} skor di bawah Anda`;
              })();

              return (
                <div
                  key={`${entry.id}_${rank}`}
                  className={`px-4 sm:px-5 py-3.5 flex items-center justify-between gap-3 transition-colors ${
                    isSelf ? 'bg-teal-50/75' : 'bg-white'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-0">
                    <div
                      className={`w-9 h-9 rounded-xl font-mono font-extrabold text-xs flex items-center justify-center shrink-0 tabular-nums ${
                        isSelf
                          ? 'bg-[#0f5c63] text-white'
                          : 'bg-slate-100 text-slate-600'
                      }`}
                    >
                      #{rank}
                    </div>
                    <div className="min-w-0">
                      <div
                        className={`text-xs sm:text-sm font-bold truncate ${
                          isSelf ? 'text-[#0f5c63]' : 'text-slate-700'
                        }`}
                      >
                        {isSelf ? `${entry.nama} (Anda)` : `Peringkat #${rank}`}
                      </div>
                      <div className="text-[11px] text-slate-500 truncate">
                        {diffLabel}
                      </div>
                    </div>
                  </div>

                  <div className="flex items-center gap-2.5 shrink-0">
                    {isSelf && (
                      <span className="text-xs sm:text-sm font-mono font-extrabold tabular-nums text-[#0f5c63]">
                        {activeFilter === 'GABUNGAN'
                          ? `${formatNumberID(entry.gabunganScore, 1)}`
                          : activeFilter === 'POIN'
                          ? formatNumberID(entry.poin)
                          : activeFilter === 'DELINKUENSI'
                          ? isTahunanPeriod
                            ? `${formatNumberID(entry.parRatioPct, 2)}%`
                            : formatCompactRp(entry.delinkuensi)
                          : activeFilter === 'TPK'
                          ? formatCompactRpUnsigned(entry.osPokokTpk)
                          : activeFilter === 'OUTSTANDING'
                          ? formatCompactRpUnsigned(entry.outstanding)
                          : activeFilter === 'DISBURSE'
                          ? formatCompactRpUnsigned(entry.disburse)
                          : formatSignedAgt(entry.netAnggota)}
                      </span>
                    )}
                    <span
                      className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-bold ${rowStatus.badgeClass}`}
                    >
                      {entry.status}
                    </span>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      </div>
    );
  }

  // =========================================================================
  // VIEW A: FULL ACCESS MODE (MANAJER / ASMEN / MSA-FSA / FULL ACCESS)
  // =========================================================================
  const topThree = sortedAll.slice(0, 3);
  // Desktop podium visual order: [#2, #1, #3]; mobile order stays [#1, #2, #3]
  const podiumMeta = [
    {
      rank: 1,
      orderClass: 'order-1 md:order-2 md:-translate-y-1.5',
      cardClass:
        'bg-[#0f5c63] text-white border-[#0a4348] shadow-md hover:shadow-lg',
      medalBg: 'bg-amber-400 text-amber-950',
      titleColor: 'text-white',
      subColor: 'text-teal-100/90',
      metricBoxBg: 'bg-white/10 border-white/15',
      metricValColor: 'text-white',
      icon: Crown,
    },
    {
      rank: 2,
      orderClass: 'order-2 md:order-1',
      cardClass:
        'bg-white text-slate-900 border-slate-200 hover:border-teal-300 shadow-xs hover:shadow-md',
      medalBg: 'bg-slate-200 text-slate-800',
      titleColor: 'text-slate-900',
      subColor: 'text-slate-500',
      metricBoxBg: 'bg-slate-50 border-slate-200/80',
      metricValColor: 'text-slate-900',
      icon: Medal,
    },
    {
      rank: 3,
      orderClass: 'order-3 md:order-3',
      cardClass:
        'bg-white text-slate-900 border-slate-200 hover:border-teal-300 shadow-xs hover:shadow-md',
      medalBg: 'bg-amber-100 text-amber-900',
      titleColor: 'text-slate-900',
      subColor: 'text-slate-500',
      metricBoxBg: 'bg-slate-50 border-slate-200/80',
      metricValColor: 'text-slate-900',
      icon: Award,
    },
  ];

  const renderPrimaryMetricDisplay = (
    entry: KlasemenStaffEntry,
    isHeroCard = false
  ) => {
    if (activeFilter === 'POIN') {
      return (
        <span
          className={`font-mono font-extrabold tabular-nums ${
            isHeroCard ? 'text-amber-300' : 'text-[#0f5c63]'
          }`}
        >
          {formatNumberID(entry.poin)}{' '}
          <span className="text-xs font-sans font-semibold opacity-80">
            Poin
          </span>
        </span>
      );
    }
    if (activeFilter === 'DELINKUENSI') {
      if (!isTahunanPeriod) {
        return (
          <span
            className={`font-mono font-extrabold tabular-nums ${
              entry.delinkuensi > 0
                ? isHeroCard
                  ? 'text-rose-200'
                  : 'text-rose-600'
                : isHeroCard
                ? 'text-emerald-300'
                : 'text-emerald-700'
            }`}
          >
            {formatCompactRp(entry.delinkuensi)}
          </span>
        );
      }
      return (
        <span
          className={`font-mono font-extrabold tabular-nums ${
            entry.parRatioPct > 5 || entry.delinkuensi > 0
              ? isHeroCard
                ? 'text-rose-200'
                : 'text-rose-600'
              : isHeroCard
              ? 'text-emerald-300'
              : 'text-emerald-700'
          }`}
        >
          {formatNumberID(entry.parQualityScore)}
          <span className="text-xs font-sans font-semibold opacity-80">
            {' '}
            / 100
          </span>
        </span>
      );
    }
    if (activeFilter === 'NET_ANGGOTA') {
      return (
        <span
          className={`font-mono font-extrabold tabular-nums ${
            entry.netAnggota < 0
              ? isHeroCard
                ? 'text-rose-200'
                : 'text-rose-600'
              : isHeroCard
              ? 'text-emerald-300'
              : 'text-emerald-700'
          }`}
        >
          {formatSignedAgt(entry.netAnggota)}
        </span>
      );
    }
    if (activeFilter === 'TPK') {
      return (
        <span
          className={`font-mono font-extrabold tabular-nums ${
            isHeroCard ? 'text-amber-300' : 'text-[#0f5c63]'
          }`}
        >
          {entry.osPokokTpk > 0
            ? formatCompactRpUnsigned(entry.osPokokTpk)
            : 'Rp 0'}
        </span>
      );
    }
    if (activeFilter === 'OUTSTANDING') {
      return (
        <span
          className={`font-mono font-extrabold tabular-nums ${
            isHeroCard ? 'text-amber-300' : 'text-[#0f5c63]'
          }`}
        >
          {entry.outstanding > 0
            ? formatCompactRpUnsigned(entry.outstanding)
            : '-'}
        </span>
      );
    }
    if (activeFilter === 'DISBURSE') {
      return (
        <span
          className={`font-mono font-extrabold tabular-nums ${
            isHeroCard ? 'text-amber-300' : 'text-[#0f5c63]'
          }`}
        >
          {entry.disburse > 0 ? formatCompactRpUnsigned(entry.disburse) : '-'}
        </span>
      );
    }
    return (
      <span
        className={`font-mono font-extrabold tabular-nums ${
          isHeroCard ? 'text-amber-300' : 'text-[#0f5c63]'
        }`}
      >
        {formatNumberID(entry.gabunganScore, 1)}
        <span className="text-xs font-sans font-semibold opacity-75">
          {' '}
          / 100
        </span>
      </span>
    );
  };

  return (
    <div className="animate-klasemen space-y-5">
      {/* Header & Interactive Metric Filter Bar */}
      <div className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-3.5">
        <div className="flex flex-col xl:flex-row xl:items-center xl:justify-between gap-3">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-x-2 gap-y-1">
              <Trophy className="w-5 h-5 text-[#0f5c63] shrink-0" />
              <h2 className="text-base sm:text-lg font-extrabold text-slate-900 tracking-tight">
                Klasemen Cabang
              </h2>
              <span className="text-xs font-semibold text-[#0f5c63]">
                · {periodLabel}
              </span>
            </div>
            <p className="text-[11px] sm:text-xs text-slate-500 mt-0.5 truncate">
              {isTahunanPeriod
                ? `${allScoredEntries.length} Staf Aktif · ${activeFilterSubtitle}`
                : `${allScoredEntries.length} Staf · Periode Bulan Berjalan · ${activeFilterSubtitle}`}
            </p>
          </div>

          <div
            role="tablist"
            aria-label="Filter urutan klasemen"
            className="inline-flex rounded-xl bg-slate-100 p-1 gap-0.5 shrink-0 max-w-full overflow-x-auto"
          >
            {availableFilterTabs.map((tab) => {
              const isActive = activeFilter === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  role="tab"
                  aria-selected={isActive}
                  onClick={() => setActiveFilter(tab.id)}
                  className={`px-2.5 sm:px-3 py-2 rounded-lg text-[11px] sm:text-xs font-bold transition-all duration-150 whitespace-nowrap shrink-0 cursor-pointer min-h-[38px] ${
                    isActive
                      ? 'bg-[#0f5c63] text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <span className="sm:hidden">{tab.shortLabel}</span>
                  <span className="hidden sm:inline">{tab.label}</span>
                </button>
              );
            })}
          </div>
        </div>
      </div>

      {/* Top 3 Podium Cards */}
      {topThree.length > 0 && (
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3.5 items-stretch md:pt-1.5">
          {topThree.map((entry, idx) => {
            const meta = podiumMeta[idx];
            const MedalIcon = meta.icon;
            const isHero = idx === 0;
            const stMeta = getStatusBadgeStyle(entry.status);
            const isSelected = expandedStaffId === entry.id;

            return (
              <button
                key={`${entry.id}_podium`}
                type="button"
                onClick={() => {
                  const willSelect = expandedStaffId !== entry.id;
                  setExpandedStaffId(willSelect ? entry.id : null);
                  if (willSelect) {
                    setIsDetailTableOpen(true);
                  }
                }}
                style={{ animationDelay: `${idx * 50}ms` }}
                className={`animate-klasemen ${meta.orderClass} ${meta.cardClass} min-w-0 w-full text-left rounded-2xl border p-4 sm:p-5 transition-all duration-200 cursor-pointer flex flex-col justify-between gap-3.5 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-600 ${
                  isSelected
                    ? isHero
                      ? 'ring-2 ring-amber-300/90'
                      : 'ring-2 ring-[#0f5c63]/70'
                    : ''
                }`}
              >
                <div className="flex items-start justify-between gap-2.5">
                  <div className="flex items-center gap-3 min-w-0">
                    <div
                      className={`w-10 h-10 rounded-xl ${meta.medalBg} flex items-center justify-center shrink-0 font-mono font-extrabold text-sm shadow-2xs`}
                    >
                      <MedalIcon className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div
                        className={`text-[11px] font-bold ${meta.subColor} tabular-nums`}
                      >
                        Peringkat #{meta.rank}
                      </div>
                      <div
                        className={`text-sm sm:text-base font-extrabold leading-snug truncate ${meta.titleColor}`}
                        title={entry.nama}
                      >
                        {entry.nama}
                      </div>
                    </div>
                  </div>
                  <span
                    className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-bold shrink-0 ${stMeta.badgeClass}`}
                  >
                    {entry.status}
                  </span>
                </div>

                {/* Primary metric value */}
                <div className="flex items-baseline justify-between gap-2">
                  <span className={`text-[11px] font-medium ${meta.subColor}`}>
                    {activeFilter === 'GABUNGAN'
                      ? 'Skor Gabungan'
                      : activeFilter === 'DELINKUENSI'
                      ? isTahunanPeriod
                        ? 'Skor Kendali PAR'
                        : 'OS Perubahan'
                      : activeFilterMeta.label}
                  </span>
                  <div className="text-xl sm:text-2xl leading-none">
                    {renderPrimaryMetricDisplay(entry, isHero)}
                  </div>
                </div>

                {/* Compact Sub-Metrics: 2x2 ringkas (Bulanan) vs 2x3 portofolio (Tahunan) */}
                {!isTahunanPeriod ? (
                  <div
                    className={`grid grid-cols-2 gap-x-2.5 gap-y-2 rounded-xl border p-2.5 ${meta.metricBoxBg}`}
                  >
                    <div className="min-w-0 flex items-baseline justify-between gap-1.5">
                      <span className={`text-[10px] ${meta.subColor}`}>Poin</span>
                      <span
                        className={`text-xs font-mono font-bold tabular-nums truncate ${meta.metricValColor}`}
                      >
                        {formatNumberID(entry.poin)}
                      </span>
                    </div>
                    <div
                      className="min-w-0 flex items-baseline justify-between gap-1.5"
                      title={`OS Perubahan Bulanan: ${formatSignedRp(entry.delinkuensi)}${hasParSelesaiData ? ` · PAR Selesai: ${formatNumberID(entry.parSelesai)}` : ''}`}
                    >
                      <span className={`text-[10px] ${meta.subColor}`}>
                        OS Perub.
                      </span>
                      <span
                        className={`text-xs font-mono font-bold tabular-nums truncate ${
                          entry.delinkuensi > 0
                            ? isHero
                              ? 'text-rose-200'
                              : 'text-rose-600'
                            : isHero
                            ? 'text-emerald-200'
                            : 'text-emerald-700'
                        }`}
                      >
                        {formatCompactRp(entry.delinkuensi).replace('Rp ', '')}
                      </span>
                    </div>
                    <div
                      className="min-w-0 flex items-baseline justify-between gap-1.5 pt-1.5 border-t border-slate-200/20"
                      title={`Net Anggota Bulanan: ${formatSignedAgt(entry.netAnggota)}`}
                    >
                      <span className={`text-[10px] ${meta.subColor}`}>
                        Net Agt
                      </span>
                      <span
                        className={`text-xs font-mono font-bold tabular-nums truncate ${
                          entry.netAnggota < 0
                            ? isHero
                              ? 'text-rose-200'
                              : 'text-rose-600'
                            : isHero
                            ? 'text-emerald-200'
                            : 'text-emerald-700'
                        }`}
                      >
                        {formatSignedAgt(entry.netAnggota)}
                      </span>
                    </div>
                    {hasTpkData ? (
                      <div
                        className="min-w-0 flex items-baseline justify-between gap-1.5 pt-1.5 border-t border-slate-200/20"
                        title={`OS Pokok TPK: ${formatRupiah(entry.osPokokTpk)}`}
                      >
                        <span className={`text-[10px] ${meta.subColor}`}>
                          OS TPK
                        </span>
                        <span
                          className={`text-xs font-mono font-bold tabular-nums truncate ${meta.metricValColor}`}
                        >
                          {entry.osPokokTpk > 0
                            ? formatCompactRpUnsigned(entry.osPokokTpk).replace(
                                'Rp ',
                                ''
                              )
                            : '0'}
                        </span>
                      </div>
                    ) : (
                      <div
                        className="min-w-0 flex items-baseline justify-between gap-1.5 pt-1.5 border-t border-slate-200/20"
                        title={`PAR Selesai: ${formatNumberID(entry.parSelesai)}`}
                      >
                        <span className={`text-[10px] ${meta.subColor}`}>
                          PAR Sls
                        </span>
                        <span
                          className={`text-xs font-mono font-bold tabular-nums truncate ${meta.metricValColor}`}
                        >
                          {formatNumberID(entry.parSelesai)}
                        </span>
                      </div>
                    )}
                  </div>
                ) : (
                  <div
                    className={`grid grid-cols-2 gap-x-2.5 gap-y-2 rounded-xl border p-2.5 ${meta.metricBoxBg}`}
                  >
                    <div className="min-w-0 flex items-baseline justify-between gap-1.5">
                      <span className={`text-[10px] ${meta.subColor}`}>Poin</span>
                      <span
                        className={`text-xs font-mono font-bold tabular-nums truncate ${meta.metricValColor}`}
                      >
                        {formatNumberID(entry.poin)}
                      </span>
                    </div>
                    <div
                      className="min-w-0 flex items-baseline justify-between gap-1.5"
                      title={`OS Bermasalah: ${formatRupiah(entry.outstandingBermasalah)} (${formatNumberID(entry.parRatioPct, 2)}%) · Perubahan: ${formatSignedRp(entry.delinkuensi)}`}
                    >
                      <span className={`text-[10px] ${meta.subColor}`}>
                        PAR
                      </span>
                      <span
                        className={`text-xs font-mono font-bold tabular-nums truncate ${
                          entry.parRatioPct > 5 || entry.delinkuensi > 0
                            ? isHero
                              ? 'text-rose-200'
                              : 'text-rose-600'
                            : isHero
                            ? 'text-emerald-200'
                            : 'text-emerald-700'
                        }`}
                      >
                        {formatNumberID(entry.parRatioPct, 2)}%
                      </span>
                    </div>
                    <div
                      className="min-w-0 flex items-baseline justify-between gap-1.5 pt-1.5 border-t border-slate-200/20"
                      title={`Outstanding: ${formatRupiah(entry.outstanding)}`}
                    >
                      <span className={`text-[10px] ${meta.subColor}`}>
                        OS
                      </span>
                      <span
                        className={`text-xs font-mono font-bold tabular-nums truncate ${meta.metricValColor}`}
                      >
                        {entry.outstanding > 0
                          ? formatCompactRpUnsigned(entry.outstanding).replace(
                              'Rp ',
                              ''
                            )
                          : '-'}
                      </span>
                    </div>
                    <div
                      className="min-w-0 flex items-baseline justify-between gap-1.5 pt-1.5 border-t border-slate-200/20"
                      title={`Disburse: ${formatRupiah(entry.disburse)}`}
                    >
                      <span className={`text-[10px] ${meta.subColor}`}>
                        Disb
                      </span>
                      <span
                        className={`text-xs font-mono font-bold tabular-nums truncate ${meta.metricValColor}`}
                      >
                        {entry.disburse > 0
                          ? formatCompactRpUnsigned(entry.disburse).replace(
                              'Rp ',
                              ''
                            )
                          : '-'}
                      </span>
                    </div>
                    <div
                      className="min-w-0 flex items-baseline justify-between gap-1.5 pt-1.5 border-t border-slate-200/20"
                      title={
                        hasMemberData
                          ? `Net Anggota: ${formatSignedAgt(entry.netAnggota)} · Member: ${formatNumberID(entry.jumlahMember)}`
                          : `Net Anggota: ${formatSignedAgt(entry.netAnggota)}`
                      }
                    >
                      <span className={`text-[10px] ${meta.subColor}`}>
                        {hasMemberData ? 'Net/Mbr' : 'Net Agt'}
                      </span>
                      <span
                        className={`text-xs font-mono font-bold tabular-nums truncate ${
                          entry.netAnggota < 0
                            ? isHero
                              ? 'text-rose-200'
                              : 'text-rose-600'
                            : isHero
                            ? 'text-emerald-200'
                            : 'text-emerald-700'
                        }`}
                      >
                        {hasMemberData
                          ? `${entry.netAnggota > 0 ? '+' : ''}${formatNumberID(
                              entry.netAnggota
                            )} / ${formatNumberID(entry.jumlahMember)}`
                          : `${entry.netAnggota > 0 ? '+' : ''}${formatNumberID(
                              entry.netAnggota
                            )} Agt`}
                      </span>
                    </div>
                    <div
                      className="min-w-0 flex items-baseline justify-between gap-1.5 pt-1.5 border-t border-slate-200/20"
                      title={`Jumlah Klien: ${formatNumberID(entry.jumlahClient)}`}
                    >
                      <span className={`text-[10px] ${meta.subColor}`}>
                        Klien
                      </span>
                      <span
                        className={`text-xs font-mono font-bold tabular-nums truncate ${meta.metricValColor}`}
                      >
                        {entry.jumlahClient > 0
                          ? formatNumberID(entry.jumlahClient)
                          : '-'}
                      </span>
                    </div>
                  </div>
                )}
              </button>
            );
          })}
        </div>
      )}

      {/* Full Leaderboard Table Card */}
      {(() => {
        const renderStatusAndSearchToolbar = (isFs: boolean) => {
          const showBulananTitle = !isTahunanPeriod && !isFs;
          return (
            <div
              className={`${
                isFs
                  ? 'px-3.5 sm:px-5 py-2.5 bg-slate-50/75 border-b border-slate-200'
                  : 'p-3.5 sm:p-4 border-b border-slate-100'
              } flex flex-wrap items-center ${
                showBulananTitle ? 'justify-between' : 'justify-end'
              } gap-2.5`}
            >
              {showBulananTitle && (
                <div className="flex items-center gap-2 min-w-0">
                  <span className="inline-flex items-center justify-center w-7 h-7 rounded-lg bg-teal-50 text-[#0f5c63] border border-teal-100 shrink-0">
                    <Trophy className="w-3.5 h-3.5" />
                  </span>
                  <h3 className="text-sm font-extrabold text-slate-900 tracking-tight truncate">
                    Klasemen Bulanan
                  </h3>
                </div>
              )}

              <div className="flex items-center gap-2 w-full sm:w-auto shrink-0">
                <div className="relative flex-1 lg:w-60">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Cari nama staf..."
                    className="w-full text-xs pl-8 pr-8 py-2 rounded-xl border border-slate-200 bg-white focus:border-[#0f5c63] outline-none min-h-[38px]"
                  />
                  {searchQuery && (
                    <button
                      type="button"
                      onClick={() => setSearchQuery('')}
                      className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                      aria-label="Hapus pencarian staf"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  )}
                </div>

                {!isFs && (
                  <button
                    type="button"
                    onClick={() => setIsTableFullscreen(true)}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-white hover:bg-teal-50 text-[#0f5c63] border border-slate-200 hover:border-teal-300 text-xs font-bold shadow-2xs transition-colors cursor-pointer whitespace-nowrap shrink-0 min-h-[38px]"
                    title={`Buka Klasemen ${periodLabel} dalam Layar Penuh`}
                    aria-label={`Layar penuh Klasemen ${periodLabel}`}
                  >
                    <Maximize2 className="w-3.5 h-3.5 shrink-0" />
                    <span>Layar Penuh</span>
                  </button>
                )}
              </div>
            </div>
          );
        };

        const renderLeaderboardTable = (isFs: boolean) => (
          <table className="w-full min-w-[960px] text-left border-collapse text-xs sm:text-[13px] bg-white">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              <tr>
                <th className="py-3 pl-3.5 pr-2 font-bold text-[11px] sm:text-xs w-12 text-center">
                  #
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center sticky left-0 z-30 bg-[#0f5c63] sticky-col-shadow-dark min-w-[200px]">
                  Nama Staf
                </th>
                <th
                  className={`py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[100px] ${
                    activeFilter === 'GABUNGAN' ? 'text-amber-200' : ''
                  }`}
                >
                  Skor
                </th>
                <th
                  className={`py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[104px] ${
                    activeFilter === 'POIN' ? 'text-amber-200' : ''
                  }`}
                >
                  Poin
                </th>
                <th
                  className={`py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[180px] ${
                    activeFilter === 'DELINKUENSI' ? 'text-amber-200' : ''
                  }`}
                >
                  {isTahunanPeriod ? 'Delinquency & OS PAR' : 'OS Perubahan'}
                </th>
                <th
                  className={`py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[152px] ${
                    activeFilter === 'NET_ANGGOTA' ? 'text-amber-200' : ''
                  }`}
                >
                  {isTahunanPeriod ? 'Anggota & Klien' : 'Net Anggota'}
                </th>
                <th
                  className={`py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[180px] ${
                    activeFilter === 'OUTSTANDING' ||
                    activeFilter === 'DISBURSE' ||
                    activeFilter === 'TPK'
                      ? 'text-amber-200'
                      : ''
                  }`}
                >
                  {isTahunanPeriod
                    ? showDisburseSlot
                      ? 'OS & Disburse'
                      : 'OS & OS TPK'
                    : 'OS Pokok TPK'}
                </th>
                <th className="py-3 pl-3.5 pr-4 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap">
                  Status
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-800 bg-white">
              {visibleTableRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={8}
                    className="py-10 px-4 text-center text-xs text-slate-500"
                  >
                    Tidak ada staf yang cocok dengan filter pencarian.
                  </td>
                </tr>
              ) : (
                visibleTableRows.map((entry) => {
                  const rank = getActiveRank(entry, activeFilter);
                  const stStyle = getStatusBadgeStyle(entry.status);
                  const isExpanded = expandedStaffId === entry.id;
                  const canOpenPopup = Boolean(
                    onOpenStaffDetail &&
                      (!canOpenStaffDetail || canOpenStaffDetail(entry.nama))
                  );
                  const activeMissions = getActiveMissionCount?.(entry.nama) || 0;
                  const rankBadgeClass =
                    rank === 1
                      ? 'bg-amber-400 text-amber-950'
                      : rank === 2
                      ? 'bg-slate-200 text-slate-800'
                      : rank === 3
                      ? 'bg-amber-100 text-amber-900'
                      : 'bg-slate-100 text-slate-600';

                  return (
                    <Fragment key={`${isFs ? 'fs' : 'std'}_${entry.id}`}>
                      <tr
                        ref={
                          !isFs
                            ? (el) => {
                                rowRefs.current[entry.id] = el;
                              }
                            : undefined
                        }
                        onClick={() =>
                          setExpandedStaffId((prev) =>
                            prev === entry.id ? null : entry.id
                          )
                        }
                        className={`group cursor-pointer transition-colors ${
                          isExpanded
                            ? 'bg-teal-50/70'
                            : 'hover:bg-slate-50/90'
                        }`}
                      >
                        <td className="py-3 pl-3.5 pr-2 text-center">
                          <span
                            className={`inline-flex items-center justify-center w-7 h-7 sm:w-8 sm:h-8 rounded-lg font-extrabold text-xs tabular-nums ${rankBadgeClass}`}
                          >
                            {rank}
                          </span>
                        </td>

                        <td
                          className={`py-3 px-3.5 text-center sticky left-0 z-10 sticky-col-shadow transition-colors ${
                            isExpanded
                              ? 'bg-teal-50'
                              : 'bg-white group-hover:bg-slate-50'
                          }`}
                        >
                          <div className="flex items-center justify-center gap-2 min-w-0">
                            <div className="flex items-center justify-center gap-2.5 min-w-0 flex-1">
                              <div className="w-7 h-7 rounded-lg bg-teal-50 text-[#0f5c63] font-bold text-[10px] flex items-center justify-center shrink-0">
                                {getInitials(entry.nama)}
                              </div>
                              <div className="min-w-0 text-center">
                                <div className="text-xs sm:text-[13px] font-bold text-slate-900 truncate max-w-[128px] sm:max-w-[185px]">
                                  {entry.nama}
                                </div>
                                <div className="text-[10px] text-slate-400 hidden sm:block tabular-nums">
                                  Gab #{entry.rankGabungan} · PAR #
                                  {entry.rankDelinkuensi}
                                </div>
                              </div>
                            </div>
                            <div className="flex items-center gap-1 shrink-0">
                              {canOpenPopup && (
                                <button
                                  type="button"
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    onOpenStaffDetail?.(
                                      entry.nama,
                                      buildPopupFallback(entry)
                                    );
                                  }}
                                  className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-teal-50 hover:bg-[#0f5c63] text-[#0f5c63] hover:text-white border border-teal-200/80 text-[10px] font-bold transition-colors cursor-pointer whitespace-nowrap min-h-[28px]"
                                  title={`Buka popup detail staf ${entry.nama}`}
                                  aria-label={`Buka popup detail staf ${entry.nama}`}
                                >
                                  <ExternalLink className="w-3 h-3 shrink-0" />
                                  <span className="hidden sm:inline">Detail</span>
                                  {activeMissions > 0 && (
                                    <span className="px-1 rounded bg-amber-400 text-amber-950 text-[9px] font-extrabold tabular-nums">
                                      {activeMissions}
                                    </span>
                                  )}
                                </button>
                              )}
                              <button
                                type="button"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  setExpandedStaffId((prev) =>
                                    prev === entry.id ? null : entry.id
                                  );
                                }}
                                className="inline-flex items-center justify-center w-7 h-7 rounded-lg text-slate-400 hover:text-[#0f5c63] hover:bg-slate-100/80 transition-colors cursor-pointer shrink-0"
                                title={
                                  isExpanded
                                    ? 'Tutup visualisasi kinerja'
                                    : 'Tampilkan visualisasi kinerja'
                                }
                                aria-label={
                                  isExpanded
                                    ? `Tutup visualisasi kinerja ${entry.nama}`
                                    : `Tampilkan visualisasi kinerja ${entry.nama}`
                                }
                                aria-expanded={isExpanded}
                              >
                                {isExpanded ? (
                                  <ChevronUp className="w-4 h-4" />
                                ) : (
                                  <ChevronDown className="w-4 h-4" />
                                )}
                              </button>
                            </div>
                          </div>
                        </td>

                        <td className="py-3 px-3.5 text-center">
                          <div className="inline-flex flex-col items-center gap-1">
                            <span
                              className={`text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] ${
                                activeFilter === 'GABUNGAN'
                                  ? 'text-[#0f5c63]'
                                  : 'text-slate-900'
                              }`}
                            >
                              {formatNumberID(entry.gabunganScore, 1)}
                            </span>
                            <div className="w-14 h-1 rounded-full bg-slate-100 overflow-hidden">
                              <div
                                className="h-full rounded-full bg-[#0f5c63]"
                                style={{
                                  width: `${Math.max(
                                    6,
                                    Math.min(100, entry.gabunganScore)
                                  )}%`,
                                }}
                              />
                            </div>
                          </div>
                        </td>

                        <td
                          className={`py-3 px-3.5 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] whitespace-nowrap ${
                            activeFilter === 'POIN'
                              ? 'font-extrabold text-[#0f5c63]'
                              : 'font-bold text-slate-900'
                          }`}
                        >
                          {formatNumberID(entry.poin)}
                        </td>

                        {/* Kolom 5: OS Perubahan (+ PAR Selesai) pada Bulanan vs Delinquency & OS PAR pada Tahunan */}
                        {!isTahunanPeriod ? (
                          <td
                            className="py-3 px-3.5 text-right tabular-nums whitespace-nowrap"
                            title={`OS Perubahan Bulanan: ${formatSignedRp(entry.delinkuensi)}${hasParSelesaiData ? ` | PAR Selesai: ${formatNumberID(entry.parSelesai)}` : ''}`}
                          >
                            <div
                              className={`inline-flex items-center justify-end gap-0.5 text-[15px] sm:text-base tracking-[-0.015em] ${
                                entry.delinkuensi > 0
                                  ? 'text-rose-600 font-extrabold'
                                  : entry.delinkuensi < 0
                                  ? 'text-emerald-700 font-extrabold'
                                  : 'text-slate-800 font-bold'
                              }`}
                            >
                              {entry.delinkuensi > 0 ? (
                                <ArrowUpRight className="w-3.5 h-3.5 shrink-0" />
                              ) : entry.delinkuensi < 0 ? (
                                <ArrowDownRight className="w-3.5 h-3.5 shrink-0" />
                              ) : null}
                              <span>{formatSignedRp(entry.delinkuensi)}</span>
                            </div>
                            {(hasParSelesaiData || entry.parSelesai > 0) && (
                              <div className="text-[11px] font-semibold text-slate-500 mt-0.5 tabular-nums">
                                PAR Selesai: {formatNumberID(entry.parSelesai)}
                              </div>
                            )}
                          </td>
                        ) : (
                          <td
                            className="py-3 px-3.5 text-right tabular-nums whitespace-nowrap"
                            title={`Delinquency Periode: ${formatSignedRp(entry.delinkuensi)} | OS Bermasalah: ${formatRupiah(entry.outstandingBermasalah)} (${formatNumberID(entry.parRatioPct, 2)}%)`}
                          >
                            <div
                              className={`inline-flex items-center justify-end gap-0.5 text-[15px] sm:text-base tracking-[-0.015em] ${
                                entry.delinkuensi > 0
                                  ? 'text-rose-600 font-extrabold'
                                  : entry.delinkuensi < 0
                                  ? 'text-emerald-700 font-extrabold'
                                  : 'text-slate-800 font-bold'
                              }`}
                            >
                              {entry.delinkuensi > 0 ? (
                                <ArrowUpRight className="w-3.5 h-3.5 shrink-0" />
                              ) : entry.delinkuensi < 0 ? (
                                <ArrowDownRight className="w-3.5 h-3.5 shrink-0" />
                              ) : null}
                              <span>{formatSignedRp(entry.delinkuensi)}</span>
                            </div>
                            <div
                              className={`text-[11px] mt-0.5 tabular-nums ${
                                entry.parRatioPct > 5
                                  ? 'text-rose-600 font-bold'
                                  : 'text-slate-500 font-semibold'
                              }`}
                            >
                              PAR:{' '}
                              {entry.outstandingBermasalah > 0
                                ? formatCompactRpUnsigned(
                                    entry.outstandingBermasalah
                                  )
                                : 'Rp 0'}{' '}
                              ({formatNumberID(entry.parRatioPct, 2)}%)
                            </div>
                          </td>
                        )}

                        {/* Kolom 6: Net Anggota (+ Monitoring) pada Bulanan vs Net Anggota + Member & Klien pada Tahunan */}
                        {!isTahunanPeriod ? (
                          <td
                            className="py-3 px-3.5 text-center tabular-nums whitespace-nowrap"
                            title={`Net Anggota Bulanan: ${formatSignedAgt(entry.netAnggota)}${hasMonitoringData ? ` | Monitoring: ${formatNumberID(entry.monitoringCount)}` : ''}`}
                          >
                            <div
                              className={`text-[15px] sm:text-base tracking-[-0.015em] ${
                                entry.netAnggota > 0
                                  ? 'text-emerald-700 font-extrabold'
                                  : entry.netAnggota < 0
                                  ? 'text-rose-600 font-extrabold'
                                  : 'text-slate-800 font-bold'
                              }`}
                            >
                              {formatSignedAgt(entry.netAnggota)}
                            </div>
                            {hasMonitoringData && (
                              <div className="text-[11px] font-semibold text-slate-500 mt-0.5 tabular-nums">
                                Monitoring: {formatNumberID(entry.monitoringCount)}
                              </div>
                            )}
                          </td>
                        ) : (
                          <td
                            className="py-3 px-3.5 text-center tabular-nums whitespace-nowrap"
                            title={
                              hasMemberData
                                ? `Net Anggota: ${formatSignedAgt(entry.netAnggota)} | Member: ${formatNumberID(entry.jumlahMember)} | Klien: ${formatNumberID(entry.jumlahClient)}`
                                : `Net Anggota: ${formatSignedAgt(entry.netAnggota)} | Klien: ${formatNumberID(entry.jumlahClient)}`
                            }
                          >
                            <div
                              className={`text-[15px] sm:text-base tracking-[-0.015em] ${
                                entry.netAnggota > 0
                                  ? 'text-emerald-700 font-extrabold'
                                  : entry.netAnggota < 0
                                  ? 'text-rose-600 font-extrabold'
                                  : 'text-slate-800 font-bold'
                              }`}
                            >
                              {formatSignedAgt(entry.netAnggota)}
                            </div>
                            {(hasMemberData || hasClientData) && (
                              <div className="text-[11px] font-semibold text-slate-500 mt-0.5 tabular-nums">
                                {hasMemberData
                                  ? `Mbr ${formatNumberID(entry.jumlahMember)} · Klien ${formatNumberID(entry.jumlahClient)}`
                                  : `Klien ${formatNumberID(entry.jumlahClient)}`}
                              </div>
                            )}
                          </td>
                        )}

                        {/* Kolom 7: OS Pokok TPK pada Bulanan vs Outstanding + Disburse pada Tahunan */}
                        {!isTahunanPeriod ? (
                          <td
                            className="py-3 px-3.5 text-right tabular-nums whitespace-nowrap"
                            title={`OS Pokok TPK Bulanan: ${formatRupiah(entry.osPokokTpk)}${entry.tpkCount > 0 ? ` | Jumlah TPK: ${formatNumberID(entry.tpkCount)}` : ''}`}
                          >
                            <div
                              className={`text-[15px] sm:text-base tracking-[-0.015em] ${
                                entry.osPokokTpk > 0
                                  ? activeFilter === 'TPK'
                                    ? 'font-extrabold text-[#0f5c63]'
                                    : 'font-bold text-slate-900'
                                  : 'font-bold text-slate-400'
                              }`}
                            >
                              {entry.osPokokTpk > 0
                                ? formatRupiah(entry.osPokokTpk)
                                : 'Rp 0'}
                            </div>
                            {entry.tpkCount > 0 && (
                              <div className="text-[11px] font-semibold text-slate-500 mt-0.5 tabular-nums">
                                {formatNumberID(entry.tpkCount)} TPK
                              </div>
                            )}
                          </td>
                        ) : (
                          <td
                            className="py-3 px-3.5 text-right tabular-nums whitespace-nowrap"
                            title={
                              showDisburseSlot
                                ? `Outstanding: ${formatRupiah(entry.outstanding)} | Disburse: ${formatRupiah(entry.disburse)}`
                                : `Outstanding: ${formatRupiah(entry.outstanding)} | OS Pokok TPK: ${formatRupiah(entry.osPokokTpk)}`
                            }
                          >
                            <div
                              className={`text-[15px] sm:text-base tracking-[-0.015em] ${
                                entry.outstanding > 0
                                  ? activeFilter === 'OUTSTANDING'
                                    ? 'font-extrabold text-[#0f5c63]'
                                    : 'font-bold text-slate-900'
                                  : 'font-bold text-slate-400'
                              }`}
                            >
                              {entry.outstanding > 0
                                ? formatRupiah(entry.outstanding)
                                : '-'}
                            </div>
                            <div
                              className={`text-[11px] mt-0.5 tabular-nums ${
                                activeFilter === 'DISBURSE'
                                  ? 'text-[#0f5c63] font-bold'
                                  : 'text-slate-500 font-semibold'
                              }`}
                            >
                              {showDisburseSlot
                                ? `Disb: ${
                                    entry.disburse > 0
                                      ? formatCompactRpUnsigned(entry.disburse)
                                      : '-'
                                  }`
                                : `TPK: ${
                                    entry.osPokokTpk > 0
                                      ? formatCompactRpUnsigned(entry.osPokokTpk)
                                      : 'Rp 0'
                                  }`}
                            </div>
                          </td>
                        )}

                        <td className="py-3 pl-3.5 pr-4 text-center">
                          <span
                            className={`inline-flex items-center justify-center px-2.5 py-1 rounded-lg border text-[11px] font-bold whitespace-nowrap ${stStyle.badgeClass}`}
                          >
                            {entry.status}
                          </span>
                        </td>
                      </tr>

                      {/* Expandable Staff Performance Visualization Row */}
                      {isExpanded && (
                        <tr className="bg-slate-50/90">
                          <td colSpan={8} className="p-3.5 sm:p-4">
                            <div className="animate-klasemen grid grid-cols-1 lg:grid-cols-12 gap-3.5 items-stretch">
                              {/* Left: Category Ranks + Concise 1-Line Note */}
                              <div className="lg:col-span-5 flex flex-col justify-between gap-2.5">
                                <div className="space-y-2.5">
                                  <div className="flex flex-wrap items-center justify-between gap-2">
                                    <span className="text-xs font-extrabold text-slate-900">
                                      Posisi Peringkat · {entry.nama}
                                    </span>
                                    {canOpenPopup ? (
                                      <button
                                        type="button"
                                        onClick={(e) => {
                                          e.stopPropagation();
                                          onOpenStaffDetail?.(
                                            entry.nama,
                                            buildPopupFallback(entry)
                                          );
                                        }}
                                        className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-[#004d4d] hover:bg-[#003b3b] text-white text-[11px] font-bold transition-colors cursor-pointer whitespace-nowrap"
                                      >
                                        <ExternalLink className="w-3.5 h-3.5 shrink-0" />
                                        <span>Detail &amp; Misi Staf</span>
                                        {activeMissions > 0 && (
                                          <span className="px-1.5 py-0.2 rounded bg-amber-400 text-amber-950 text-[10px] font-extrabold tabular-nums">
                                            {activeMissions}
                                          </span>
                                        )}
                                      </button>
                                    ) : (
                                      <span className="text-[11px] font-medium text-slate-500 tabular-nums">
                                        Skor {formatNumberID(entry.gabunganScore, 1)}/100
                                      </span>
                                    )}
                                  </div>

                                  <div className="grid grid-cols-3 sm:grid-cols-6 lg:grid-cols-3 gap-2">
                                    {[
                                      {
                                        label: 'Gabungan',
                                        rank: entry.rankGabungan,
                                        filter: 'GABUNGAN' as const,
                                      },
                                      {
                                        label: 'Poin',
                                        rank: entry.rankPoin,
                                        filter: 'POIN' as const,
                                      },
                                      {
                                        label: isTahunanPeriod
                                          ? 'PAR'
                                          : 'OS Perub.',
                                        rank: entry.rankDelinkuensi,
                                        filter: 'DELINKUENSI' as const,
                                      },
                                      {
                                        label: isTahunanPeriod
                                          ? 'Anggota'
                                          : 'Net Agt',
                                        rank: entry.rankNetAnggota,
                                        filter: 'NET_ANGGOTA' as const,
                                      },
                                      ...(availableFilterTabs.some(
                                        (t) => t.id === 'TPK'
                                      )
                                        ? [
                                            {
                                              label: 'OS TPK',
                                              rank: entry.rankTpk,
                                              filter: 'TPK' as const,
                                            },
                                          ]
                                        : []),
                                      ...(availableFilterTabs.some(
                                        (t) => t.id === 'OUTSTANDING'
                                      )
                                        ? [
                                            {
                                              label: 'OS',
                                              rank: entry.rankOutstanding,
                                              filter: 'OUTSTANDING' as const,
                                            },
                                          ]
                                        : []),
                                      ...(availableFilterTabs.some(
                                        (t) => t.id === 'DISBURSE'
                                      )
                                        ? [
                                            {
                                              label: 'Disburse',
                                              rank: entry.rankDisburse,
                                              filter: 'DISBURSE' as const,
                                            },
                                          ]
                                        : []),
                                    ].map((rItem) => (
                                      <button
                                        key={rItem.label}
                                        type="button"
                                        onClick={(e) => {
                                          e.stopPropagation();
                                          setActiveFilter(rItem.filter);
                                        }}
                                        className={`rounded-xl border p-2 text-center transition-colors cursor-pointer ${
                                          activeFilter === rItem.filter
                                            ? 'bg-[#0f5c63] text-white border-[#0f5c63]'
                                            : 'bg-white text-slate-700 border-slate-200 hover:border-teal-300'
                                        }`}
                                      >
                                        <div className="text-[10px] opacity-80">
                                          {rItem.label}
                                        </div>
                                        <div className="text-xs sm:text-sm font-mono font-extrabold tabular-nums mt-0.5">
                                          #{rItem.rank}
                                        </div>
                                      </button>
                                    ))}
                                  </div>
                                </div>

                                <div
                                  className="bg-white rounded-xl border border-slate-200/80 px-3 py-2 text-[11px] text-slate-600 truncate"
                                  title={getStaffInsight(entry, period)}
                                >
                                  {getStaffInsight(entry, period)}
                                </div>
                              </div>

                              {/* Right: Visualisasi Kinerja (Comparative Bar Chart vs Branch Average) */}
                              <div className="lg:col-span-7 bg-white rounded-xl border border-slate-200/80 p-3.5 sm:p-4 flex flex-col justify-between gap-3">
                                <div className="flex flex-wrap items-center justify-between gap-2">
                                  <div className="flex items-center gap-2">
                                    <span className="text-xs font-extrabold text-slate-900">
                                      Visualisasi Kinerja
                                    </span>
                                    <span className="text-[11px] text-slate-400">
                                      ·
                                    </span>
                                    <span className="inline-flex items-center gap-1.5 text-[10px] font-medium text-slate-500">
                                      <span className="inline-block w-0.5 h-2.5 bg-slate-700 rounded-full" />
                                      <span>Rata Cabang</span>
                                    </span>
                                  </div>
                                  <div className="flex items-baseline gap-2 tabular-nums">
                                    <span className="text-[11px] text-slate-500">
                                      Skor Total
                                    </span>
                                    <span className="text-sm font-mono font-extrabold text-[#0f5c63]">
                                      {formatNumberID(entry.gabunganScore, 1)}
                                      <span className="text-[10px] font-normal text-slate-400">
                                        /100
                                      </span>
                                    </span>
                                    {(() => {
                                      const diff = Number(
                                        (
                                          entry.gabunganScore -
                                          branchTotals.avgScore
                                        ).toFixed(1)
                                      );
                                      if (diff === 0) return null;
                                      return (
                                        <span
                                          className={`text-[10px] font-mono font-bold ${
                                            diff > 0
                                              ? 'text-emerald-700'
                                              : 'text-rose-600'
                                          }`}
                                        >
                                          {diff > 0 ? '+' : ''}
                                          {formatNumberID(diff, 1)} vs rata
                                        </span>
                                      );
                                    })()}
                                  </div>
                                </div>

                                <div className="space-y-3">
                                  {(isTahunanPeriod
                                    ? [
                                        {
                                          id: 'poin',
                                          label: 'Poin Kinerja',
                                          score: entry.poinScore,
                                          avg: branchTotals.avgPoinScore,
                                          metricText: `${formatNumberID(entry.poin)} poin`,
                                          barClass: 'bg-[#0f5c63]',
                                        },
                                        {
                                          id: 'par',
                                          label: 'Kualitas & Kendali PAR',
                                          score: entry.parQualityScore,
                                          avg: branchTotals.avgParQualityScore,
                                          metricText: `PAR ${formatNumberID(entry.parRatioPct, 2)}%`,
                                          barClass:
                                            entry.parRatioPct > 5 ||
                                            entry.delinkuensi > 0
                                              ? 'bg-rose-500'
                                              : 'bg-emerald-500',
                                        },
                                        ...(hasPortfolioPillar
                                          ? [
                                              {
                                                id: 'portfolio',
                                                label: showDisburseSlot
                                                  ? 'Portofolio OS & Disburse'
                                                  : 'Portofolio Outstanding',
                                                score:
                                                  entry.portfolioDisburseScore,
                                                avg: branchTotals.avgPortfolioDisburseScore,
                                                metricText: showDisburseSlot
                                                  ? `OS ${
                                                      entry.outstanding > 0
                                                        ? formatCompactRpUnsigned(
                                                            entry.outstanding
                                                          ).replace('Rp ', '')
                                                        : '-'
                                                    } · Disb ${
                                                      entry.disburse > 0
                                                        ? formatCompactRpUnsigned(
                                                            entry.disburse
                                                          ).replace('Rp ', '')
                                                        : '-'
                                                    }`
                                                  : `OS ${
                                                      entry.outstanding > 0
                                                        ? formatCompactRpUnsigned(
                                                            entry.outstanding
                                                          ).replace('Rp ', '')
                                                        : '-'
                                                    } · TPK ${
                                                      entry.osPokokTpk > 0
                                                        ? formatCompactRpUnsigned(
                                                            entry.osPokokTpk
                                                          ).replace('Rp ', '')
                                                        : '0'
                                                    }`,
                                                barClass: 'bg-teal-600',
                                              },
                                            ]
                                          : []),
                                        {
                                          id: 'anggota',
                                          label: 'Anggota & Klien',
                                          score: entry.memberClientScore,
                                          avg: branchTotals.avgMemberClientScore,
                                          metricText: hasClientData
                                            ? `${formatSignedAgt(entry.netAnggota)} · ${formatNumberID(entry.jumlahClient)} klien`
                                            : formatSignedAgt(entry.netAnggota),
                                          barClass:
                                            entry.netAnggota < 0
                                              ? 'bg-amber-500'
                                              : 'bg-sky-500',
                                        },
                                      ]
                                    : [
                                        {
                                          id: 'poin',
                                          label: 'Poin Bulanan',
                                          score: entry.poinScore,
                                          avg: branchTotals.avgPoinScore,
                                          metricText: `${formatNumberID(entry.poin)} poin`,
                                          barClass: 'bg-[#0f5c63]',
                                        },
                                        {
                                          id: 'par',
                                          label: 'Kendali OS Perubahan & PAR',
                                          score: entry.parQualityScore,
                                          avg: branchTotals.avgParQualityScore,
                                          metricText: hasParSelesaiData
                                            ? `${formatCompactRp(entry.delinkuensi)} · ${formatNumberID(entry.parSelesai)} PAR selesai`
                                            : formatCompactRp(entry.delinkuensi),
                                          barClass:
                                            entry.delinkuensi > 0
                                              ? 'bg-rose-500'
                                              : 'bg-emerald-500',
                                        },
                                        {
                                          id: 'anggota',
                                          label: 'Pertumbuhan Net Anggota',
                                          score: entry.memberClientScore,
                                          avg: branchTotals.avgMemberClientScore,
                                          metricText: formatSignedAgt(
                                            entry.netAnggota
                                          ),
                                          barClass:
                                            entry.netAnggota < 0
                                              ? 'bg-amber-500'
                                              : 'bg-sky-500',
                                        },
                                        ...(hasPortfolioPillar
                                          ? [
                                              {
                                                id: 'tpk',
                                                label: hasTpkData
                                                  ? 'Realisasi OS TPK'
                                                  : 'Aktivitas Monitoring',
                                                score:
                                                  entry.portfolioDisburseScore,
                                                avg: branchTotals.avgPortfolioDisburseScore,
                                                metricText: hasTpkData
                                                  ? `${
                                                      entry.osPokokTpk > 0
                                                        ? formatCompactRpUnsigned(
                                                            entry.osPokokTpk
                                                          )
                                                        : 'Rp 0'
                                                    }${
                                                      hasMonitoringData
                                                        ? ` · ${formatNumberID(entry.monitoringCount)} mon`
                                                        : ''
                                                    }`
                                                  : `${formatNumberID(entry.monitoringCount)} monitoring`,
                                                barClass: 'bg-teal-600',
                                              },
                                            ]
                                          : []),
                                      ]
                                  ).map((item) => {
                                    const delta = item.score - item.avg;
                                    return (
                                      <div key={item.id} className="space-y-1">
                                        <div className="flex items-baseline justify-between gap-2 text-[11px]">
                                          <div className="flex items-baseline gap-2 min-w-0">
                                            <span className="font-bold text-slate-800 truncate">
                                              {item.label}
                                            </span>
                                            <span className="text-[10px] text-slate-500 font-mono tabular-nums truncate hidden sm:inline">
                                              {item.metricText}
                                            </span>
                                          </div>
                                          <div className="flex items-baseline gap-2 shrink-0 font-mono tabular-nums">
                                            <span
                                              className={`text-[10px] font-semibold ${
                                                delta > 0
                                                  ? 'text-emerald-700'
                                                  : delta < 0
                                                  ? 'text-rose-600'
                                                  : 'text-slate-400'
                                              }`}
                                            >
                                              {delta > 0
                                                ? `+${delta}`
                                                : delta < 0
                                                ? `${delta}`
                                                : '0'}
                                            </span>
                                            <span className="font-extrabold text-slate-900">
                                              {item.score}
                                              <span className="text-[10px] font-normal text-slate-400">
                                                /100
                                              </span>
                                            </span>
                                          </div>
                                        </div>

                                        <div
                                          className="relative h-2.5 w-full rounded-full bg-slate-100 overflow-visible"
                                          title={`${item.label}: ${item.score}/100 (${item.metricText}) · Rata cabang ${item.avg}/100`}
                                        >
                                          {/* Subtle scale guides at 25 / 50 / 75 */}
                                          <div className="pointer-events-none absolute inset-y-0 left-1/4 w-px bg-white/70" />
                                          <div className="pointer-events-none absolute inset-y-0 left-1/2 w-px bg-white/70" />
                                          <div className="pointer-events-none absolute inset-y-0 left-3/4 w-px bg-white/70" />
                                          <div
                                            className={`relative h-full rounded-full transition-all duration-300 ${item.barClass}`}
                                            style={{
                                              width: `${Math.max(
                                                4,
                                                Math.min(100, item.score)
                                              )}%`,
                                            }}
                                          />
                                          {item.avg > 0 && (
                                            <div
                                              className="absolute -top-0.5 h-3.5 w-0.5 rounded-full bg-slate-800/85 pointer-events-none"
                                              style={{
                                                left: `${Math.max(
                                                  2,
                                                  Math.min(98, item.avg)
                                                )}%`,
                                              }}
                                            />
                                          )}
                                        </div>

                                        <div className="text-[10px] text-slate-500 font-mono tabular-nums sm:hidden">
                                          {item.metricText}
                                        </div>
                                      </div>
                                    );
                                  })}
                                </div>
                              </div>
                            </div>
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  );
                })
              )}
            </tbody>

            {/* Branch Summary Total Row */}
            <tfoot className="bg-[#08383d] text-white font-extrabold sticky bottom-0 z-20 border-t-2 border-cyan-600">
              <tr>
                <td className="py-3.5 pl-3.5 pr-2 text-center text-cyan-200">
                  <Users className="w-4 h-4 mx-auto" />
                </td>
                <td className="py-3.5 px-3.5 sticky left-0 z-30 bg-[#08383d] sticky-col-shadow-dark">
                  <div className="text-xs sm:text-[13px] font-extrabold text-white">
                    {isTahunanPeriod
                      ? `TOTAL CABANG AKTIF (${allScoredEntries.length} Staf)`
                      : `TOTAL CABANG (${allScoredEntries.length} Staf)`}
                  </div>
                </td>
                <td className="py-3.5 px-3.5 text-right text-[13.5px] sm:text-[15px] font-extrabold tabular-nums tracking-[-0.01em] text-cyan-100 whitespace-nowrap">
                  Rata {formatNumberID(branchTotals.avgScore, 1)}
                </td>
                <td className="py-3.5 px-3.5 text-right text-[13.5px] sm:text-[15px] font-extrabold tabular-nums tracking-[-0.01em] text-white whitespace-nowrap">
                  {formatNumberID(branchTotals.totalPoin)}
                </td>
                {!isTahunanPeriod ? (
                  <>
                    <td className="py-3.5 px-3.5 text-right tabular-nums whitespace-nowrap">
                      <div
                        className={`inline-flex items-center justify-end gap-1 text-[13.5px] sm:text-[15px] font-extrabold tracking-[-0.01em] ${
                          branchTotals.totalDelinkuensi > 0
                            ? 'text-rose-300'
                            : 'text-emerald-300'
                        }`}
                      >
                        {branchTotals.totalDelinkuensi > 0 ? (
                          <TrendingUp className="w-3.5 h-3.5 shrink-0" />
                        ) : (
                          <TrendingDown className="w-3.5 h-3.5 shrink-0" />
                        )}
                        <span>
                          {formatSignedRp(branchTotals.totalDelinkuensi)}
                        </span>
                      </div>
                      {hasParSelesaiData && (
                        <div className="text-[11px] text-cyan-100/90 mt-0.5 font-semibold tabular-nums">
                          PAR Selesai:{' '}
                          {formatNumberID(branchTotals.totalParSelesai)}
                        </div>
                      )}
                    </td>
                    <td className="py-3.5 px-3.5 text-right tabular-nums whitespace-nowrap">
                      <div
                        className={`text-[13.5px] sm:text-[15px] font-extrabold tracking-[-0.01em] ${
                          branchTotals.totalNetAnggota < 0
                            ? 'text-rose-300'
                            : 'text-emerald-300'
                        }`}
                      >
                        {formatSignedAgt(branchTotals.totalNetAnggota)}
                      </div>
                      {hasMonitoringData && (
                        <div className="text-[11px] text-cyan-100/90 mt-0.5 font-semibold tabular-nums">
                          Monitoring:{' '}
                          {formatNumberID(branchTotals.totalMonitoringCount)}
                        </div>
                      )}
                    </td>
                    <td className="py-3.5 px-3.5 text-right tabular-nums text-white whitespace-nowrap">
                      <div className="text-[13.5px] sm:text-[15px] font-extrabold tracking-[-0.01em]">
                        {branchTotals.totalOsPokokTpk > 0
                          ? formatRupiah(branchTotals.totalOsPokokTpk)
                          : 'Rp 0'}
                      </div>
                      {branchTotals.totalTpkCount > 0 && (
                        <div className="text-[11px] text-cyan-100/90 mt-0.5 font-semibold tabular-nums">
                          {formatNumberID(branchTotals.totalTpkCount)} TPK
                        </div>
                      )}
                    </td>
                  </>
                ) : (
                  <>
                    <td className="py-3.5 px-3.5 text-right tabular-nums whitespace-nowrap">
                      <div
                        className={`inline-flex items-center justify-end gap-1 text-[13.5px] sm:text-[15px] font-extrabold tracking-[-0.01em] ${
                          branchTotals.totalDelinkuensi > 0
                            ? 'text-rose-300'
                            : 'text-emerald-300'
                        }`}
                      >
                        {branchTotals.totalDelinkuensi > 0 ? (
                          <TrendingUp className="w-3.5 h-3.5 shrink-0" />
                        ) : (
                          <TrendingDown className="w-3.5 h-3.5 shrink-0" />
                        )}
                        <span>
                          {formatSignedRp(branchTotals.totalDelinkuensi)}
                        </span>
                      </div>
                      <div className="text-[11px] text-cyan-100/90 mt-0.5 font-semibold tabular-nums">
                        PAR:{' '}
                        {formatCompactRpUnsigned(
                          branchTotals.totalOutstandingBermasalah
                        )}{' '}
                        ({formatNumberID(branchTotals.branchParRatioPct, 2)}%)
                      </div>
                    </td>
                    <td className="py-3.5 px-3.5 text-right tabular-nums whitespace-nowrap">
                      <div
                        className={`text-[13.5px] sm:text-[15px] font-extrabold tracking-[-0.01em] ${
                          branchTotals.totalNetAnggota < 0
                            ? 'text-rose-300'
                            : 'text-emerald-300'
                        }`}
                      >
                        {formatSignedAgt(branchTotals.totalNetAnggota)}
                      </div>
                      {(hasMemberData || hasClientData) && (
                        <div className="text-[11px] text-cyan-100/90 mt-0.5 font-semibold tabular-nums">
                          {hasMemberData
                            ? `Mbr ${formatNumberID(branchTotals.totalMember)} · Klien ${formatNumberID(branchTotals.totalClient)}`
                            : `Klien ${formatNumberID(branchTotals.totalClient)}`}
                        </div>
                      )}
                    </td>
                    <td className="py-3.5 px-3.5 text-right tabular-nums text-white whitespace-nowrap">
                      <div className="text-[13.5px] sm:text-[15px] font-extrabold tracking-[-0.01em]">
                        {branchTotals.totalOutstanding > 0
                          ? formatRupiah(branchTotals.totalOutstanding)
                          : '-'}
                      </div>
                      <div className="text-[11px] text-cyan-100/90 mt-0.5 font-semibold tabular-nums">
                        {showDisburseSlot
                          ? `Disb: ${
                              branchTotals.totalDisburse > 0
                                ? formatCompactRpUnsigned(
                                    branchTotals.totalDisburse
                                  )
                                : '-'
                            }`
                          : `TPK: ${
                              branchTotals.totalOsPokokTpk > 0
                                ? formatCompactRpUnsigned(
                                    branchTotals.totalOsPokokTpk
                                  )
                                : 'Rp 0'
                            }`}
                      </div>
                    </td>
                  </>
                )}
                <td className="py-3.5 pl-3.5 pr-4 text-center text-[11px] font-semibold text-cyan-100 whitespace-nowrap">
                  {statusCounts.Unggul + statusCounts.Stabil} Unggul/Stabil
                </td>
              </tr>
            </tfoot>
          </table>
        );

        const fullscreenContent =
          isTableFullscreen && typeof document !== 'undefined' ? (
            <>
              {/* Clean White Fullscreen Top Bar */}
              <div className="bg-white border-b border-slate-200 px-3.5 sm:px-5 py-2.5 flex flex-wrap items-center justify-between gap-2.5 shrink-0">
                <div className="flex items-center gap-2 min-w-0">
                  <Trophy className="w-4 h-4 text-[#0f5c63] shrink-0" />
                  <div className="min-w-0">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <h3 className="text-xs sm:text-sm font-extrabold text-slate-900 truncate">
                        Klasemen Cabang · {periodLabel}
                      </h3>
                      <span className="text-[11px] font-medium text-slate-500 tabular-nums shrink-0">
                        ({visibleTableRows.length}/{allScoredEntries.length} staf)
                      </span>
                    </div>
                  </div>
                </div>

                <div className="flex items-center gap-1.5 sm:gap-2 shrink-0 flex-wrap">
                  {/* Metric Switcher in Fullscreen */}
                  <div
                    role="tablist"
                    aria-label="Filter urutan klasemen layar penuh"
                    className="inline-flex rounded-lg bg-slate-100 p-0.5 gap-0.5 max-w-full overflow-x-auto"
                  >
                    {availableFilterTabs.map((tab) => {
                      const isActive = activeFilter === tab.id;
                      return (
                        <button
                          key={`fs_tab_${tab.id}`}
                          type="button"
                          role="tab"
                          aria-selected={isActive}
                          onClick={() => setActiveFilter(tab.id)}
                          className={`px-2 py-1 rounded-md text-[11px] font-bold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                            isActive
                              ? 'bg-[#0f5c63] text-white'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          {tab.shortLabel}
                        </button>
                      );
                    })}
                  </div>

                  {/* Horizontal scroll controls */}
                  <div className="hidden sm:inline-flex items-center rounded-lg border border-slate-200 bg-white overflow-hidden">
                    <button
                      type="button"
                      onClick={() =>
                        fsTableScrollRef.current?.scrollBy({
                          left: -260,
                          behavior: 'smooth',
                        })
                      }
                      className="px-2 py-1.5 text-slate-600 hover:bg-slate-100 cursor-pointer"
                      aria-label="Geser tabel ke kiri"
                      title="Geser kiri"
                    >
                      <ChevronLeft className="w-4 h-4" />
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        fsTableScrollRef.current?.scrollBy({
                          left: 260,
                          behavior: 'smooth',
                        })
                      }
                      className="px-2 py-1.5 text-slate-600 hover:bg-slate-100 border-l border-slate-200 cursor-pointer"
                      aria-label="Geser tabel ke kanan"
                      title="Geser kanan"
                    >
                      <ChevronRight className="w-4 h-4" />
                    </button>
                  </div>

                  {(isPortraitViewport || isCssLandscape) && (
                    <button
                      type="button"
                      onClick={() => void handleToggleFullscreenOrientation()}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl text-[11px] font-bold border transition-colors cursor-pointer whitespace-nowrap ${
                        isCssLandscape
                          ? 'bg-teal-50 border-teal-300 text-[#0f5c63]'
                          : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                      }`}
                      title={
                        isCssLandscape
                          ? 'Kembali ke orientasi potret'
                          : 'Putar ke tampilan lanskap'
                      }
                    >
                      <RotateCw className="w-3.5 h-3.5 shrink-0" />
                      <span>{isCssLandscape ? 'Potret' : 'Lanskap'}</span>
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={handleCloseFullscreen}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold transition-colors cursor-pointer whitespace-nowrap"
                  >
                    <Minimize2 className="w-3.5 h-3.5 shrink-0" />
                    <span>Keluar Layar Penuh</span>
                  </button>
                </div>
              </div>

              {/* Clean White Status Filter & Search Bar */}
              {renderStatusAndSearchToolbar(true)}

              {/* Scrollable Clean White Table Container */}
              <div
                ref={fsTableScrollRef}
                className="table-scroll-x flex-1 min-h-0 bg-white overflow-auto"
              >
                {renderLeaderboardTable(true)}
              </div>
            </>
          ) : null;

        const detailPanelId = `klasemen-detail-table-${period}`;

        return (
          <>
            <div>
              <div className="flex justify-start">
                <button
                  type="button"
                  onClick={() => setIsDetailTableOpen((prev) => !prev)}
                  aria-expanded={isDetailTableOpen}
                  aria-controls={detailPanelId}
                  className={`inline-flex items-center gap-2 px-4 py-2 rounded-xl border text-xs sm:text-[13px] font-bold transition-all duration-200 cursor-pointer min-h-[40px] ${
                    isDetailTableOpen
                      ? 'bg-teal-50/90 hover:bg-teal-100/80 border-teal-300 text-[#0f5c63] shadow-2xs'
                      : 'bg-white hover:bg-teal-50/70 border-slate-200 hover:border-teal-300 text-[#0f5c63] shadow-2xs'
                  }`}
                >
                  <span>
                    {isDetailTableOpen
                      ? 'Tutup Detail Klasemen'
                      : 'Lihat Detail Klasemen'}
                  </span>
                  <span className="text-[11px] font-semibold tabular-nums text-teal-700/80">
                    ({allScoredEntries.length} Staf)
                  </span>
                  <ChevronDown
                    className={`w-4 h-4 shrink-0 transition-transform duration-300 ${
                      isDetailTableOpen ? 'rotate-180' : 'rotate-0'
                    }`}
                  />
                </button>
              </div>

              <div
                id={detailPanelId}
                aria-hidden={!isDetailTableOpen}
                className={`grid transition-[grid-template-rows,opacity] duration-300 ease-out ${
                  isDetailTableOpen
                    ? 'grid-rows-[1fr] opacity-100'
                    : 'grid-rows-[0fr] opacity-0 pointer-events-none'
                }`}
              >
                <div className="overflow-hidden min-h-0">
                  <div className="pt-3.5">
                    <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden shadow-xs">
                      {renderStatusAndSearchToolbar(false)}

                      <div className="px-4 py-1.5 bg-slate-50/80 border-b border-slate-100 flex items-center justify-between text-[11px] text-slate-500 gap-2">
                        <span className="truncate">
                          Ketuk panah untuk visualisasi kinerja, atau tombol Detail di sampingnya untuk popup staf
                        </span>
                        <span className="hidden sm:inline tabular-nums shrink-0">
                          Menampilkan {visibleTableRows.length} dari {allScoredEntries.length} staf
                        </span>
                      </div>

                      {/* Responsive Table (8 clean paired columns covering all portfolio & performance metrics) */}
                      <div className="table-scroll-x max-h-[68vh] bg-white">
                        {!isTableFullscreen ? (
                          renderLeaderboardTable(false)
                        ) : (
                          <div className="py-12 px-4 text-center text-xs text-slate-400">
                            Tabel Klasemen sedang ditampilkan dalam mode Layar Penuh...
                          </div>
                        )}
                      </div>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {isTableFullscreen &&
              fullscreenContent &&
              typeof document !== 'undefined' &&
              createPortal(
                isCssLandscape ? (
                  <div className="fixed inset-0 z-[70] bg-white overflow-hidden">
                    <div className="landscape-rotate-shell bg-white flex flex-col">
                      {fullscreenContent}
                    </div>
                  </div>
                ) : (
                  <div className="fixed inset-0 z-[70] bg-white flex flex-col">
                    {fullscreenContent}
                  </div>
                ),
                document.body
              )}
          </>
        );
      })()}
    </div>
  );
}

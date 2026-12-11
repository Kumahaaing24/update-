import { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertTriangle,
  Award,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Circle,
  Crown,
  Flame,
  Lock,
  Maximize2,
  RotateCcw,
  Settings2,
  ShieldCheck,
  SlidersHorizontal,
  Star,
  Target,
  Trash2,
  TrendingDown,
  TrendingUp,
  Trophy,
  Users,
  Wallet,
  X,
} from 'lucide-react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  ReferenceLine,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import { getStaffMissionDocId } from '../services/branchSync';
import type {
  ExcelSheetsMap,
  GenericSheetRow,
  LainLainRangeConfig,
  ProgresChartMetric,
  ProgresPeriod,
  RekapRow,
  RekapSheetConfig,
  StaffMissionBoard,
  UserProfile,
} from '../types/branch';
import {
  formatNumberID,
  formatRupiah,
  isStrictDateLikeValue,
  parseNumericValue,
} from '../utils/formatters';
import {
  createGlobalStaffSessionFilter,
  DEFAULT_REKAP_SHEET_CONFIG,
  excelColLetterToIndex,
  extractRekapSheetData,
  getRekapCellByCol,
  getSheetRowsCaseInsensitive,
  indexToExcelColLetter,
  isSummaryRow,
  sanitizeExcelColLetter,
  sanitizeRekapSheetConfig,
} from '../utils/excelParser';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { FullscreenTablePortal } from './TableFullscreenWrapper';
import { TableCustomizeModal } from './TableCustomizeModal';
import { LainLainDynamicSection } from './LainLainDynamicSection';
import { ProgresKlasemenSection } from './ProgresKlasemenSection';
import { TahunanOpsBulananSection } from './TahunanOpsBulananSection';
import { TwoLineDateCell } from './TwoLineDateCell';

interface ProgresViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  isManagerOrAdmin?: boolean;
  readOnly?: boolean;
  fullscreen?: boolean;
  onSetFullscreen?: (open: boolean) => void;
  staffMissions?: Record<string, StaffMissionBoard>;
  onAddStaffMission?: (staffName: string, text: string) => void | Promise<void>;
  onDeleteStaffMission?: (staffName: string, missionId: string) => void | Promise<void>;
  onToggleStaffMission?: (staffName: string, missionId: string) => void | Promise<void>;
  lainLainRange?: LainLainRangeConfig;
  onApplyLainLainRange?: (nextRange: LainLainRangeConfig) => void | Promise<void>;
  onResetLainLainRange?: () => void | Promise<void>;
  bulananConfig?: RekapSheetConfig;
  onApplyBulananConfig?: (nextCfg: RekapSheetConfig) => void | Promise<void>;
  onResetBulananConfig?: () => void | Promise<void>;
  tahunanConfig?: RekapSheetConfig;
  onApplyTahunanConfig?: (nextCfg: RekapSheetConfig) => void | Promise<void>;
  onResetTahunanConfig?: () => void | Promise<void>;
}

interface TahunanStaffData {
  key: string;
  name: string;
  center: string;
  group: string;
  jumlahMember: number;
  anggotaTidakBayar: number;
  disburse: number;
  os: number;
  parAmount: number;
  parPct: number;
  seharusnya: number;
  riilDibayar: number;
  simpananWajib: number;
  simpananSukarela: number;
  simpananHariRaya: number;
  saver: number;
  totalSimpanan: number;
}

// Pemetaan kolom sheet SPL (rentang kolom A=0 sampai AG=32, Baris 1 Header, Baris 2+ Data Staf)
const SPL_MAX_COL_COUNT = 33; // A (0) .. AG (32)

const SPL_TAHUNAN_COL = {
  nama: 0, // A - Dusun Name (Nama Staf Lapang)
  center: 1, // B - Jumlah Center
  group: 2, // C - Jumlah Group
  jumlahMember: 3, // D - Jumlah Member
  anggotaTidakBayar: 11, // L - Anggota Tidak Bayar
  disburse: 14, // O - Disburse
  os: 15, // P - Outstanding
  parAmount: 16, // Q - Outstanding Bermasalah
  parPct: 17, // R - PAR %
  seharusnya: 18, // S - Seharusnya
  riilDibayar: 19, // T - Riil di Bayar
  simpananStart: 20, // U - Awal rentang Simpanan (U..AA)
  simpananWajib: 20, // U - Simpanan Wajib
  simpananSukarela: 21, // V - Simpanan Sukarela
  simpananHariRaya: 26, // AA - Simpanan Hari Raya
  simpananEnd: 26, // AA - Akhir rentang Simpanan (U..AA)
  saver: 31, // AF - Saver
} as const;

function normalizeSplHeaderText(val: unknown): string {
  return String(val ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

function getSplTahunanCell(
  row: GenericSheetRow,
  colIndex: number,
  fallbackHeaders: string[] = []
): unknown {
  if (Array.isArray(row._cols) && colIndex < SPL_MAX_COL_COUNT) {
    const val = row._cols[colIndex];
    if (val !== undefined && val !== null && val !== '') {
      return val;
    }
    if (colIndex < row._cols.length) {
      return val ?? '';
    }
  }

  if (fallbackHeaders.length > 0) {
    const normalizedFallbacks = fallbackHeaders.map((h) =>
      normalizeSplHeaderText(h)
    );
    for (const [k, v] of Object.entries(row)) {
      if (k.startsWith('_')) continue;
      if (normalizedFallbacks.includes(normalizeSplHeaderText(k))) {
        return v;
      }
    }
  }
  return '';
}

function parseSplParPct(rawVal: unknown, os: number, parAmount: number): number {
  const computed = os > 0 ? (parAmount / os) * 100 : 0;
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

function isSplNonStaffName(val: unknown): boolean {
  const s = String(val || '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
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
    s === 'TOTAL CABANG'
  ) {
    return true;
  }
  return (
    s.startsWith('TOTAL ') ||
    s.startsWith('SUBTOTAL ') ||
    s.startsWith('GRAND TOTAL') ||
    s.startsWith('JUMLAH ')
  );
}

interface RekapSheetConfigDraft {
  startCol: string;
  endCol: string;
  headerRow: string;
  dataStartRow: string;
  namaStaf: string;
  parSelesai: string;
  osPerubahan: string;
  osPokokTpk: string;
  netAnggota: string;
  totalPoin: string;
}

function toRekapConfigDraft(cfg: RekapSheetConfig): RekapSheetConfigDraft {
  return {
    startCol: cfg.startCol,
    endCol: cfg.endCol,
    headerRow: String(cfg.headerRow),
    dataStartRow: String(cfg.dataStartRow),
    namaStaf: cfg.namaStaf,
    parSelesai: cfg.parSelesai,
    osPerubahan: cfg.osPerubahan,
    osPokokTpk: cfg.osPokokTpk,
    netAnggota: cfg.netAnggota,
    totalPoin: cfg.totalPoin,
  };
}

const KEY_COLUMN_FIELDS: ReadonlyArray<{
  key: keyof Pick<
    RekapSheetConfig,
    | 'namaStaf'
    | 'parSelesai'
    | 'osPerubahan'
    | 'osPokokTpk'
    | 'netAnggota'
    | 'totalPoin'
  >;
  label: string;
  placeholder: string;
}> = [
  { key: 'namaStaf', label: 'Nama Staf', placeholder: 'A' },
  { key: 'parSelesai', label: 'PAR Selesai', placeholder: 'E' },
  { key: 'osPerubahan', label: 'OS Perubahan', placeholder: 'F' },
  { key: 'osPokokTpk', label: 'OS Pokok TPK', placeholder: 'J' },
  { key: 'netAnggota', label: 'Net Anggota', placeholder: 'L' },
  { key: 'totalPoin', label: 'Total Poin', placeholder: 'P' },
];

interface ActiveColumn {
  key: string;
  index: number;
  label: string;
  isText: boolean;
  isDate?: boolean;
  isPercent: boolean;
  isStickyName?: boolean;
  isOsPerubahan?: boolean;
  isNetAnggota?: boolean;
  isPoin?: boolean;
  isFlexible?: boolean;
  widthPx: number;
  thClass: string;
  tdClass: string;
}

function getActiveColRawValue(row: RekapRow, col: ActiveColumn): unknown {
  const cols = Array.isArray(row._cols) ? row._cols : [];
  return cols[col.index] !== undefined && cols[col.index] !== null
    ? cols[col.index]
    : '';
}

function shouldSkipAutoHeader(headerText: string): boolean {
  const upper = String(headerText || '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (!upper || /^(KOLOM|COL)[_\s]*\d+$/i.test(upper)) {
    return true;
  }
  return (
    upper === 'TEAM' ||
    upper === 'TIM' ||
    upper.startsWith('TEAM ') ||
    upper.startsWith('TIM ') ||
    upper === 'BAGIAN 1' ||
    upper === 'BAGIAN1' ||
    upper === 'BAGIAN 2' ||
    upper === 'BAGIAN2'
  );
}

function isNumericAutoCell(val: unknown): boolean {
  if (typeof val === 'number') return Number.isFinite(val);
  const s = String(val ?? '').trim();
  if (!s || s === '-' || s === '—') return false;
  const stripped = s.replace(/%/g, '').replace(/^Rp\.?\s*/i, '').trim();
  return /^[-+]?[\d.,]+$/.test(stripped);
}

function computeAutoRekapColumnMeta(
  headerText: string,
  colIdx: number,
  rowsData: RekapRow[],
  keyIndices: {
    namaStafIdx: number;
    osPerubahanIdx: number;
    netAnggotaIdx: number;
    totalPoinIdx: number;
  }
): Omit<ActiveColumn, 'key' | 'index' | 'label'> {
  const cleanHeader = String(headerText || '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const upper = cleanHeader.toUpperCase();
  const words = cleanHeader.split(/\s+/).filter(Boolean);
  const longestHeaderWord = words.reduce(
    (max, w) => Math.max(max, w.length),
    0
  );
  const wrappedHeaderChars = Math.max(
    longestHeaderWord,
    Math.ceil(cleanHeader.length / 2)
  );
  const headerMinWidth = Math.round(
    Math.min(wrappedHeaderChars, 18) * 6.8 + 32
  );

  const isStickyName = colIdx === keyIndices.namaStafIdx;
  const isOsPerubahan = colIdx === keyIndices.osPerubahanIdx;
  const isNetAnggota = colIdx === keyIndices.netAnggotaIdx;
  const isPoin = colIdx === keyIndices.totalPoinIdx;

  if (isStickyName) {
    return {
      isText: true,
      isPercent: false,
      isStickyName: true,
      isFlexible: true,
      widthPx: Math.max(152, Math.min(200, headerMinWidth)),
      thClass: 'px-3.5 text-left leading-snug whitespace-normal',
      tdClass:
        'px-3.5 text-left font-bold text-slate-900 truncate max-w-[210px]',
    };
  }

  const isPercent =
    upper.includes('%') || /\b(PERSEN|PERSENTASE)\b/.test(upper);

  if (isPercent) {
    let maxPctLen = 6;
    let sumPct = 0;
    rowsData.forEach((r) => {
      const raw = Array.isArray(r._cols) ? r._cols[colIdx] : '';
      if (raw !== '' && raw !== null && raw !== undefined) {
        const num = parseNumericValue(raw);
        sumPct += num;
        const formattedLen = `${formatNumberID(num, 2)}%`.length;
        if (formattedLen > maxPctLen) maxPctLen = formattedLen;
      }
    });
    const totalPctLen = `${formatNumberID(sumPct, 2)}%`.length;
    if (totalPctLen > maxPctLen) maxPctLen = totalPctLen;

    const widthPx = Math.max(
      96,
      Math.min(156, Math.max(Math.round(maxPctLen * 7.4 + 28), headerMinWidth))
    );
    return {
      isText: false,
      isPercent: true,
      widthPx,
      thClass: 'px-3.5 text-right leading-snug whitespace-normal',
      tdClass: 'px-3.5 text-right font-mono tabular-nums whitespace-nowrap',
    };
  }

  const nonEmptyVals: unknown[] = [];
  rowsData.forEach((r) => {
    const raw = Array.isArray(r._cols) ? r._cols[colIdx] : '';
    if (raw !== '' && raw !== null && raw !== undefined && String(raw).trim() !== '') {
      nonEmptyVals.push(raw);
    }
  });

  const dateCount = nonEmptyVals.filter((v) =>
    isStrictDateLikeValue(v, cleanHeader)
  ).length;
  if (
    !isOsPerubahan &&
    !isNetAnggota &&
    !isPoin &&
    nonEmptyVals.length > 0 &&
    dateCount / nonEmptyVals.length >= 0.5
  ) {
    return {
      isText: true,
      isDate: true,
      isPercent: false,
      widthPx: Math.max(118, Math.min(156, headerMinWidth)),
      thClass: 'px-3.5 text-center leading-snug whitespace-normal',
      tdClass: 'px-3.5 text-center whitespace-nowrap',
    };
  }

  const numericCount = nonEmptyVals.filter(isNumericAutoCell).length;
  const isTextByValues =
    nonEmptyVals.length > 0
      ? numericCount / nonEmptyVals.length < 0.5
      : /\b(NAMA|KETERANGAN|CATATAN|STATUS|KET|AREA|WILAYAH|PRODUK|JENIS|HARI|TANGGAL|TGL)\b/.test(
          upper
        );

  if (isTextByValues && !isOsPerubahan && !isNetAnggota && !isPoin) {
    let maxTextLen = cleanHeader.length;
    nonEmptyVals.forEach((v) => {
      const len = String(v).trim().length;
      if (len > maxTextLen) maxTextLen = len;
    });
    const widthPx = Math.max(
      124,
      Math.min(220, Math.max(Math.round(maxTextLen * 6.8 + 30), headerMinWidth))
    );
    return {
      isText: true,
      isPercent: false,
      widthPx,
      thClass: 'px-3.5 text-left leading-snug whitespace-normal',
      tdClass:
        'px-3.5 text-left text-slate-700 font-medium truncate max-w-[220px]',
    };
  }

  let maxDigits = 1;
  let sumVal = 0;
  const hasPlusPrefix = isOsPerubahan || isNetAnggota;

  nonEmptyVals.forEach((raw) => {
    const num = parseNumericValue(raw);
    if (!Number.isNaN(num)) {
      sumVal += num;
      const formattedLen =
        formatNumberID(num).length + (hasPlusPrefix && num > 0 ? 1 : 0);
      if (formattedLen > maxDigits) maxDigits = formattedLen;
    }
  });

  const totalLen =
    formatNumberID(sumVal).length + (hasPlusPrefix && sumVal > 0 ? 1 : 0);
  if (totalLen > maxDigits) maxDigits = totalLen;

  const valueWidth = Math.round(maxDigits * 7.8 + 30);
  const widthPx = Math.max(88, Math.min(176, Math.max(valueWidth, headerMinWidth)));

  return {
    isText: false,
    isPercent: false,
    isOsPerubahan,
    isNetAnggota,
    isPoin,
    widthPx,
    thClass: 'px-3.5 text-right leading-snug whitespace-normal',
    tdClass: 'px-3.5 text-right font-mono tabular-nums whitespace-nowrap',
  };
}

function formatCompactAxisID(value: number, isCurrency: boolean): string {
  const abs = Math.abs(value);
  const sign = value < 0 ? '-' : '';
  if (abs >= 1_000_000_000) {
    return `${sign}${(abs / 1_000_000_000).toFixed(1).replace('.', ',')} M`;
  }
  if (abs >= 1_000_000) {
    return `${sign}${(abs / 1_000_000).toFixed(1).replace('.', ',')} Jt`;
  }
  if (abs >= 1_000 && isCurrency) {
    return `${sign}${(abs / 1_000).toFixed(0)} Rb`;
  }
  return `${sign}${formatNumberID(abs)}`;
}

interface ChartDatum {
  nama: string;
  shortName: string;
  capaian: number;
  isPositiveStyle: boolean;
}

export function ProgresView({
  sheets,
  profile,
  isManagerOrAdmin,
  readOnly = false,
  fullscreen: controlledFullscreen,
  onSetFullscreen,
  staffMissions = {},
  onAddStaffMission,
  onDeleteStaffMission,
  onToggleStaffMission,
  lainLainRange,
  onApplyLainLainRange,
  onResetLainLainRange,
  bulananConfig,
  onApplyBulananConfig,
  onResetBulananConfig,
  tahunanConfig,
  onApplyTahunanConfig,
  onResetTahunanConfig,
}: ProgresViewProps) {
  const { canCustomizeTables, tableCustomizations } = useTableCustomization();
  const [period, setPeriod] = useState<ProgresPeriod>('BULANAN');
  const [activeTab, setActiveTab] = useState<'BULANAN' | 'TAHUNAN' | 'KLASEMEN'>('BULANAN');
  const [chartMetric, setChartMetric] = useState<ProgresChartMetric>('POIN');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [localFullscreen, setLocalFullscreen] = useState<boolean>(false);
  const [customizeModalOpen, setCustomizeModalOpen] = useState<boolean>(false);
  const [selectedTahunanStaff, setSelectedTahunanStaff] =
    useState<TahunanStaffData | null>(null);
  const [missionDraft, setMissionDraft] = useState<string>('');
  const [bulananPanelOpen, setBulananPanelOpen] = useState<boolean>(false);
  const [tahunanPanelOpen, setTahunanPanelOpen] = useState<boolean>(false);

  const activeTableId =
    period === 'BULANAN' ? 'progres_bulanan' : 'progres_tahunan';
  const activeTableCustomization = tableCustomizations[activeTableId];

  const effectiveBulananConfig = useMemo(
    () => sanitizeRekapSheetConfig(bulananConfig),
    [bulananConfig]
  );
  const effectiveTahunanConfig = useMemo(
    () => sanitizeRekapSheetConfig(tahunanConfig),
    [tahunanConfig]
  );
  const activePeriodConfig =
    period === 'BULANAN' ? effectiveBulananConfig : effectiveTahunanConfig;
  const effectiveTablePeriodConfig = useMemo<RekapSheetConfig>(() => {
    if (!activeTableCustomization) return activePeriodConfig;
    return sanitizeRekapSheetConfig({
      ...activePeriodConfig,
      startCol: activeTableCustomization.startCol || activePeriodConfig.startCol,
      endCol: activeTableCustomization.endCol || activePeriodConfig.endCol,
      headerRow:
        activeTableCustomization.headerRow || activePeriodConfig.headerRow,
      dataStartRow:
        activeTableCustomization.dataStartRow || activePeriodConfig.dataStartRow,
    });
  }, [activePeriodConfig, activeTableCustomization]);
  const effectiveSheetName =
    activeTableCustomization?.sheet?.trim() || period;
  const activePanelOpen =
    period === 'BULANAN' ? bulananPanelOpen : tahunanPanelOpen;

  const [draftBulanan, setDraftBulanan] = useState<RekapSheetConfigDraft>(() =>
    toRekapConfigDraft(effectiveBulananConfig)
  );
  const [draftTahunan, setDraftTahunan] = useState<RekapSheetConfigDraft>(() =>
    toRekapConfigDraft(effectiveTahunanConfig)
  );

  useEffect(() => {
    setDraftBulanan(toRekapConfigDraft(effectiveBulananConfig));
  }, [effectiveBulananConfig]);

  useEffect(() => {
    setDraftTahunan(toRekapConfigDraft(effectiveTahunanConfig));
  }, [effectiveTahunanConfig]);

  const activeDraft = period === 'BULANAN' ? draftBulanan : draftTahunan;

  const handleToggleActivePanel = () => {
    if (period === 'BULANAN') {
      setBulananPanelOpen((prev) => !prev);
    } else {
      setTahunanPanelOpen((prev) => !prev);
    }
  };

  const handleDraftColChange = (
    field: Exclude<keyof RekapSheetConfigDraft, 'headerRow' | 'dataStartRow'>,
    raw: string
  ) => {
    const clean = raw
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    if (period === 'BULANAN') {
      setDraftBulanan((prev) => ({ ...prev, [field]: clean }));
    } else {
      setDraftTahunan((prev) => ({ ...prev, [field]: clean }));
    }
  };

  const handleDraftRowChange = (
    field: 'headerRow' | 'dataStartRow',
    raw: string
  ) => {
    const clean = raw.replace(/[^0-9]/g, '').slice(0, 4);
    if (period === 'BULANAN') {
      setDraftBulanan((prev) => ({ ...prev, [field]: clean }));
    } else {
      setDraftTahunan((prev) => ({ ...prev, [field]: clean }));
    }
  };

  const handleApplyPeriodConfig = () => {
    const sanitized = sanitizeRekapSheetConfig({
      startCol: activeDraft.startCol,
      endCol: activeDraft.endCol,
      headerRow: Number(activeDraft.headerRow) || 1,
      dataStartRow: Number(activeDraft.dataStartRow) || 2,
      namaStaf: activeDraft.namaStaf,
      parSelesai: activeDraft.parSelesai,
      osPerubahan: activeDraft.osPerubahan,
      osPokokTpk: activeDraft.osPokokTpk,
      netAnggota: activeDraft.netAnggota,
      totalPoin: activeDraft.totalPoin,
    });
    if (period === 'BULANAN') {
      setDraftBulanan(toRekapConfigDraft(sanitized));
      void onApplyBulananConfig?.(sanitized);
    } else {
      setDraftTahunan(toRekapConfigDraft(sanitized));
      void onApplyTahunanConfig?.(sanitized);
    }
  };

  const handleResetPeriodConfig = () => {
    const resetCfg = { ...DEFAULT_REKAP_SHEET_CONFIG };
    if (period === 'BULANAN') {
      setDraftBulanan(toRekapConfigDraft(resetCfg));
      if (onResetBulananConfig) {
        void onResetBulananConfig();
      } else {
        void onApplyBulananConfig?.(resetCfg);
      }
    } else {
      setDraftTahunan(toRekapConfigDraft(resetCfg));
      if (onResetTahunanConfig) {
        void onResetTahunanConfig();
      } else {
        void onApplyTahunanConfig?.(resetCfg);
      }
    }
  };

  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );

  const isManagerRole =
    !readOnly &&
    !sessionFilter.isReadOnlyGuest &&
    sessionFilter.canEditBranchConfig &&
    (isManagerOrAdmin ?? true);

  const tahunanData = useMemo(() => {
    const rawRows = getSheetRowsCaseInsensitive(sheets, 'SPL');
    const staffList: TahunanStaffData[] = [];

    rawRows.forEach((r, idx) => {
      const rawNama = String(
        getSplTahunanCell(r, SPL_TAHUNAN_COL.nama, [
          'DUSUN NAME',
          'NAMA STAF',
          'NAMA STAF LAPANG',
        ]) ?? ''
      )
        .replace(/[\r\n]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();

      if (!rawNama || isSplNonStaffName(rawNama)) return;

      const rawOsVal = getSplTahunanCell(r, SPL_TAHUNAN_COL.os, [
        'OUTSTANDING',
        'OS',
      ]);
      const rawOsCell = String(rawOsVal ?? '').trim();
      if (rawOsCell && /[A-Za-z]{2,}/.test(rawOsCell) && !/^Rp/i.test(rawOsCell)) {
        return;
      }

      const rawDisburseVal = getSplTahunanCell(r, SPL_TAHUNAN_COL.disburse, [
        'DISBURSE',
        'PENCAIRAN',
      ]);
      const rawDisburseCell = String(rawDisburseVal ?? '').trim();
      if (
        rawDisburseCell &&
        /[A-Za-z]{2,}/.test(rawDisburseCell) &&
        !/^Rp/i.test(rawDisburseCell)
      ) {
        return;
      }

      const os = parseNumericValue(rawOsVal);
      const parAmount = parseNumericValue(
        getSplTahunanCell(r, SPL_TAHUNAN_COL.parAmount, [
          'OUTSTANDING BERMASALAH',
          'OS BERMASALAH',
          'OS PAR',
        ])
      );
      const rawParPctVal = getSplTahunanCell(r, SPL_TAHUNAN_COL.parPct, [
        'PAR %',
        'PAR%',
        '% PAR',
        'PAR',
      ]);
      const parPct = parseSplParPct(rawParPctVal, os, parAmount);
      const disburse = parseNumericValue(rawDisburseVal);
      const seharusnya = parseNumericValue(
        getSplTahunanCell(r, SPL_TAHUNAN_COL.seharusnya, ['SEHARUSNYA'])
      );
      const riilDibayar = parseNumericValue(
        getSplTahunanCell(r, SPL_TAHUNAN_COL.riilDibayar, [
          'RIIL DI BAYAR',
          'RIIL DIBAYAR',
        ])
      );
      const simpananWajib = parseNumericValue(
        getSplTahunanCell(r, SPL_TAHUNAN_COL.simpananWajib, ['SIMPANAN WAJIB'])
      );
      const simpananSukarela = parseNumericValue(
        getSplTahunanCell(r, SPL_TAHUNAN_COL.simpananSukarela, [
          'SIMPANAN SUKARELA',
        ])
      );
      const simpananHariRaya = parseNumericValue(
        getSplTahunanCell(r, SPL_TAHUNAN_COL.simpananHariRaya, [
          'SIMPANAN HARI RAYA',
        ])
      );
      const saver = parseNumericValue(
        getSplTahunanCell(r, SPL_TAHUNAN_COL.saver, ['SAVER'])
      );

      // Total Simpanan: penjumlahan seluruh kolom simpanan (Kolom U sampai AA)
      let totalSimpanan = 0;
      for (
        let c = SPL_TAHUNAN_COL.simpananStart;
        c <= SPL_TAHUNAN_COL.simpananEnd;
        c++
      ) {
        totalSimpanan += parseNumericValue(getSplTahunanCell(r, c));
      }

      staffList.push({
        key: `${idx}_${rawNama}`,
        name: rawNama,
        center:
          String(
            getSplTahunanCell(r, SPL_TAHUNAN_COL.center, ['JUMLAH CENTER']) ?? ''
          ).trim() || '-',
        group:
          String(
            getSplTahunanCell(r, SPL_TAHUNAN_COL.group, [
              'JUMLAH GROUP',
              'GROUP',
            ]) ?? ''
          ).trim() || '-',
        jumlahMember: parseNumericValue(
          getSplTahunanCell(r, SPL_TAHUNAN_COL.jumlahMember, ['JUMLAH MEMBER'])
        ),
        anggotaTidakBayar: parseNumericValue(
          getSplTahunanCell(r, SPL_TAHUNAN_COL.anggotaTidakBayar, [
            'ANGGOTA TIDAK BAYAR',
            'TIDAK BAYAR',
          ])
        ),
        disburse,
        os,
        parAmount,
        parPct,
        seharusnya,
        riilDibayar,
        simpananWajib,
        simpananSukarela,
        simpananHariRaya,
        saver,
        totalSimpanan,
      });
    });

    staffList.sort((a, b) => b.os - a.os);

    const totalOS = staffList.reduce((sum, s) => sum + s.os, 0);
    const totalPAR = staffList.reduce((sum, s) => sum + s.parAmount, 0);
    const totalDisburse = staffList.reduce((sum, s) => sum + s.disburse, 0);
    const totalSimpanan = staffList.reduce((sum, s) => sum + s.totalSimpanan, 0);
    const parCabangPct =
      staffList.length === 1
        ? staffList[0].parPct
        : totalOS > 0
        ? (totalPAR / totalOS) * 100
        : 0;
    const maxOS = staffList.reduce((m, s) => Math.max(m, s.os), 0);

    return {
      staffList,
      totalOS,
      totalPAR,
      totalDisburse,
      totalSimpanan,
      parCabangPct,
      maxOS,
    };
  }, [sheets]);

  const fullscreen =
    controlledFullscreen !== undefined ? controlledFullscreen : localFullscreen;
  const setFullscreen = (open: boolean) => {
    if (onSetFullscreen) {
      onSetFullscreen(open);
    } else {
      setLocalFullscreen(open);
    }
  };

  const tableScrollRef = useRef<HTMLDivElement>(null);
  const fsScrollRef = useRef<HTMLDivElement>(null);

  const staffFilterName = sessionFilter.displayName;
  const isStaffMode = sessionFilter.isStaffRestricted;

  const getPeriodRowStaffName = (
    r: RekapRow,
    targetPeriod: ProgresPeriod
  ): string => {
    const cfg =
      targetPeriod === 'BULANAN'
        ? effectiveBulananConfig
        : effectiveTahunanConfig;
    return String(
      getRekapCellByCol(
        r,
        cfg.namaStaf,
        DEFAULT_REKAP_SHEET_CONFIG.namaStaf
      ) ?? ''
    ).trim();
  };

  const getPeriodMetricCell = (
    r: RekapRow,
    metric:
      | 'namaStaf'
      | 'totalPoinStaf'
      | 'osPerubahan'
      | 'agt'
      | 'osPokokTpk'
      | 'parSelesai'
  ): unknown => {
    const cfg = activePeriodConfig;
    switch (metric) {
      case 'namaStaf':
        return getRekapCellByCol(
          r,
          cfg.namaStaf,
          DEFAULT_REKAP_SHEET_CONFIG.namaStaf
        );
      case 'totalPoinStaf':
        return getRekapCellByCol(
          r,
          cfg.totalPoin,
          DEFAULT_REKAP_SHEET_CONFIG.totalPoin
        );
      case 'osPerubahan':
        return getRekapCellByCol(
          r,
          cfg.osPerubahan,
          DEFAULT_REKAP_SHEET_CONFIG.osPerubahan
        );
      case 'agt':
        return getRekapCellByCol(
          r,
          cfg.netAnggota,
          DEFAULT_REKAP_SHEET_CONFIG.netAnggota
        );
      case 'osPokokTpk':
        return getRekapCellByCol(
          r,
          cfg.osPokokTpk,
          DEFAULT_REKAP_SHEET_CONFIG.osPokokTpk
        );
      case 'parSelesai':
        return getRekapCellByCol(
          r,
          cfg.parSelesai,
          DEFAULT_REKAP_SHEET_CONFIG.parSelesai
        );
    }
  };

  const extractedPeriodSheet = useMemo(() => {
    const rawRows = getSheetRowsCaseInsensitive(sheets, effectiveSheetName);
    return extractRekapSheetData(rawRows, period, effectiveTablePeriodConfig);
  }, [sheets, effectiveSheetName, period, effectiveTablePeriodConfig]);

  const allBranchRows = extractedPeriodSheet.dataRows;

  const scopedRows = useMemo(() => {
    if (sessionFilter.isFullBranchAccess) {
      return allBranchRows;
    }
    return allBranchRows.filter((r) => {
      const nama = String(
        getRekapCellByCol(
          r,
          activePeriodConfig.namaStaf,
          DEFAULT_REKAP_SHEET_CONFIG.namaStaf
        ) ?? ''
      ).trim();
      return sessionFilter.matches(nama);
    });
  }, [allBranchRows, sessionFilter, activePeriodConfig]);

  const baseRekapRows = isStaffMode ? scopedRows : allBranchRows;

  const tableFiltered = useMemo(() => {
    const q = searchQuery.toLowerCase();
    return baseRekapRows.filter((r) => {
      const nama = getPeriodRowStaffName(r, period).toLowerCase();
      return nama.includes(q);
    });
  }, [baseRekapRows, searchQuery, period, activePeriodConfig]);

  const tahunanSummary = useMemo(() => {
    if (!isStaffMode) {
      return {
        totalOS: tahunanData.totalOS,
        totalPAR: tahunanData.totalPAR,
        totalDisburse: tahunanData.totalDisburse,
        totalSimpanan: tahunanData.totalSimpanan,
        parCabangPct: tahunanData.parCabangPct,
      };
    }
    const ownList = tahunanData.staffList.filter((s) =>
      sessionFilter.matches(s.name)
    );
    const totalOS = ownList.reduce((sum, s) => sum + s.os, 0);
    const totalPAR = ownList.reduce((sum, s) => sum + s.parAmount, 0);
    const totalDisburse = ownList.reduce((sum, s) => sum + s.disburse, 0);
    const totalSimpanan = ownList.reduce((sum, s) => sum + s.totalSimpanan, 0);
    const parCabangPct =
      ownList.length === 1
        ? ownList[0].parPct
        : totalOS > 0
        ? (totalPAR / totalOS) * 100
        : 0;
    return {
      totalOS,
      totalPAR,
      totalDisburse,
      totalSimpanan,
      parCabangPct,
    };
  }, [isStaffMode, sessionFilter, tahunanData]);

  const bulananNameSet = useMemo(() => {
    const rawBulanan = getSheetRowsCaseInsensitive(sheets, 'BULANAN');
    const { dataRows } = extractRekapSheetData(
      rawBulanan,
      'BULANAN',
      effectiveBulananConfig
    );
    return new Set(
      dataRows
        .map((r) =>
          String(
            getRekapCellByCol(
              r,
              effectiveBulananConfig.namaStaf,
              DEFAULT_REKAP_SHEET_CONFIG.namaStaf
            ) ?? ''
          )
            .replace(/\s+/g, ' ')
            .trim()
            .toUpperCase()
        )
        .filter((nama) => Boolean(nama) && !isSummaryRow(nama))
    );
  }, [sheets, effectiveBulananConfig]);

  const chartRows = useMemo(() => {
    if (isStaffMode) {
      return tableFiltered;
    }
    if (period === 'TAHUNAN' && bulananNameSet.size > 0) {
      const matched = tableFiltered.filter((r) => {
        const namaUpper = getPeriodRowStaffName(r, 'TAHUNAN')
          .replace(/\s+/g, ' ')
          .trim()
          .toUpperCase();
        return bulananNameSet.has(namaUpper);
      });
      return matched.length > 0 ? matched : tableFiltered;
    }
    return tableFiltered;
  }, [tableFiltered, period, bulananNameSet, isStaffMode, effectiveTahunanConfig]);

  const summaryRows = isStaffMode ? scopedRows : tableFiltered;

  const sumPoin = useMemo(
    () =>
      summaryRows.reduce(
        (s, r) => s + parseNumericValue(getPeriodMetricCell(r, 'totalPoinStaf')),
        0
      ),
    [summaryRows, activePeriodConfig]
  );
  const sumOsPerubahan = useMemo(
    () =>
      summaryRows.reduce(
        (s, r) => s + parseNumericValue(getPeriodMetricCell(r, 'osPerubahan')),
        0
      ),
    [summaryRows, activePeriodConfig]
  );
  const sumAgt = useMemo(
    () =>
      summaryRows.reduce(
        (s, r) => s + parseNumericValue(getPeriodMetricCell(r, 'agt')),
        0
      ),
    [summaryRows, activePeriodConfig]
  );
  const sumOsTpk = useMemo(
    () =>
      summaryRows.reduce(
        (s, r) => s + parseNumericValue(getPeriodMetricCell(r, 'osPokokTpk')),
        0
      ),
    [summaryRows, activePeriodConfig]
  );

  const activeCols = useMemo<ActiveColumn[]>(() => {
    const { headerCells } = extractedPeriodSheet;
    if (headerCells.length === 0 && tableFiltered.length === 0) return [];

    const startIdx = Math.max(
      0,
      excelColLetterToIndex(effectiveTablePeriodConfig.startCol)
    );
    const endIdx = Math.max(
      startIdx,
      excelColLetterToIndex(effectiveTablePeriodConfig.endCol)
    );
    const keyIndices = {
      namaStafIdx: Math.max(
        0,
        excelColLetterToIndex(effectiveTablePeriodConfig.namaStaf)
      ),
      osPerubahanIdx: excelColLetterToIndex(
        effectiveTablePeriodConfig.osPerubahan
      ),
      netAnggotaIdx: excelColLetterToIndex(
        effectiveTablePeriodConfig.netAnggota
      ),
      totalPoinIdx: excelColLetterToIndex(effectiveTablePeriodConfig.totalPoin),
    };

    const customMapping = activeTableCustomization?.customMapping || {};
    const customHeaders = activeTableCustomization?.customHeaders || {};

    const cols: ActiveColumn[] = [];
    for (let c = startIdx; c <= endIdx; c++) {
      const baseLetter = indexToExcelColLetter(c);
      const mappedLetter = sanitizeExcelColLetter(
        customMapping[baseLetter],
        baseLetter
      );
      const sourceIdx = Math.max(0, excelColLetterToIndex(mappedLetter));
      const hRaw = headerCells[sourceIdx]
        ? String(headerCells[sourceIdx]).trim()
        : '';
      // Auto-Hide: jika sel header di sheet Excel kosong, otomatis sembunyikan kolom
      if (shouldSkipAutoHeader(hRaw)) continue;

      const customLabel = customHeaders[baseLetter]?.trim();
      const displayLabel = customLabel || hRaw;

      cols.push({
        key: `${period.toLowerCase()}_col_${baseLetter}_${sourceIdx}`,
        index: sourceIdx,
        label: displayLabel,
        ...computeAutoRekapColumnMeta(
          displayLabel,
          sourceIdx,
          tableFiltered,
          keyIndices
        ),
      });
    }
    return cols;
  }, [
    extractedPeriodSheet,
    tableFiltered,
    period,
    effectiveTablePeriodConfig,
    activeTableCustomization,
  ]);

  const hasStickyNameCol = useMemo(
    () => activeCols.some((c) => c.isStickyName),
    [activeCols]
  );

  const columnTotals = useMemo(() => {
    const totals: Record<string, number> = {};
    activeCols.forEach((col) => {
      totals[col.key] = 0;
    });
    tableFiltered.forEach((r) => {
      activeCols.forEach((col) => {
        const rawVal = getActiveColRawValue(r, col);
        if (!col.isText && rawVal !== '' && rawVal !== null && rawVal !== undefined) {
          const numVal = parseNumericValue(rawVal);
          if (!Number.isNaN(numVal)) totals[col.key] += numVal;
        }
      });
    });
    return totals;
  }, [tableFiltered, activeCols]);

  const chartItems = useMemo<ChartDatum[]>(() => {
    const metricMap: Record<
      ProgresChartMetric,
      'totalPoinStaf' | 'agt' | 'osPerubahan' | 'parSelesai' | 'osPokokTpk'
    > = {
      POIN: 'totalPoinStaf',
      AGT: 'agt',
      OS_PERUBAHAN: 'osPerubahan',
      PAR_KASUS: 'parSelesai',
      TPK: 'osPokokTpk',
    };
    const activeMetricKey = metricMap[chartMetric];

    return chartRows.map((r) => {
      const nama = String(getPeriodMetricCell(r, 'namaStaf') || '-').trim();
      const shortName = nama.length > 12 ? `${nama.slice(0, 11)}…` : nama;
      const capaian = parseNumericValue(getPeriodMetricCell(r, activeMetricKey));
      const isPositiveStyle =
        chartMetric === 'OS_PERUBAHAN' ? capaian <= 0 : capaian >= 0;

      return {
        nama,
        shortName,
        capaian,
        isPositiveStyle,
      };
    });
  }, [chartRows, chartMetric, activePeriodConfig]);

  const isCurrencyMetric =
    chartMetric === 'OS_PERUBAHAN' || chartMetric === 'TPK';

  const formatChartValue = (val: number) => {
    if (chartMetric === 'POIN') return `${formatNumberID(val)} poin`;
    if (chartMetric === 'PAR_KASUS') return `${formatNumberID(val)} kasus`;
    if (chartMetric === 'AGT')
      return `${val > 0 ? '+' : ''}${formatNumberID(val)} Agt`;
    if (chartMetric === 'OS_PERUBAHAN')
      return `${val > 0 ? '+' : ''}${formatRupiah(val)}`;
    return formatRupiah(val);
  };

  const chartMetricLabels: Record<
    ProgresChartMetric,
    { label: string }
  > = {
    POIN: {
      label: 'Total Poin Staf',
    },
    AGT: {
      label: 'Net Anggota',
    },
    OS_PERUBAHAN: {
      label: 'OS Perubahan PAR',
    },
    PAR_KASUS: {
      label: 'PAR Selesai',
    },
    TPK: {
      label: 'OS Pokok TPK',
    },
  };

  const activeMetricInfo = chartMetricLabels[chartMetric];

  const getColWidthStyle = (col: ActiveColumn) =>
    col.isFlexible
      ? { minWidth: col.widthPx }
      : { width: col.widthPx, minWidth: col.widthPx, maxWidth: col.widthPx };

  const renderTableRows = (rowsData: RekapRow[]) => {
    return rowsData.map((r, rowIdx) => {
      const rowKeyName = getPeriodRowStaffName(r, period);
      return (
        <tr
          key={`${rowIdx}_${rowKeyName}`}
          className="group hover:bg-teal-50/40 transition-colors"
        >
          {activeCols.map((col, colIdx) => {
            const rawVal = getActiveColRawValue(r, col);
            const colStyle = getColWidthStyle(col);
            const isPinnedFirstCol =
              col.isStickyName || (!hasStickyNameCol && colIdx === 0);

            if (col.isDate) {
              const stickyCls = isPinnedFirstCol
                ? 'sticky left-0 z-10 bg-white group-hover:bg-teal-50 border-r border-slate-200/80 sticky-col-shadow'
                : '';
              return (
                <td
                  key={col.key}
                  style={colStyle}
                  className={`py-2.5 ${col.tdClass} ${stickyCls}`}
                >
                  <TwoLineDateCell value={rawVal} />
                </td>
              );
            }

            if (col.isText) {
              const textVal = String(rawVal || '-');
              const stickyCls = isPinnedFirstCol
                ? 'sticky left-0 z-10 bg-white group-hover:bg-teal-50 border-r border-slate-200/80 sticky-col-shadow'
                : '';
              return (
                <td
                  key={col.key}
                  style={colStyle}
                  className={`py-2.5 ${col.tdClass} ${stickyCls}`}
                  title={textVal}
                >
                  {textVal}
                </td>
              );
            }

            if (rawVal === '' || rawVal === null || rawVal === undefined) {
              return (
                <td
                  key={col.key}
                  style={colStyle}
                  className={`py-2.5 ${col.tdClass} text-slate-300`}
                >
                  -
                </td>
              );
            }

            const numVal = parseNumericValue(rawVal);

            if (col.isPercent) {
              const pctColor =
                numVal < 0
                  ? 'text-rose-600 font-bold'
                  : numVal > 0
                  ? 'text-teal-700 font-bold'
                  : 'text-slate-600';
              return (
                <td
                  key={col.key}
                  style={colStyle}
                  className={`py-2.5 ${col.tdClass} ${pctColor}`}
                >
                  {formatNumberID(numVal, 2)}%
                </td>
              );
            }

            let colorCls = 'text-slate-700';
            if (col.isOsPerubahan) {
              colorCls =
                numVal > 0
                  ? 'text-rose-600 font-extrabold'
                  : numVal < 0
                  ? 'text-teal-700 font-bold'
                  : 'text-slate-600';
            } else if (col.isNetAnggota) {
              colorCls =
                numVal > 0
                  ? 'text-teal-700 font-extrabold'
                  : numVal < 0
                  ? 'text-rose-600 font-bold'
                  : 'text-slate-600';
            } else if (col.isPoin) {
              colorCls = 'text-[#0f5c63] font-extrabold';
            }

            const prefixPlus =
              (col.isOsPerubahan || col.isNetAnggota) && numVal > 0 ? '+' : '';

            return (
              <td
                key={col.key}
                style={colStyle}
                className={`py-2.5 ${col.tdClass} ${colorCls}`}
              >
                {prefixPlus}
                {formatNumberID(numVal)}
              </td>
            );
          })}
        </tr>
      );
    });
  };

  return (
    <section className="animate-view space-y-5">
      {/* Header & Period Switch */}
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
            Progres Capaian Staf
          </h1>
          <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
            Rekapitulasi kinerja bulanan, tahunan, dan klasemen staf
          </p>
        </div>
        <div
          role="tablist"
          aria-label="Tab tampilan progres"
          className="inline-flex rounded-xl bg-slate-200/80 p-1 self-start gap-0.5 max-w-full overflow-x-auto"
        >
          {(
            [
              { id: 'BULANAN', label: 'Bulanan' },
              { id: 'TAHUNAN', label: 'Tahunan' },
              { id: 'KLASEMEN', label: 'Klasemen' },
            ] as const
          ).map((tab) => {
            const isActive = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                role="tab"
                aria-selected={isActive}
                onClick={() => {
                  setActiveTab(tab.id);
                  if (tab.id === 'BULANAN' || tab.id === 'TAHUNAN') {
                    setPeriod(tab.id);
                    if (tab.id === 'BULANAN') {
                      setSelectedTahunanStaff(null);
                    }
                  }
                }}
                className={`inline-flex items-center gap-1.5 px-3.5 sm:px-4 py-1.5 rounded-lg text-xs font-bold transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[36px] ${
                  isActive
                    ? tab.id === 'TAHUNAN'
                      ? 'bg-[#004d4d] text-white shadow-xs'
                      : 'bg-[#0f5c63] text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {tab.id === 'KLASEMEN' && (
                  <Trophy className="w-3.5 h-3.5 shrink-0" />
                )}
                <span>{tab.label}</span>
              </button>
            );
          })}
        </div>
      </div>

      {activeTab === 'KLASEMEN' ? (
        <ProgresKlasemenSection
          sheets={sheets}
          profile={profile}
          bulananConfig={effectiveBulananConfig}
        />
      ) : (
        <>
      {/* 1. 4 Kartu Ringkasan Evaluasi (Total Poin, OS Perubahan, Net Anggota, OS Pokok TPK) */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        {/* Total Poin */}
        <div className="min-w-0 bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-teal-600 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Total Poin
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-teal-50 text-teal-600 flex items-center justify-center shrink-0">
              <Award className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div className="min-w-0">
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-teal-700 leading-tight break-words">
              {formatNumberID(sumPoin)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Akumulasi poin kinerja
            </div>
          </div>
        </div>

        {/* OS Perubahan (Dinamis: Minus/Nol = Emerald + TrendingDown, Positif = Rose + TrendingUp) */}
        <div
          className={`min-w-0 bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2 ${
            sumOsPerubahan > 0 ? 'border-l-rose-500' : 'border-l-emerald-500'
          }`}
        >
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              OS Perubahan
            </span>
            <div
              className={`w-8 h-8 sm:w-9 sm:h-9 rounded-lg flex items-center justify-center shrink-0 ${
                sumOsPerubahan > 0
                  ? 'bg-rose-50 text-rose-600'
                  : 'bg-emerald-50 text-emerald-600'
              }`}
            >
              {sumOsPerubahan > 0 ? (
                <TrendingUp className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
              ) : (
                <TrendingDown className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
              )}
            </div>
          </div>
          <div className="min-w-0">
            <div
              className={`text-sm sm:text-lg lg:text-xl font-extrabold font-mono tabular-nums leading-tight break-words ${
                sumOsPerubahan > 0 ? 'text-rose-600' : 'text-emerald-600'
              }`}
            >
              {sumOsPerubahan > 0 ? '+' : ''}
              {formatRupiah(sumOsPerubahan)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              {sumOsPerubahan > 0 ? 'PAR naik' : 'PAR turun (positif)'}
            </div>
          </div>
        </div>

        {/* Net Anggota (Dinamis: Minus = Rose, Positif/Nol = Emerald) */}
        <div
          className={`min-w-0 bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2 ${
            sumAgt < 0 ? 'border-l-rose-500' : 'border-l-emerald-500'
          }`}
        >
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Net Anggota
            </span>
            <div
              className={`w-8 h-8 sm:w-9 sm:h-9 rounded-lg flex items-center justify-center shrink-0 ${
                sumAgt < 0
                  ? 'bg-rose-50 text-rose-600'
                  : 'bg-emerald-50 text-emerald-600'
              }`}
            >
              <Users className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div className="min-w-0">
            <div
              className={`text-lg sm:text-2xl font-extrabold font-mono tabular-nums leading-tight break-words ${
                sumAgt < 0 ? 'text-rose-600' : 'text-emerald-600'
              }`}
            >
              {sumAgt > 0 ? '+' : ''}
              {formatNumberID(sumAgt)} Agt
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Pertumbuhan bersih
            </div>
          </div>
        </div>

        {/* OS Pokok TPK */}
        <div className="min-w-0 bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-sky-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              OS Pokok TPK
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-sky-50 text-sky-600 flex items-center justify-center shrink-0">
              <Wallet className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div className="min-w-0">
            <div className="text-sm sm:text-lg lg:text-xl font-extrabold font-mono tabular-nums text-slate-900 leading-tight break-words">
              {formatRupiah(sumOsTpk)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Saldo pokok berjalan
            </div>
          </div>
        </div>
      </div>

      {period === 'TAHUNAN' && (
        <div className="space-y-5">
          {tahunanData.staffList.length === 0 ? (
            <div className="rounded-2xl bg-[#004d4d] text-white p-8 text-center space-y-2 shadow-sm">
              <div className="text-base font-extrabold">
                Posisi Akhir Cabang
              </div>
              <p className="text-xs sm:text-sm text-teal-100/90 max-w-md mx-auto">
                Belum ada data Posisi Akhir Cabang pada rentang kolom A–AG dari sheet SPL. Silakan unggah file Excel laporan cabang pada menu Pengaturan.
              </p>
            </div>
          ) : (
            <>
              {/* 1. Posisi Akhir Cabang / Posisi Akhir Saya */}
              <div className="space-y-3">
                <div className="flex items-center justify-between gap-2">
                  <h2 className="text-base sm:text-lg font-extrabold text-[#004d4d] tracking-tight">
                    {isStaffMode
                      ? `Posisi Akhir Anda (${staffFilterName})`
                      : 'Posisi Akhir Cabang'}
                  </h2>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3.5">
                  {/* Kartu 1: Total Outstanding (OS) + Mini Donut Chart */}
                  {(() => {
                    const parRatio =
                      tahunanSummary.totalOS > 0
                        ? Math.max(
                            0,
                            Math.min(
                              100,
                              (tahunanSummary.totalPAR / tahunanSummary.totalOS) *
                                100
                            )
                          )
                        : 0;
                    const lancarRatio = Math.max(0, 100 - parRatio);
                    const radius = 16;
                    const circumference = 2 * Math.PI * radius;
                    const lancarDash = (lancarRatio / 100) * circumference;

                    return (
                      <div className="rounded-2xl bg-[#004d4d] text-white p-4 sm:p-5 shadow-sm flex items-center justify-between gap-3">
                        <div className="min-w-0">
                          <div className="text-xs font-semibold text-teal-100/90">
                            Total Outstanding (OS)
                          </div>
                          <div className="text-lg sm:text-xl font-extrabold font-mono tabular-nums mt-1.5 truncate">
                            {formatRupiah(tahunanSummary.totalOS)}
                          </div>
                        </div>
                        <div className="shrink-0 relative w-12 h-12 flex items-center justify-center">
                          <svg
                            viewBox="0 0 44 44"
                            className="w-12 h-12 -rotate-90"
                            aria-hidden="true"
                          >
                            <circle
                              cx="22"
                              cy="22"
                              r={radius}
                              fill="none"
                              stroke="rgba(255,255,255,0.2)"
                              strokeWidth="6"
                            />
                            <circle
                              cx="22"
                              cy="22"
                              r={radius}
                              fill="none"
                              stroke="#5eead4"
                              strokeWidth="6"
                              strokeDasharray={`${lancarDash} ${circumference}`}
                              strokeLinecap="round"
                            />
                          </svg>
                          <span className="absolute text-[9px] font-extrabold text-teal-50 tabular-nums">
                            {Math.round(lancarRatio)}%
                          </span>
                        </div>
                      </div>
                    );
                  })()}

                  {/* Kartu 2: PAR Cabang / PAR Anda */}
                  {(() => {
                    const isParHigh = tahunanSummary.parCabangPct > 5;
                    return (
                      <div
                        className={`rounded-2xl p-4 sm:p-5 border transition-colors ${
                          isParHigh
                            ? 'bg-gradient-to-br from-orange-50 to-rose-50 border-rose-300 text-rose-900'
                            : 'bg-white border-teal-900/15 text-slate-900'
                        }`}
                      >
                        <div className="flex items-center justify-between gap-2">
                          <div
                            className={`text-xs font-semibold ${
                              isParHigh ? 'text-orange-800' : 'text-slate-500'
                            }`}
                          >
                            {isStaffMode ? 'PAR Anda' : 'PAR Cabang'}
                          </div>
                          {isParHigh && (
                            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-gradient-to-r from-orange-500 to-rose-600 text-white text-[10px] font-extrabold shadow-xs">
                              <Flame className="w-3 h-3" />
                              <span>Awas PAR!</span>
                            </span>
                          )}
                        </div>
                        <div
                          className={`text-xl sm:text-2xl font-extrabold font-mono tabular-nums mt-1.5 ${
                            isParHigh ? 'text-rose-600' : 'text-[#004d4d]'
                          }`}
                        >
                          {formatNumberID(tahunanSummary.parCabangPct, 2)}%
                        </div>
                        <div
                          className={`text-xs font-semibold font-mono tabular-nums mt-1 truncate ${
                            isParHigh ? 'text-rose-800/85' : 'text-slate-500'
                          }`}
                        >
                          OS PAR: {formatRupiah(tahunanSummary.totalPAR)}
                        </div>
                      </div>
                    );
                  })()}

                  {/* Kartu 3: Total Pencairan (Disburse) */}
                  <div className="rounded-2xl bg-white p-4 sm:p-5 border border-teal-900/15">
                    <div className="text-xs font-semibold text-slate-500">
                      Total Pencairan (Disburse)
                    </div>
                    <div className="text-lg sm:text-xl font-extrabold font-mono tabular-nums text-[#004d4d] mt-1.5 truncate">
                      {formatRupiah(tahunanSummary.totalDisburse)}
                    </div>
                  </div>

                  {/* Kartu 4: Total Simpanan */}
                  <div className="rounded-2xl bg-white p-4 sm:p-5 border border-teal-900/15">
                    <div className="text-xs font-semibold text-slate-500">
                      Total Simpanan
                    </div>
                    <div className="text-lg sm:text-xl font-extrabold font-mono tabular-nums text-[#004d4d] mt-1.5 truncate">
                      {formatRupiah(tahunanSummary.totalSimpanan)}
                    </div>
                  </div>
                </div>
              </div>

              {/* 2. Klasemen */}
              <div className="bg-white rounded-2xl border border-teal-900/15 overflow-hidden shadow-xs">
                <div className="px-4 sm:px-5 py-3.5 bg-[#004d4d] text-white flex items-center justify-between gap-2">
                  <h2 className="text-sm sm:text-base font-extrabold tracking-tight">
                    Klasemen
                  </h2>
                  <span className="text-[11px] font-bold text-teal-100/90 tabular-nums">
                    {isStaffMode ? 'Peringkat · Detail Khusus Anda' : 'OS | PAR %'}
                  </span>
                </div>

                <div className="divide-y divide-slate-100">
                  {(() => {
                    const rankedList = tahunanData.staffList.map((staff, idx) => ({
                      staff,
                      rank: idx + 1,
                    }));
                    const visibleRankedList = isStaffMode
                      ? rankedList.filter(({ staff }) =>
                          sessionFilter.matches(staff.name)
                        )
                      : rankedList;

                    if (visibleRankedList.length === 0) {
                      return (
                        <div className="px-4 py-6 text-center text-xs text-slate-400">
                          Data untuk staf {staffFilterName || 'Anda'} belum ditemukan pada sheet SPL.
                        </div>
                      );
                    }

                    return visibleRankedList.map(({ staff, rank }) => {
                    const progressPct =
                      tahunanData.maxOS > 0
                        ? Math.max(4, Math.min(100, (staff.os / tahunanData.maxOS) * 100))
                        : 0;
                    const isPenjagaPar = staff.os > 0 && staff.parPct < 1;
                    const isSelf =
                      !isStaffMode || sessionFilter.matches(staff.name);

                    const rowContent = (
                      <>
                        {/* Kiri: Peringkat & Nama Staf */}
                        <div className="flex items-center gap-2 sm:gap-2.5 min-w-0 w-[38%] sm:w-[34%]">
                          {rank === 1 ? (
                            <span className="w-7 h-7 rounded-lg bg-amber-100 border border-amber-300 text-amber-600 flex items-center justify-center shrink-0">
                              <Crown className="w-4 h-4" />
                            </span>
                          ) : rank === 2 ? (
                            <span className="w-7 h-7 rounded-lg bg-slate-100 border border-slate-300 text-slate-600 flex items-center justify-center shrink-0">
                              <Star className="w-4 h-4" />
                            </span>
                          ) : rank === 3 ? (
                            <span className="w-7 h-7 rounded-lg bg-orange-100 border border-orange-300 text-orange-700 flex items-center justify-center shrink-0">
                              <Award className="w-4 h-4" />
                            </span>
                          ) : (
                            <span className="w-7 h-7 rounded-lg bg-teal-50 border border-teal-200 text-[#004d4d] text-[11px] font-extrabold flex items-center justify-center shrink-0 tabular-nums">
                              #{rank}
                            </span>
                          )}

                          <div className="min-w-0 flex-1">
                            <div className="text-xs sm:text-sm font-extrabold text-slate-900 truncate flex items-center gap-1.5">
                              <span className="truncate">{staff.name}</span>
                              {isStaffMode && isSelf && (
                                <span className="px-1.5 py-0.5 rounded bg-[#0f5c63] text-white text-[9px] font-extrabold shrink-0">
                                  Anda
                                </span>
                              )}
                            </div>
                            <div className="flex flex-wrap items-center gap-1 mt-0.5">
                              {rank === 1 && (
                                <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 text-[9px] font-extrabold">
                                  Mastah OS
                                </span>
                              )}
                              {rank === 2 && (
                                <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-slate-200 text-slate-700 text-[9px] font-extrabold">
                                  Pejuang OS
                                </span>
                              )}
                              {rank === 3 && (
                                <span className="inline-flex items-center px-1.5 py-0.5 rounded bg-orange-100 text-orange-800 text-[9px] font-extrabold">
                                  Satset
                                </span>
                              )}
                              {isPenjagaPar && (
                                <span className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 text-[9px] font-extrabold">
                                  <ShieldCheck className="w-2.5 h-2.5" />
                                  <span>Penjaga PAR</span>
                                </span>
                              )}
                            </div>
                          </div>
                        </div>

                        {/* Tengah: Progress Bar Visual */}
                        <div className="flex-1 min-w-[44px]">
                          <div className="h-2.5 w-full rounded-full bg-slate-100 overflow-hidden">
                            <div
                              className={`h-full rounded-full transition-all duration-300 ${
                                isSelf
                                  ? 'bg-gradient-to-r from-[#004d4d] to-teal-500'
                                  : 'bg-slate-300'
                              }`}
                              style={{ width: `${progressPct}%` }}
                            />
                          </div>
                        </div>

                        {/* Kanan: Nominal OS | Persentase PAR (Terkunci untuk Staf Lain) */}
                        <div className="flex items-center gap-1.5 shrink-0 text-right">
                          {isSelf ? (
                            <>
                              <div className="text-[11px] sm:text-xs font-mono tabular-nums font-extrabold text-slate-900 whitespace-nowrap">
                                <span>{formatRupiah(staff.os)}</span>
                                <span className="text-slate-300 mx-1">|</span>
                                <span
                                  className={
                                    staff.parPct > 5
                                      ? 'text-rose-600'
                                      : staff.parPct < 1
                                      ? 'text-emerald-700'
                                      : 'text-[#004d4d]'
                                  }
                                >
                                  {formatNumberID(staff.parPct, 2)}%
                                </span>
                              </div>
                              <ChevronRight className="w-4 h-4 text-slate-400 shrink-0" />
                            </>
                          ) : (
                            <div className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-400 whitespace-nowrap">
                              <Lock className="w-3.5 h-3.5 shrink-0" />
                              <span>Peringkat #{rank}</span>
                            </div>
                          )}
                        </div>
                      </>
                    );

                    if (!isSelf) {
                      return (
                        <div
                          key={staff.key}
                          className="w-full text-left px-3.5 sm:px-5 py-3 bg-slate-50/40 flex items-center gap-2.5 sm:gap-4 select-none"
                        >
                          {rowContent}
                        </div>
                      );
                    }

                    return (
                      <button
                        key={staff.key}
                        type="button"
                        onClick={() => {
                          setMissionDraft('');
                          setSelectedTahunanStaff(staff);
                        }}
                        className={`w-full text-left px-3.5 sm:px-5 py-3 transition-colors flex items-center gap-2.5 sm:gap-4 cursor-pointer ${
                          isStaffMode
                            ? 'bg-teal-50/70 hover:bg-teal-100/70'
                            : 'hover:bg-teal-50/60 active:bg-teal-100/60'
                        }`}
                      >
                        {rowContent}
                      </button>
                    );
                  });
                  })()}
                </div>
              </div>
            </>
          )}

          {/* 3. Pop-Up Detail Staf */}
          {selectedTahunanStaff &&
            (!isStaffMode ||
              sessionFilter.matches(selectedTahunanStaff.name)) &&
            (() => {
            const staff = selectedTahunanStaff;
            const staffRank =
              tahunanData.staffList.findIndex((s) => s.key === staff.key) + 1;
            const rawSmoothPct =
              staff.seharusnya > 0
                ? (staff.riilDibayar / staff.seharusnya) * 100
                : 0;
            const clampedGaugePct = Math.max(0, Math.min(100, rawSmoothPct));
            const arcRadius = 70;
            const halfCircumference = Math.PI * arcRadius;
            const filledArc = (clampedGaugePct / 100) * halfCircumference;
            const gaugeColor =
              rawSmoothPct >= 95
                ? '#0d9488'
                : rawSmoothPct >= 80
                ? '#f59e0b'
                : '#e11d48';

            const missionDocId = getStaffMissionDocId(staff.name);
            const staffMissionList = staffMissions[missionDocId]?.missions || [];

            return createPortal(
              <div
                className="fixed inset-0 z-50 flex items-center justify-center p-3"
                role="dialog"
                aria-modal="true"
                aria-label={`Detail staf ${staff.name}`}
                onClick={() => setSelectedTahunanStaff(null)}
              >
                <div
                  className="w-full max-w-md max-h-[85vh] overflow-y-auto overflow-x-hidden bg-white border border-slate-200 shadow-2xl rounded-2xl animate-view"
                  onClick={(e) => e.stopPropagation()}
                >
                  {/* Modal Header */}
                  <div className="sticky top-0 z-10 bg-[#004d4d] text-white px-5 py-4 flex items-center justify-between gap-3">
                    <div className="min-w-0">
                      <div className="flex items-center gap-2 flex-wrap">
                        <h3 className="text-base sm:text-lg font-extrabold truncate">
                          {staff.name}
                        </h3>
                        {staffRank === 1 && (
                          <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-amber-400 text-slate-950 text-[10px] font-extrabold">
                            <Crown className="w-3 h-3" />
                            <span>Mastah OS</span>
                          </span>
                        )}
                        {staffRank === 2 && (
                          <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-slate-200 text-slate-900 text-[10px] font-extrabold">
                            <Star className="w-3 h-3" />
                            <span>Pejuang OS</span>
                          </span>
                        )}
                        {staffRank === 3 && (
                          <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-orange-300 text-slate-950 text-[10px] font-extrabold">
                            <Award className="w-3 h-3" />
                            <span>Satset</span>
                          </span>
                        )}
                        {staff.os > 0 && staff.parPct < 1 && (
                          <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-emerald-400 text-slate-950 text-[10px] font-extrabold">
                            <ShieldCheck className="w-3 h-3" />
                            <span>Penjaga PAR</span>
                          </span>
                        )}
                      </div>
                      <div className="text-xs text-teal-100/90 mt-0.5 font-mono tabular-nums">
                        OS: {formatRupiah(staff.os)} · PAR: {formatNumberID(staff.parPct, 2)}%
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => setSelectedTahunanStaff(null)}
                      className="p-2 rounded-xl bg-white/15 hover:bg-white/25 text-white transition-colors cursor-pointer shrink-0"
                      aria-label="Tutup detail staf"
                    >
                      <X className="w-5 h-5" />
                    </button>
                  </div>

                  <div className="p-4 sm:p-5 space-y-4">
                    {/* 1. Kualitas Angsuran */}
                    <div className="bg-white rounded-2xl p-4 border border-slate-200/80 space-y-3">
                      <h4 className="text-sm font-extrabold text-[#004d4d]">
                        Kualitas Angsuran
                      </h4>

                      {/* Gauge Meter Setengah Lingkaran */}
                      <div className="flex flex-col items-center">
                        <div className="relative w-48 h-28 flex items-end justify-center">
                          <svg
                            viewBox="0 0 180 100"
                            className="w-48 h-28 overflow-visible"
                            aria-hidden="true"
                          >
                            <path
                              d="M 20 88 A 70 70 0 0 1 160 88"
                              fill="none"
                              stroke="#e2e8f0"
                              strokeWidth="14"
                              strokeLinecap="round"
                            />
                            <path
                              d="M 20 88 A 70 70 0 0 1 160 88"
                              fill="none"
                              stroke={gaugeColor}
                              strokeWidth="14"
                              strokeLinecap="round"
                              strokeDasharray={`${filledArc} ${halfCircumference}`}
                            />
                          </svg>
                          <div className="absolute bottom-1 text-center">
                            <div
                              className="text-2xl font-extrabold font-mono tabular-nums leading-none"
                              style={{ color: gaugeColor }}
                            >
                              {formatNumberID(rawSmoothPct, 1)}%
                            </div>
                            <div className="text-[11px] font-semibold text-slate-500 mt-1">
                              Kelancaran Angsuran
                            </div>
                          </div>
                        </div>
                      </div>

                      <div className="grid grid-cols-2 gap-2.5">
                        <div className="rounded-xl bg-slate-50 p-3 border border-slate-200/70">
                          <div className="text-[11px] font-semibold text-slate-500">
                            Seharusnya
                          </div>
                          <div className="text-sm font-extrabold font-mono tabular-nums text-slate-900 mt-0.5">
                            {formatRupiah(staff.seharusnya)}
                          </div>
                        </div>
                        <div className="rounded-xl bg-teal-50/70 p-3 border border-teal-200/70">
                          <div className="text-[11px] font-semibold text-[#004d4d]">
                            Riil di Bayar
                          </div>
                          <div className="text-sm font-extrabold font-mono tabular-nums text-[#004d4d] mt-0.5">
                            {formatRupiah(staff.riilDibayar)}
                          </div>
                        </div>
                      </div>

                      <div
                        className={`rounded-xl p-3 border flex items-center justify-between gap-2 ${
                          staff.anggotaTidakBayar > 0
                            ? 'bg-amber-50 border-amber-300 text-amber-950'
                            : 'bg-emerald-50 border-emerald-200 text-emerald-900'
                        }`}
                      >
                        <div className="flex items-center gap-2 text-xs font-bold">
                          <AlertTriangle
                            className={`w-4 h-4 shrink-0 ${
                              staff.anggotaTidakBayar > 0
                                ? 'text-amber-600'
                                : 'text-emerald-600'
                            }`}
                          />
                          <span>Anggota Tidak Bayar</span>
                        </div>
                        <span className="text-sm font-extrabold font-mono tabular-nums">
                          {formatNumberID(staff.anggotaTidakBayar)} Anggota
                        </span>
                      </div>
                    </div>

                    {/* 2. Wilayah & Keanggotaan */}
                    <div className="bg-white rounded-2xl p-4 border border-slate-200/80 space-y-3">
                      <div className="flex items-center gap-2">
                        <Users className="w-4 h-4 text-[#004d4d]" />
                        <h4 className="text-sm font-extrabold text-[#004d4d]">
                          Wilayah & Keanggotaan
                        </h4>
                      </div>
                      <div className="grid grid-cols-2 gap-2.5">
                        <div className="rounded-xl bg-slate-50 p-3 border border-slate-200/70">
                          <div className="text-[11px] font-semibold text-slate-500">
                            Center / Group
                          </div>
                          <div className="text-sm font-extrabold text-slate-900 mt-0.5 truncate">
                            {staff.center} / {staff.group}
                          </div>
                        </div>
                        <div className="rounded-xl bg-slate-50 p-3 border border-slate-200/70">
                          <div className="text-[11px] font-semibold text-slate-500">
                            Jumlah Member
                          </div>
                          <div className="text-sm font-extrabold font-mono tabular-nums text-[#004d4d] mt-0.5">
                            {formatNumberID(staff.jumlahMember)}
                          </div>
                        </div>
                      </div>
                    </div>

                    {/* 3. Gaya Saver */}
                    <div className="bg-white rounded-2xl p-4 border border-slate-200/80 space-y-3">
                      <div className="flex items-center gap-2">
                        <Wallet className="w-4 h-4 text-[#004d4d]" />
                        <h4 className="text-sm font-extrabold text-[#004d4d]">
                          Gaya Saver
                        </h4>
                      </div>
                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                        <div className="rounded-xl bg-slate-50 p-3 border border-slate-200/70 space-y-1.5">
                          <div className="text-[11px] font-bold text-[#004d4d]">
                            Simpanan Wajib & Sukarela
                          </div>
                          <div className="flex items-center justify-between text-xs">
                            <span className="text-slate-500">Simpanan Wajib</span>
                            <span className="font-mono font-bold text-slate-900">
                              {formatRupiah(staff.simpananWajib)}
                            </span>
                          </div>
                          <div className="flex items-center justify-between text-xs">
                            <span className="text-slate-500">Simpanan Sukarela</span>
                            <span className="font-mono font-bold text-slate-900">
                              {formatRupiah(staff.simpananSukarela)}
                            </span>
                          </div>
                        </div>

                        <div className="rounded-xl bg-slate-50 p-3 border border-slate-200/70 space-y-1.5">
                          <div className="text-[11px] font-bold text-[#004d4d]">
                            {staff.saver > 0
                              ? 'Simpanan Hari Raya & Saver'
                              : 'Simpanan Hari Raya'}
                          </div>
                          <div className="flex items-center justify-between text-xs">
                            <span className="text-slate-500">Simpanan Hari Raya</span>
                            <span className="font-mono font-bold text-slate-900">
                              {formatRupiah(staff.simpananHariRaya)}
                            </span>
                          </div>
                          {staff.saver > 0 && (
                            <div className="flex items-center justify-between text-xs">
                              <span className="text-slate-500">Saver</span>
                              <span className="font-mono font-bold text-[#004d4d]">
                                {formatRupiah(staff.saver)}
                              </span>
                            </div>
                          )}
                        </div>
                      </div>
                    </div>

                    {/* 4. Misi & Arahan Khusus Manajer */}
                    <div className="bg-white rounded-2xl p-4 border border-slate-200/80 space-y-3">
                      <div className="flex items-center gap-2">
                        <Target className="w-4 h-4 text-[#004d4d]" />
                        <h4 className="text-sm font-extrabold text-[#004d4d]">
                          Misi & Arahan Khusus Manajer
                        </h4>
                      </div>

                      {isManagerRole && (
                        <div className="space-y-2">
                          <textarea
                            rows={2}
                            value={missionDraft}
                            onChange={(e) => setMissionDraft(e.target.value)}
                            placeholder="Ketik misi/tantangan khusus untuk staf ini..."
                            className="w-full text-xs sm:text-sm px-3.5 py-2.5 rounded-xl border border-slate-200 focus:border-[#004d4d] outline-none bg-slate-50 resize-none"
                          />
                          <div className="flex justify-end">
                            <button
                              type="button"
                              onClick={() => {
                                if (!missionDraft.trim() || !onAddStaffMission) return;
                                void onAddStaffMission(staff.name, missionDraft);
                                setMissionDraft('');
                              }}
                              disabled={!missionDraft.trim()}
                              className="px-4 py-2 rounded-xl bg-[#004d4d] hover:bg-[#003b3b] disabled:opacity-50 text-white text-xs font-bold transition-colors cursor-pointer"
                            >
                              Simpan Misi
                            </button>
                          </div>
                        </div>
                      )}

                      {staffMissionList.length === 0 ? (
                        <div className="text-xs text-slate-400 text-center py-3 bg-slate-50 rounded-xl border border-dashed border-slate-200">
                          Belum ada misi atau arahan khusus untuk staf ini.
                        </div>
                      ) : (
                        <div className="space-y-2">
                          {staffMissionList.map((mission) => (
                            <div
                              key={mission.id}
                              className={`rounded-xl p-3 border flex items-start justify-between gap-2.5 ${
                                mission.completed
                                  ? 'bg-emerald-50/70 border-emerald-200'
                                  : 'bg-slate-50 border-slate-200'
                              }`}
                            >
                              {isManagerRole || readOnly ? (
                                <div className="flex items-start gap-2.5 min-w-0 flex-1">
                                  {mission.completed ? (
                                    <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                                  ) : (
                                    <Circle className="w-4 h-4 text-slate-400 shrink-0 mt-0.5" />
                                  )}
                                  <div className="min-w-0 flex-1">
                                    <div
                                      className={`text-xs sm:text-sm font-semibold leading-snug break-words ${
                                        mission.completed
                                          ? 'line-through text-slate-500'
                                          : 'text-slate-900'
                                      }`}
                                    >
                                      {mission.text}
                                    </div>
                                    <div className="text-[10px] text-slate-400 mt-1">
                                      {mission.completed ? 'Selesai dikerjakan' : 'Aktif'} ·{' '}
                                      {mission.createdAtLabel}
                                    </div>
                                  </div>
                                </div>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() =>
                                    onToggleStaffMission?.(staff.name, mission.id)
                                  }
                                  className="flex items-start gap-2.5 min-w-0 flex-1 text-left cursor-pointer"
                                >
                                  {mission.completed ? (
                                    <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                                  ) : (
                                    <Circle className="w-4 h-4 text-[#004d4d] shrink-0 mt-0.5" />
                                  )}
                                  <div className="min-w-0 flex-1">
                                    <div
                                      className={`text-xs sm:text-sm font-semibold leading-snug break-words ${
                                        mission.completed
                                          ? 'line-through text-slate-500'
                                          : 'text-slate-900'
                                      }`}
                                    >
                                      {mission.text}
                                    </div>
                                    <div className="text-[10px] text-slate-400 mt-1">
                                      {mission.createdAtLabel}
                                    </div>
                                  </div>
                                </button>
                              )}

                              {isManagerRole && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    onDeleteStaffMission?.(staff.name, mission.id)
                                  }
                                  className="p-1.5 rounded-lg text-rose-600 hover:bg-rose-100 transition-colors cursor-pointer shrink-0"
                                  aria-label="Hapus misi"
                                >
                                  <Trash2 className="w-4 h-4" />
                                </button>
                              )}
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>
                </div>
              </div>,
              document.body
            );
          })()}
        </div>
      )}

      {/* 4. Grafik Batang Recharts — Seluruh Staf */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              {isStaffMode ? 'Grafik Capaian Saya' : 'Grafik Capaian Cabang'}
            </h2>
          </div>
          <div className="inline-flex flex-wrap rounded-xl bg-slate-100 p-1 gap-1 self-start lg:self-auto">
            {(
              [
                { id: 'POIN', label: 'Total Poin' },
                { id: 'AGT', label: 'Net Anggota' },
                { id: 'OS_PERUBAHAN', label: 'OS Perubahan PAR' },
                { id: 'PAR_KASUS', label: 'PAR Selesai' },
                { id: 'TPK', label: 'OS TPK' },
              ] as { id: ProgresChartMetric; label: string }[]
            ).map((m) => (
              <button
                key={m.id}
                type="button"
                onClick={() => setChartMetric(m.id)}
                className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-colors whitespace-nowrap cursor-pointer ${
                  chartMetric === m.id
                    ? 'bg-[#0f5c63] text-white'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {m.label}
              </button>
            ))}
          </div>
        </div>

        {chartItems.length === 0 ? (
          <div className="py-10 text-center text-xs text-slate-400">
            Belum ada data grafik untuk ditampilkan pada periode {period}.
          </div>
        ) : (
          <div className="w-full overflow-x-auto pb-1">
            <div
              style={{
                minWidth:
                  chartItems.length > 5
                    ? `${chartItems.length * 80}px`
                    : '100%',
                height: 320,
              }}
            >
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={chartItems}
                  margin={{ top: 12, right: 16, left: 4, bottom: 20 }}
                  barCategoryGap="26%"
                >
                  <CartesianGrid
                    strokeDasharray="3 3"
                    vertical={false}
                    stroke="#e2e8f0"
                  />
                  <XAxis
                    dataKey="shortName"
                    tick={{ fontSize: 11, fill: '#334155', fontWeight: 600 }}
                    axisLine={{ stroke: '#cbd5e1' }}
                    tickLine={false}
                    interval={0}
                  />
                  <YAxis
                    width={68}
                    tickFormatter={(val: number) =>
                      formatCompactAxisID(val, isCurrencyMetric)
                    }
                    tick={{ fontSize: 11, fill: '#64748b' }}
                    axisLine={false}
                    tickLine={false}
                  />
                  <ReferenceLine y={0} stroke="#64748b" strokeWidth={1.2} />
                  <Tooltip
                    cursor={{ fill: '#f1f5f9', opacity: 0.7 }}
                    content={({ active, payload }) => {
                      if (!active || !payload || payload.length === 0) {
                        return null;
                      }
                      const datum = payload[0]?.payload as ChartDatum | undefined;
                      if (!datum) return null;

                      return (
                        <div className="rounded-xl bg-white border border-slate-200 shadow-lg p-3 text-xs space-y-1 min-w-[190px]">
                          <div className="font-extrabold text-slate-900 border-b border-slate-100 pb-1">
                            {datum.nama}
                          </div>
                          <div className="flex items-center justify-between gap-4">
                            <span className="text-slate-600 font-semibold">
                              {activeMetricInfo.label}:
                            </span>
                            <span
                              className={`font-mono font-extrabold ${
                                datum.isPositiveStyle
                                  ? 'text-[#0f5c63]'
                                  : 'text-rose-600'
                              }`}
                            >
                              {formatChartValue(datum.capaian)}
                            </span>
                          </div>
                        </div>
                      );
                    }}
                  />
                  <Bar
                    dataKey="capaian"
                    name={activeMetricInfo.label}
                    radius={[4, 4, 0, 0]}
                    maxBarSize={36}
                  >
                    {chartItems.map((entry, idx) => (
                      <Cell
                        key={`cell-${entry.nama}-${idx}`}
                        fill={entry.isPositiveStyle ? '#0f5c63' : '#e11d48'}
                      />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        )}
      </div>

      {/* Tabel Rekap Kinerja Staf */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Rekap Kinerja Staf
            </h2>
          </div>
          <div className="flex flex-wrap items-center gap-2 w-full sm:w-auto">
            {!isStaffMode && (
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Cari nama staf..."
                className="text-xs px-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none flex-1 sm:w-48 min-h-[38px]"
              />
            )}
            {isManagerRole && (
              <button
                type="button"
                onClick={handleToggleActivePanel}
                className={`inline-flex items-center gap-1.5 text-xs font-bold px-3 py-2 rounded-xl border transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[38px] ${
                  activePanelOpen
                    ? 'bg-[#0f5c63] text-white border-[#0f5c63]'
                    : 'bg-slate-50 hover:bg-teal-50 text-slate-700 hover:text-teal-900 border-slate-200'
                }`}
                aria-expanded={activePanelOpen}
              >
                <SlidersHorizontal className="w-3.5 h-3.5 shrink-0" />
                <span>Atur Rentang</span>
                {activePanelOpen ? (
                  <ChevronUp className="w-3.5 h-3.5 shrink-0" />
                ) : (
                  <ChevronDown className="w-3.5 h-3.5 shrink-0" />
                )}
              </button>
            )}
            <div className="inline-flex items-center rounded-xl border border-slate-200 bg-slate-50 overflow-hidden shrink-0">
              <button
                type="button"
                onClick={() =>
                  tableScrollRef.current?.scrollBy({ left: -240, behavior: 'smooth' })
                }
                className="px-2.5 py-2 text-slate-700 hover:bg-teal-100 hover:text-teal-900 transition-colors cursor-pointer"
                aria-label="Geser tabel ke kiri"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <span className="text-[11px] font-semibold text-slate-500 px-1.5 select-none">
                Geser
              </span>
              <button
                type="button"
                onClick={() =>
                  tableScrollRef.current?.scrollBy({ left: 240, behavior: 'smooth' })
                }
                className="px-2.5 py-2 text-slate-700 hover:bg-teal-100 hover:text-teal-900 transition-colors cursor-pointer"
                aria-label="Geser tabel ke kanan"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
            {canCustomizeTables && (
              <button
                type="button"
                onClick={() => setCustomizeModalOpen(true)}
                className={`inline-flex items-center gap-1.5 text-xs font-bold px-3 py-2 rounded-xl border transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[38px] ${
                  activeTableCustomization
                    ? 'bg-amber-50 hover:bg-amber-100 text-amber-900 border-amber-300'
                    : 'bg-white hover:bg-slate-100 text-slate-700 border-slate-200'
                }`}
                title="Atur referensi sheet, rentang kolom, dan judul tabel (Khusus Manajer Cabang)"
                aria-label="Atur Tabel"
              >
                <Settings2 className="w-3.5 h-3.5 shrink-0" />
                <span>Atur Tabel</span>
                {activeTableCustomization && (
                  <span className="w-1.5 h-1.5 rounded-full bg-amber-500 shrink-0" />
                )}
              </button>
            )}
            <button
              type="button"
              onClick={() => setFullscreen(true)}
              className="inline-flex items-center gap-1.5 text-xs font-bold px-3.5 py-2 rounded-xl bg-teal-50 hover:bg-teal-100 text-teal-900 border border-teal-200/80 transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[38px]"
            >
              <Maximize2 className="w-3.5 h-3.5" />
              <span>Layar Penuh</span>
            </button>
          </div>
        </div>

        {/* Panel Pengaturan Auto-Header & Rentang Dinamis Terpisah (BULANAN / TAHUNAN — Khusus Manajer, Asmen, MSA/FSA) */}
        {isManagerRole && activePanelOpen && (
          <div className="rounded-xl border border-slate-200 bg-slate-50/85 p-3.5 sm:p-4 space-y-3.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="inline-flex items-center gap-1.5 text-xs font-bold text-slate-800">
                <SlidersHorizontal className="w-3.5 h-3.5 text-[#0f5c63] shrink-0" />
                <span>
                  Pengaturan Rentang & Kolom Kunci Sheet {period} (Auto-Header)
                </span>
              </div>
              <span className="text-[11px] font-semibold text-[#0f5c63] bg-white border border-teal-200/80 px-2.5 py-0.5 rounded-md tabular-nums">
                Kolom {activePeriodConfig.startCol}–{activePeriodConfig.endCol} · Header B
                {activePeriodConfig.headerRow} · Data B
                {activePeriodConfig.dataStartRow}+
              </span>
            </div>

            {/* 1. Rentang Tabel */}
            <div className="space-y-1.5">
              <div className="text-[11px] font-bold text-slate-700">
                Rentang Tabel (Judul Kolom Dibaca Otomatis dari Baris Header)
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                <label className="flex flex-col gap-1 min-w-0">
                  <span className="text-[10px] font-semibold text-slate-600">
                    Kolom Awal
                  </span>
                  <input
                    type="text"
                    maxLength={3}
                    value={activeDraft.startCol}
                    onChange={(e) =>
                      handleDraftColChange('startCol', e.target.value)
                    }
                    placeholder="A"
                    className="w-full px-2.5 py-1.5 text-xs font-bold uppercase text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                  />
                </label>
                <label className="flex flex-col gap-1 min-w-0">
                  <span className="text-[10px] font-semibold text-slate-600">
                    Kolom Akhir
                  </span>
                  <input
                    type="text"
                    maxLength={3}
                    value={activeDraft.endCol}
                    onChange={(e) =>
                      handleDraftColChange('endCol', e.target.value)
                    }
                    placeholder="Y"
                    className="w-full px-2.5 py-1.5 text-xs font-bold uppercase text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                  />
                </label>
                <label className="flex flex-col gap-1 min-w-0">
                  <span className="text-[10px] font-semibold text-slate-600">
                    Baris Header
                  </span>
                  <input
                    type="number"
                    min={1}
                    max={1000}
                    value={activeDraft.headerRow}
                    onChange={(e) =>
                      handleDraftRowChange('headerRow', e.target.value)
                    }
                    placeholder="1"
                    className="w-full px-2.5 py-1.5 text-xs font-mono font-bold text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                  />
                </label>
                <label className="flex flex-col gap-1 min-w-0">
                  <span className="text-[10px] font-semibold text-slate-600">
                    Baris Mulai Data
                  </span>
                  <input
                    type="number"
                    min={1}
                    max={5000}
                    value={activeDraft.dataStartRow}
                    onChange={(e) =>
                      handleDraftRowChange('dataStartRow', e.target.value)
                    }
                    placeholder="2"
                    className="w-full px-2.5 py-1.5 text-xs font-mono font-bold text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                  />
                </label>
              </div>
            </div>

            {/* 2. 6 Kolom Kunci */}
            <div className="space-y-1.5 pt-1 border-t border-slate-200/80">
              <div className="text-[11px] font-bold text-slate-700">
                6 Kolom Kunci (Grafik Capaian, 4 Kartu Ringkasan & Filter Sesi Staf)
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5">
                {KEY_COLUMN_FIELDS.map((field) => (
                  <label key={field.key} className="flex flex-col gap-1 min-w-0">
                    <span
                      className="text-[10px] font-semibold text-slate-600 truncate"
                      title={field.label}
                    >
                      {field.label}
                    </span>
                    <input
                      type="text"
                      maxLength={3}
                      value={activeDraft[field.key]}
                      onChange={(e) =>
                        handleDraftColChange(field.key, e.target.value)
                      }
                      placeholder={field.placeholder}
                      className="w-full px-2 py-1.5 text-xs font-bold uppercase text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                    />
                  </label>
                ))}
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 pt-1.5 border-t border-slate-200/80">
              <span className="text-[11px] text-slate-500">
                Pengaturan {period} tersimpan terpisah ke cloud dan menyinkronkan tabel, baris TOTAL, grafik, kartu ringkasan, serta filter staf.
              </span>
              <div className="flex items-center gap-2 ml-auto">
                <button
                  type="button"
                  onClick={handleApplyPeriodConfig}
                  className="px-3.5 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] text-white font-bold text-xs transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
                >
                  Terapkan
                </button>
                <button
                  type="button"
                  onClick={handleResetPeriodConfig}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white hover:bg-slate-100 text-slate-700 font-bold text-xs border border-slate-300 transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Reset Default</span>
                </button>
              </div>
            </div>
          </div>
        )}

        <div
          ref={tableScrollRef}
          className="table-scroll-x rounded-xl border border-slate-200 max-h-[520px]"
        >
          <table className="w-max min-w-full text-left border-collapse text-[11px] sm:text-xs">
            {activeCols.length > 0 && (
              <colgroup>
                {activeCols.map((col) => (
                  <col key={col.key} style={getColWidthStyle(col)} />
                ))}
              </colgroup>
            )}
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              {activeCols.length === 0 ? (
                <tr>
                  <th className="py-2.5 px-3.5 font-bold">Nama Staf</th>
                </tr>
              ) : (
                <tr>
                  {activeCols.map((col, idx) => (
                    <th
                      key={col.key}
                      style={getColWidthStyle(col)}
                      className={`py-2.5 font-bold text-[11px] tracking-[0.01em] border-r border-white/10 last:border-r-0 ${col.thClass} ${
                        col.isStickyName || (!hasStickyNameCol && idx === 0)
                          ? 'sticky left-0 z-30 bg-[#0f5c63] sticky-col-shadow-dark'
                          : ''
                      }`}
                    >
                      {col.label}
                    </th>
                  ))}
                </tr>
              )}
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {tableFiltered.length === 0 ? (
                <tr>
                  <td
                    colSpan={Math.max(activeCols.length, 1)}
                    className="py-8 text-center text-slate-400"
                  >
                    Belum ada data sheet {period}. Silakan unggah file Excel laporan atau muat
                    contoh data.
                  </td>
                </tr>
              ) : (
                renderTableRows(tableFiltered)
              )}
            </tbody>
            {tableFiltered.length > 0 && activeCols.length > 0 && (
              <tfoot className="bg-[#08383d] text-white font-extrabold border-t-2 border-cyan-700 sticky bottom-0 z-20">
                <tr>
                  {activeCols.map((col, idx) => {
                    const colStyle = getColWidthStyle(col);
                    if (col.isStickyName || (!hasStickyNameCol && idx === 0)) {
                      return (
                        <td
                          key={col.key}
                          style={colStyle}
                          className={`py-2.5 ${col.tdClass} text-white sticky left-0 z-30 bg-[#08383d] border-r border-cyan-800/70 sticky-col-shadow-dark`}
                        >
                          TOTAL ({tableFiltered.length})
                        </td>
                      );
                    }
                    if (col.isText) {
                      return (
                        <td
                          key={col.key}
                          style={colStyle}
                          className={`py-2.5 ${col.tdClass} text-cyan-200`}
                        >
                          —
                        </td>
                      );
                    }
                    const tot = columnTotals[col.key] || 0;
                    if (col.isPercent) {
                      return (
                        <td
                          key={col.key}
                          style={colStyle}
                          className={`py-2.5 ${col.tdClass} text-cyan-100`}
                        >
                          {formatNumberID(tot, 2)}%
                        </td>
                      );
                    }
                    const prefixPlus =
                      (col.isOsPerubahan || col.isNetAnggota) && tot > 0
                        ? '+'
                        : '';
                    return (
                      <td
                        key={col.key}
                        style={colStyle}
                        className={`py-2.5 ${col.tdClass} text-white`}
                      >
                        {prefixPlus}
                        {formatNumberID(tot)}
                      </td>
                    );
                  })}
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

      {period === 'BULANAN' && (
        <>
          <TahunanOpsBulananSection
            splRows={getSheetRowsCaseInsensitive(sheets, 'SPL')}
            staffFilterName={staffFilterName}
            staffFilterCandidates={
              sessionFilter.isStaffRestricted ? sessionFilter.candidates : null
            }
          />
          <LainLainDynamicSection
            rows={getSheetRowsCaseInsensitive(sheets, 'LAIN-LAIN')}
            staffFilterName={staffFilterName}
            staffFilterCandidates={
              sessionFilter.isStaffRestricted ? sessionFilter.candidates : null
            }
            rangeConfig={lainLainRange}
            canEditRange={isManagerRole}
            onApplyRange={onApplyLainLainRange}
            onResetRange={onResetLainLainRange}
          />
        </>
      )}

      {/* Modal Layar Penuh Laporan Progres (Auto Landscape + Portrait Fallback) */}
      <FullscreenTablePortal
        open={fullscreen}
        title={`Laporan Lengkap (${tableFiltered.length} Staf)`}
        subtitle="Mode layar penuh · Kolom pertama & judul terkunci"
        onClose={() => setFullscreen(false)}
        scrollRef={fsScrollRef}
        headerExtra={
          <div className="flex items-center gap-1.5">
            {canCustomizeTables && (
              <button
                type="button"
                onClick={() => setCustomizeModalOpen(true)}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg bg-amber-400/20 hover:bg-amber-400/30 text-amber-100 border border-amber-300/40 text-xs font-bold transition-colors cursor-pointer whitespace-nowrap"
                title="Atur referensi sheet, rentang kolom, dan judul tabel"
              >
                <Settings2 className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">Atur Tabel</span>
              </button>
            )}
            <div className="inline-flex rounded-lg bg-[#0f5c63] p-0.5 border border-cyan-700">
              {(['BULANAN', 'TAHUNAN'] as ProgresPeriod[]).map((p) => (
                <button
                  key={p}
                  type="button"
                  onClick={() => setPeriod(p)}
                  className={`px-2 sm:px-2.5 py-1 rounded-md text-[11px] sm:text-xs font-bold cursor-pointer ${
                    period === p
                      ? 'bg-white text-[#08383d]'
                      : 'text-cyan-200 hover:text-white'
                  }`}
                >
                  {p === 'BULANAN' ? 'Bulanan' : 'Tahunan'}
                </button>
              ))}
            </div>
          </div>
        }
      >
        <table className="w-max min-w-full text-left border-collapse text-[11px] sm:text-xs">
          {activeCols.length > 0 && (
            <colgroup>
              {activeCols.map((col) => (
                <col key={col.key} style={getColWidthStyle(col)} />
              ))}
            </colgroup>
          )}
          <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
            <tr>
              {activeCols.map((col, idx) => (
                <th
                  key={col.key}
                  style={getColWidthStyle(col)}
                  className={`py-2.5 font-bold text-[11px] tracking-[0.01em] border-r border-white/10 last:border-r-0 ${col.thClass} ${
                    col.isStickyName || (!hasStickyNameCol && idx === 0)
                      ? 'sticky left-0 z-30 bg-[#0f5c63] sticky-col-shadow-dark'
                      : ''
                  }`}
                >
                  {col.label}
                </th>
              ))}
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200 text-slate-800">
            {renderTableRows(tableFiltered)}
          </tbody>
          {tableFiltered.length > 0 && activeCols.length > 0 && (
            <tfoot className="bg-[#08383d] text-white font-extrabold sticky bottom-0 z-20 border-t-2 border-cyan-600">
              <tr>
                {activeCols.map((col, idx) => {
                  const colStyle = getColWidthStyle(col);
                  if (col.isStickyName || (!hasStickyNameCol && idx === 0)) {
                    return (
                      <td
                        key={col.key}
                        style={colStyle}
                        className={`py-2.5 ${col.tdClass} text-white sticky left-0 z-30 bg-[#08383d] border-r border-cyan-800/70 sticky-col-shadow-dark`}
                      >
                        TOTAL ({tableFiltered.length})
                      </td>
                    );
                  }
                  if (col.isText) {
                    return (
                      <td
                        key={col.key}
                        style={colStyle}
                        className={`py-2.5 ${col.tdClass} text-cyan-200`}
                      >
                        —
                      </td>
                    );
                  }
                  const tot = columnTotals[col.key] || 0;
                  if (col.isPercent) {
                    return (
                      <td
                        key={col.key}
                        style={colStyle}
                        className={`py-2.5 ${col.tdClass} text-cyan-100`}
                      >
                        {formatNumberID(tot, 2)}%
                      </td>
                    );
                  }
                  const prefixPlus =
                    (col.isOsPerubahan || col.isNetAnggota) && tot > 0
                      ? '+'
                      : '';
                  return (
                    <td
                      key={col.key}
                      style={colStyle}
                      className={`py-2.5 ${col.tdClass} text-white`}
                    >
                      {prefixPlus}
                      {formatNumberID(tot)}
                    </td>
                  );
                })}
              </tr>
            </tfoot>
          )}
        </table>
      </FullscreenTablePortal>

      {canCustomizeTables && (
        <TableCustomizeModal
          open={customizeModalOpen}
          onClose={() => setCustomizeModalOpen(false)}
          tableId={activeTableId}
          tableTitle={`Laporan Lengkap (${
            period === 'BULANAN' ? 'Bulanan' : 'Tahunan'
          })`}
          rangeNative
          defaultSheet={period}
          defaultStartCol={effectiveTablePeriodConfig.startCol}
          defaultEndCol={effectiveTablePeriodConfig.endCol}
          defaultHeaderRow={effectiveTablePeriodConfig.headerRow}
          defaultDataStartRow={effectiveTablePeriodConfig.dataStartRow}
          getSaveExtraConfig={(savedEntry) => {
            const nextCfg = sanitizeRekapSheetConfig({
              ...activePeriodConfig,
              startCol: savedEntry.startCol,
              endCol: savedEntry.endCol,
              headerRow: savedEntry.headerRow || activePeriodConfig.headerRow,
              dataStartRow:
                savedEntry.dataStartRow || activePeriodConfig.dataStartRow,
            });
            return period === 'BULANAN'
              ? { bulananConfig: nextCfg }
              : { tahunanConfig: nextCfg };
          }}
          getResetExtraConfig={() =>
            period === 'BULANAN'
              ? { bulananConfig: { ...DEFAULT_REKAP_SHEET_CONFIG } }
              : { tahunanConfig: { ...DEFAULT_REKAP_SHEET_CONFIG } }
          }
        />
      )}
        </>
      )}
    </section>
  );
}

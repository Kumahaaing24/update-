import type {
  AdmChecklistMap,
  ExcelSheetsMap,
  GenericSheetRow,
  ManagerAssignedTarget,
  MonitoringColumnsConfig,
  ParColumnsConfig,
  ParEstimationEntry,
  ParThresholdsConfig,
  RekapSheetConfig,
  StaffTargetReport,
} from '../types/branch';
import { normalizeNikText } from './authCrypto';
import {
  extractDetailParRows,
  matchesCtapStaffFilter,
  stripCtapStaffCodePrefix,
  sumDetailParRows,
} from './detailParAnalytics';
import {
  buildStableAdmChecklistKey,
  buildStableAdmKekuranganKey,
  DEFAULT_REKAP_SHEET_CONFIG,
  extractRekapSheetData,
  formatThresholdPctValue,
  getAdmChecklistEntry,
  getMonitoringRowFields,
  getParRowFields,
  getRekapCellByCol,
  getSheetRowsCaseInsensitive,
  isMonitoringItemCompleted,
  isSummaryRow,
  matchesStaffFilter,
  normalizeStaffName,
  sanitizeMonitoringColumns,
  sanitizeParColumns,
  sanitizeParThresholds,
} from './excelParser';
import {
  formatNumberID,
  formatRupiah,
  parseNumericValue,
} from './formatters';
import {
  buildParRootCauseAnalysis,
  buildWeeklyParTraffic,
  hasValidParChangeRow,
  parseParSignedAmount,
  type ParRootCauseAnalysis,
  type WeeklyParTrafficResult,
} from './parTrafficAnalytics';

export type PortfolioHealthStatus = 'SEHAT' | 'WASPADA' | 'KRITIS';

export interface SplStaffSummary {
  nama: string;
  os: number;
  parAmount: number;
  parPct: number;
}

export interface BulananStaffSummary {
  nama: string;
  parSelesai: number;
  osPerubahan: number;
  osPokokTpk: number;
  netAnggota: number;
  totalPoin: number;
}

export interface StaffLainLainPlan {
  staffName: string;
  staffNik: string;
  am: number;
  ak: number;
  estimasiNet: number;
  parNaikAgt: number;
  parNaikOs: number;
  parTurunAgt: number;
  parTurunOs: number;
  estimasiNetParAgt: number;
  estimasiNetParOs: number;
  rencanaMonitoring: number;
  rencanaTarget: string;
  status: 'DRAFT' | 'SENT';
  sentAtLabel: string;
  createdAtMs: number;
}

export interface StaffRadarMetrics {
  nama: string;
  hasSpl: boolean;
  hasBulanan: boolean;
  os: number;
  parAmount: number;
  parPct: number;
  osPerubahan: number;
  parSelesai: number;
  netAnggota: number;
  totalPoin: number;
  monTotal: number;
  monCompleted: number;
  monPending: number;
  admTotal: number;
  admPending: number;
  hasPlan: boolean;
  supervisionScore: number;
  supervisionReasons: string[];
}

export interface CtapBucketItem {
  key: string;
  label: string;
  client: number;
  os: number;
  sharePct: number;
}

export interface PlanVsRealizationResult {
  hasAnyPlan: boolean;
  submittedCount: number;
  totalExpectedStaff: number;
  submittedStaffNames: string[];
  unsubmittedStaffNames: string[];
  // Net Anggota
  plannedNetAnggota: number;
  plannedAm: number;
  plannedAk: number;
  actualNetAnggota: number;
  netGap: number;
  netProgressPct: number;
  netStatusLabel: string;
  netTone: 'emerald' | 'amber' | 'rose' | 'slate';
  // Perubahan PAR
  plannedNetParAgt: number;
  plannedNetParOs: number;
  actualOsPerubahan: number;
  actualParSelesai: number;
  parOsGap: number;
  parStatusLabel: string;
  parTone: 'emerald' | 'amber' | 'rose' | 'slate';
  // Monitoring
  plannedMonitoring: number;
  actualMonCompleted: number;
  actualMonTotal: number;
  actualMonPending: number;
  monGap: number;
  monProgressPct: number;
  monStatusLabel: string;
  monTone: 'emerald' | 'amber' | 'rose' | 'slate';
  // Single-staff plan details
  singleStaffPlan: StaffLainLainPlan | null;
  // Manager assigned target reference (if available)
  managerTargetRef: {
    hasTarget: boolean;
    netAnggota: number;
    monitoring: number;
    outstandingPar: number;
    assignedBy?: string;
    updatedAtLabel?: string;
  };
}

export interface CtapRiskAnalysis {
  hasData: boolean;
  totalRekPar: number;
  totalAgtPar: number;
  totalStatusClient: number;
  totalStatusOs: number;
  conditions: CtapBucketItem[];
  dominantCondition: CtapBucketItem | null;
  quickWin: {
    client: number;
    os: number;
    sharePct: number;
    belumBayarClient: number;
    belumBayarOs: number;
    tidakFullClient: number;
    tidakFullOs: number;
    belumKetutupClient: number;
    belumKetutupOs: number;
  };
  risikoBerat: {
    client: number;
    os: number;
    sharePct: number;
    tidakBergerakClient: number;
    tidakBergerakOs: number;
    kaburPindahClient: number;
    kaburPindahOs: number;
  };
  weekdays: CtapBucketItem[];
  peakWeekday: CtapBucketItem | null;
  categories: CtapBucketItem[];
  peakCategory: CtapBucketItem | null;
  products: CtapBucketItem[];
  peakProduct: CtapBucketItem | null;
}

export interface StaffEvaluationRadar {
  topPointStaff: StaffRadarMetrics | null;
  bestOsReductionStaff: StaffRadarMetrics | null;
  prioritySupervision: StaffRadarMetrics[];
}

export type ActionPlanStrategyKey =
  | 'RECOVERY_CENTER'
  | 'TANGGUNG_RENTENG'
  | 'TPK'
  | 'KUNJUNGAN_NEGOSIASI'
  | 'MONITORING_ADM'
  | 'SUPERVISI_CABANG';

export interface ActionPlanItem {
  id: string;
  strategyKey: ActionPlanStrategyKey;
  category: string;
  priority: 'TINGGI' | 'SEDANG' | 'FOKUS';
  title: string;
  detail: string;
}

export interface BranchAnalysisReport {
  scopeMode: 'BRANCH' | 'STAFF';
  scopeLabel: string;
  availableStaffOptions: string[];
  hasExcelData: boolean;
  // Block 1: Portfolio Health
  health: {
    status: PortfolioHealthStatus;
    thresholds: ParThresholdsConfig;
    rangeLabel: string;
    totalOs: number;
    totalParAmount: number;
    parPct: number;
    osPerubahan: number;
    parSelesai: number;
    osPokokTpk: number;
    netAnggota: number;
    totalPoin: number;
    detailParRowsCount: number;
    detailParBalance: number;
    admPending: number;
    admTotal: number;
    monPending: number;
    monCompleted: number;
    monTotal: number;
    executiveNarrative: string;
  };
  // Block 2: Plan vs Realization
  planComparison: PlanVsRealizationResult;
  // Block 3: CTAP Risk Patterns
  ctapRisk: CtapRiskAnalysis;
  // Block 3B: Weekly PAR Traffic (Col AV) & Root Cause Analysis (Col AT)
  weeklyParTraffic: WeeklyParTrafficResult;
  parRootCause: ParRootCauseAnalysis;
  // Block 4: Staff Evaluation Radar (Branch-level)
  staffRadar: StaffEvaluationRadar;
  // Block 5: Concrete Action Plan + WA Briefing
  actionPlan: ActionPlanItem[];
  whatsappBriefing: string;
}

const SPL_COL = {
  nama: 0, // A - Dusun Name
  os: 15, // P - Outstanding
  parAmount: 16, // Q - Outstanding Bermasalah
  parPct: 17, // R - PAR %
} as const;

function normalizeSplHeader(val: unknown): string {
  return String(val ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

function isSplNonStaffLabel(val: unknown): boolean {
  const s = normalizeSplHeader(val);
  if (!s || s === '-' || isSummaryRow(s)) return true;
  const banned = new Set([
    'NAMA',
    'NAMA STAF',
    'NAMA STAF LAPANG',
    'NAMA OFFICER',
    'OFFICER',
    'OFFICER NAME',
    'STAF',
    'STAF LAPANG',
    'DUSUN',
    'DUSUN NAME',
    'NAMA DUSUN',
    'NO',
    'NO.',
    'CABANG',
    'TOTAL CABANG',
  ]);
  return banned.has(s);
}

function getSplCell(row: GenericSheetRow, colIdx: number): unknown {
  if (Array.isArray(row._cols) && colIdx < row._cols.length) {
    return row._cols[colIdx] ?? '';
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
    num = parseFloat(normalizedStr.replace(/[^0-9.-]/g, ''));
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

function parseTargetNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const raw = String(val ?? '')
    .replace(/rp/gi, '')
    .replace(/\s+/g, '')
    .trim();
  if (!raw || raw === '-' || raw.toLowerCase() === 'nan') return 0;

  const dotGroups = raw.match(/^-?\d{1,3}(?:\.\d{3})+$/);
  if (dotGroups) {
    const parsed = parseFloat(dotGroups[0].replace(/\./g, ''));
    return Number.isFinite(parsed) ? parsed : 0;
  }

  const numMatch = raw.replace(',', '.').match(/-?\d+(?:\.\d+)?/);
  if (!numMatch) return 0;
  const parsed = parseFloat(numMatch[0]);
  return Number.isFinite(parsed) ? parsed : 0;
}

function isPlaceholderText(val?: string | null): boolean {
  const s = String(val ?? '').trim().toLowerCase();
  return (
    !s ||
    s === '-' ||
    s === '—' ||
    s === 'nihil' ||
    s === 'tidak ada' ||
    s === 'none' ||
    s === '0'
  );
}

function hasParEntryContent(entry?: ParEstimationEntry | null): boolean {
  if (!entry) return false;
  return Boolean(
    !isPlaceholderText(entry.namaAnggota) ||
      !isPlaceholderText(entry.center) ||
      Math.abs(parseTargetNumber(entry.outstanding)) > 0 ||
      !isPlaceholderText(entry.keterangan)
  );
}

function countMembersInEntry(entry: ParEstimationEntry): number {
  const rawName = (entry.namaAnggota || '').trim();
  if (rawName && !isPlaceholderText(rawName)) {
    const parts = rawName
      .split(/[\n,;]+/)
      .map((s) => s.trim())
      .filter((s) => s && !isPlaceholderText(s));
    return parts.length > 0 ? parts.length : 1;
  }
  if (Math.abs(parseTargetNumber(entry.outstanding)) > 0) return 1;
  return 0;
}

function getParSideTotals(
  items: ParEstimationEntry[] | undefined,
  fallbackAgt: unknown,
  fallbackOs: unknown
): { totalAgt: number; totalOs: number } {
  const validEntries = Array.isArray(items)
    ? items.filter((e) => hasParEntryContent(e))
    : [];
  if (validEntries.length > 0) {
    let totalAgt = 0;
    let totalOs = 0;
    validEntries.forEach((e) => {
      totalOs += Math.abs(parseTargetNumber(e.outstanding));
      totalAgt += countMembersInEntry(e);
    });
    return { totalAgt, totalOs };
  }
  return {
    totalAgt: Math.abs(parseTargetNumber(fallbackAgt)),
    totalOs: Math.abs(parseTargetNumber(fallbackOs)),
  };
}

function parseStaffTargetPlan(report: StaffTargetReport): StaffLainLainPlan {
  const am = parseTargetNumber(report.am);
  const ak = parseTargetNumber(report.ak);
  const naik = getParSideTotals(
    report.parNaikItems,
    report.parNaikAgt,
    report.parNaikOs
  );
  const turun = getParSideTotals(
    report.parTurunItems,
    report.parTurunAgt,
    report.parTurunOs
  );

  let estimasiNetParAgt = naik.totalAgt - turun.totalAgt;
  let estimasiNetParOs = naik.totalOs - turun.totalOs;

  if (
    naik.totalAgt === 0 &&
    turun.totalAgt === 0 &&
    report.netParAgt !== undefined &&
    String(report.netParAgt).trim() !== ''
  ) {
    estimasiNetParAgt = parseTargetNumber(report.netParAgt);
  }
  if (
    naik.totalOs === 0 &&
    turun.totalOs === 0 &&
    report.netParOs !== undefined &&
    String(report.netParOs).trim() !== ''
  ) {
    estimasiNetParOs = parseTargetNumber(report.netParOs);
  }

  return {
    staffName: String(report.staffName || '').trim(),
    staffNik: String(report.staffNik || '').trim(),
    am,
    ak,
    estimasiNet: am - ak,
    parNaikAgt: naik.totalAgt,
    parNaikOs: naik.totalOs,
    parTurunAgt: turun.totalAgt,
    parTurunOs: turun.totalOs,
    estimasiNetParAgt,
    estimasiNetParOs,
    rencanaMonitoring: Math.max(0, parseTargetNumber(report.monitoring)),
    rencanaTarget: String(report.rencanaTarget || '').trim(),
    status: report.status === 'SENT' ? 'SENT' : 'DRAFT',
    sentAtLabel: report.sentAtLabel || report.createdAtLabel || '',
    createdAtMs: Number(report.createdAtMs || 0),
  };
}

function formatPctID(val: number): string {
  const safe = Number.isFinite(val) ? val : 0;
  return `${safe.toFixed(2).replace('.', ',')}%`;
}

function formatSignedNumberID(val: number): string {
  const safe = Math.round(Number.isFinite(val) ? val : 0);
  if (safe > 0) return `+${formatNumberID(safe)}`;
  if (safe < 0) return `-${formatNumberID(Math.abs(safe))}`;
  return '0';
}

function formatSignedRupiahID(val: number): string {
  const safe = Math.round(Number.isFinite(val) ? val : 0);
  if (safe > 0) return `+${formatRupiah(safe)}`;
  if (safe < 0) return `-${formatRupiah(Math.abs(safe))}`;
  return 'Rp 0';
}

function staffNamesMatch(a: string, b: string): boolean {
  const na = normalizeStaffName(a);
  const nb = normalizeStaffName(b);
  if (!na || !nb || na === '-' || nb === '-') return false;
  return matchesStaffFilter(na, nb) || matchesStaffFilter(nb, na);
}

function matchesStaffOrNik(
  candidateName: string,
  candidateNik: string | undefined,
  targetName: string,
  targetNik?: string | null
): boolean {
  const normCandNik = normalizeNikText(candidateNik || '');
  const normTargetNik = normalizeNikText(targetNik || '');
  if (normCandNik && normTargetNik && normCandNik === normTargetNik) {
    return true;
  }
  return staffNamesMatch(candidateName, targetName);
}

function computeProgressPct(actual: number, planned: number): number {
  if (planned <= 0) {
    return actual > 0 ? 100 : 0;
  }
  if (actual <= 0) return 0;
  return Math.max(0, Math.min(100, Math.round((actual / planned) * 100)));
}

function getHealthStatus(
  parPct: number,
  thresholds: ParThresholdsConfig
): PortfolioHealthStatus {
  if (parPct < thresholds.sehatMax) return 'SEHAT';
  if (parPct <= thresholds.waspadaMax) return 'WASPADA';
  return 'KRITIS';
}

function getHealthRangeLabel(
  status: PortfolioHealthStatus,
  thresholds: ParThresholdsConfig
): string {
  const sehatStr = formatThresholdPctValue(thresholds.sehatMax);
  const waspadaStr = formatThresholdPctValue(thresholds.waspadaMax);
  if (status === 'SEHAT') return `< ${sehatStr}%`;
  if (status === 'WASPADA') return `${sehatStr}%–${waspadaStr}%`;
  return `> ${waspadaStr}%`;
}

function pickTopBucket(items: CtapBucketItem[]): CtapBucketItem | null {
  const nonZero = items.filter((item) => item.os > 0 || item.client > 0);
  if (nonZero.length === 0) return null;
  return [...nonZero].sort((a, b) => {
    if (b.os !== a.os) return b.os - a.os;
    return b.client - a.client;
  })[0];
}

export interface ComputeBranchAnalysisParams {
  sheets: ExcelSheetsMap;
  bulananConfig?: Partial<RekapSheetConfig> | null;
  parColumns?: Partial<ParColumnsConfig> | null;
  monitoringColumns?: Partial<MonitoringColumnsConfig> | null;
  parThresholds?: Partial<ParThresholdsConfig> | null;
  admChecklist: AdmChecklistMap;
  staffTargets: StaffTargetReport[];
  managerAssignedTargets?: ManagerAssignedTarget[];
  /** Pass 'ALL' for Branch accumulation, or a staff name for Single Staff mode */
  selectedStaff: string;
  /** Optional NIK when locked to a logged-in STAF LAPANG */
  lockedStaffNik?: string | null;
  /** Optional branch name / date label for WA briefing header */
  branchDisplayName?: string;
}

export function computeBranchAnalysis({
  sheets,
  bulananConfig,
  parColumns,
  monitoringColumns,
  parThresholds,
  admChecklist,
  staffTargets,
  managerAssignedTargets = [],
  selectedStaff,
  lockedStaffNik,
  branchDisplayName = 'Cabang mY Branch.',
}: ComputeBranchAnalysisParams): BranchAnalysisReport {
  const isBranchScope = !selectedStaff || selectedStaff === 'ALL';
  const effectiveParCols = sanitizeParColumns(parColumns);
  const effectiveMonCols = sanitizeMonitoringColumns(monitoringColumns);
  const effectiveThresholds = sanitizeParThresholds(parThresholds);

  // 1. Parse SPL (Cols A, P, Q, R)
  const splRaw = getSheetRowsCaseInsensitive(sheets, 'SPL');
  const splRows: SplStaffSummary[] = [];
  splRaw.forEach((row) => {
    if (typeof row._rowIndex === 'number' && row._rowIndex < 2) return;
    const nama = String(getSplCell(row, SPL_COL.nama) ?? '')
      .replace(/[\r\n]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    if (isSplNonStaffLabel(nama)) return;
    const os = parseNumericValue(getSplCell(row, SPL_COL.os));
    const parAmount = parseNumericValue(getSplCell(row, SPL_COL.parAmount));
    const parPct = parseSplParPct(
      getSplCell(row, SPL_COL.parPct),
      os,
      parAmount
    );
    splRows.push({ nama, os, parAmount, parPct });
  });

  // 2. Parse BULANAN (respecting active bulananConfig)
  const bulananExtracted = extractRekapSheetData(
    sheets['BULANAN'] || [],
    'BULANAN',
    bulananConfig
  );
  const bCfg = bulananExtracted.config;
  const bulananRows: BulananStaffSummary[] = bulananExtracted.dataRows.map(
    (row) => {
      const nama = String(
        getRekapCellByCol(row, bCfg.namaStaf, DEFAULT_REKAP_SHEET_CONFIG.namaStaf) ??
          ''
      )
        .replace(/\s+/g, ' ')
        .trim();
      return {
        nama,
        parSelesai: parseNumericValue(
          getRekapCellByCol(
            row,
            bCfg.parSelesai,
            DEFAULT_REKAP_SHEET_CONFIG.parSelesai
          )
        ),
        osPerubahan: parseNumericValue(
          getRekapCellByCol(
            row,
            bCfg.osPerubahan,
            DEFAULT_REKAP_SHEET_CONFIG.osPerubahan
          )
        ),
        osPokokTpk: parseNumericValue(
          getRekapCellByCol(
            row,
            bCfg.osPokokTpk,
            DEFAULT_REKAP_SHEET_CONFIG.osPokokTpk
          )
        ),
        netAnggota: parseNumericValue(
          getRekapCellByCol(
            row,
            bCfg.netAnggota,
            DEFAULT_REKAP_SHEET_CONFIG.netAnggota
          )
        ),
        totalPoin: parseNumericValue(
          getRekapCellByCol(
            row,
            bCfg.totalPoin,
            DEFAULT_REKAP_SHEET_CONFIG.totalPoin
          )
        ),
      };
    }
  );

  // 3. Parse CTAP (Cols A..BL)
  const ctapAllRows = extractDetailParRows(
    getSheetRowsCaseInsensitive(sheets, 'CTAP')
  );

  // 4. Parse DETAIL PAR (respecting parColumns; abaikan baris nominal/keterangan kosong)
  const detailParRows = getSheetRowsCaseInsensitive(sheets, 'DETAIL PAR')
    .map((r) => getParRowFields(r, effectiveParCols))
    .filter(
      (f) =>
        !isSummaryRow(f.clientName) &&
        !isSummaryRow(f.officerName) &&
        !isSummaryRow(f.ketPar) &&
        hasValidParChangeRow(f.ketPar, f.rawTotalBalance)
    );

  // 5. Parse DETAIL MONITORING (respecting monitoringColumns + admChecklist)
  const monRaw = getSheetRowsCaseInsensitive(sheets, 'DETAIL MONITORING');
  const monItems = monRaw
    .map((r, idx) => {
      const fields = getMonitoringRowFields(r, effectiveMonCols);
      const legacyKey = `MON_${idx}_${fields.namaAnggota}_${fields.center}`.replace(
        /[^a-zA-Z0-9_]/g,
        '_'
      );
      const stableKey = buildStableAdmChecklistKey(
        'Monitoring',
        fields.namaAnggota,
        fields.center
      );
      const checkState = getAdmChecklistEntry(
        admChecklist,
        stableKey,
        legacyKey
      ) || { done: false, note: '' };
      const completed = isMonitoringItemCompleted(
        fields.statusMonitoring,
        checkState
      );
      return {
        namaStaf: fields.namaStaf,
        namaAnggota: fields.namaAnggota,
        completed,
      };
    })
    .filter(
      (item) =>
        item.namaStaf !== '' &&
        item.namaAnggota !== '' &&
        !isSummaryRow(item.namaAnggota)
    );

  // 6. Parse ADM (exact same rowKey logic as AdmView)
  const admRaw = getSheetRowsCaseInsensitive(sheets, 'ADM');
  const admItems = admRaw
    .map((r, idx) => {
      const cols = Array.isArray(r._cols) ? r._cols : [];
      const namaStaf = String(
        cols[1] !== undefined && cols[1] !== ''
          ? cols[1]
          : r['NAMA STAF '] || r['NAMA STAF'] || r['Nama Staf'] || ''
      ).trim();
      const namaAnggota = String(
        cols[2] !== undefined && cols[2] !== ''
          ? cols[2]
          : r['NAMA ANGGOTA '] || r['NAMA ANGGOTA'] || ''
      ).trim();
      const center = String(
        cols[3] !== undefined && cols[3] !== '' ? cols[3] : r['CENTER'] || '-'
      ).trim();
      const keterangan = String(
        cols[5] !== undefined && cols[5] !== ''
          ? cols[5]
          : r['KETERANAN'] || r['KETERANGAN'] || '-'
      ).trim();
      const legacyKey = `ADM_${idx}_${namaAnggota}_${center}`.replace(
        /[^a-zA-Z0-9_]/g,
        '_'
      );
      const baseStableKey = buildStableAdmChecklistKey(
        'Kekurangan Adm',
        namaAnggota,
        center
      );
      const stableKey = buildStableAdmKekuranganKey(
        namaAnggota,
        center,
        keterangan
      );
      const checkState = getAdmChecklistEntry(
        admChecklist,
        stableKey,
        baseStableKey,
        legacyKey
      ) || { done: false, note: '' };
      return {
        namaStaf,
        namaAnggota,
        done: Boolean(checkState.done || checkState.verifiedByAdmin),
      };
    })
    .filter(
      (item) =>
        item.namaStaf !== '' &&
        item.namaAnggota !== '' &&
        !isSummaryRow(item.namaAnggota)
    );

  // 7. Deduplicate latest staff plan per staff from Menu Lain-Lain (staffTargets)
  const latestPlanByStaffKey = new Map<string, StaffLainLainPlan>();
  const sortedTargets = [...(staffTargets || [])].sort((a, b) => {
    // Prefer SENT over DRAFT, then newest createdAtMs
    if (a.status !== b.status) {
      return a.status === 'SENT' ? -1 : 1;
    }
    return Number(b.createdAtMs || 0) - Number(a.createdAtMs || 0);
  });

  sortedTargets.forEach((report) => {
    const parsed = parseStaffTargetPlan(report);
    const normNik = normalizeNikText(parsed.staffNik);
    const normName = normalizeStaffName(parsed.staffName);
    const key = normNik || normName;
    if (!key) return;
    if (!latestPlanByStaffKey.has(key)) {
      latestPlanByStaffKey.set(key, parsed);
    }
  });
  const latestPlans = Array.from(latestPlanByStaffKey.values());

  // 8. Build canonical deduplicated staff roster across Excel sources
  const canonicalStaffList: string[] = [];
  const registerStaffName = (rawName: string) => {
    const cleaned = rawName.replace(/\s+/g, ' ').trim();
    if (!cleaned || cleaned === '-' || isSummaryRow(cleaned)) return;
    const alreadyExists = canonicalStaffList.some((existing) =>
      staffNamesMatch(existing, cleaned)
    );
    if (!alreadyExists) {
      canonicalStaffList.push(cleaned);
    }
  };

  splRows.forEach((r) => registerStaffName(r.nama));
  bulananRows.forEach((r) => registerStaffName(r.nama));
  ctapAllRows.forEach((r) =>
    registerStaffName(stripCtapStaffCodePrefix(r.namaStaf))
  );
  monItems.forEach((r) => registerStaffName(r.namaStaf));
  admItems.forEach((r) => registerStaffName(r.namaStaf));
  latestPlans.forEach((p) => registerStaffName(p.staffName));

  // Core Excel staff list for compliance check (SPL + BULANAN, fallback to canonical)
  const activeExcelStaffList: string[] = [];
  const registerExcelStaff = (rawName: string) => {
    const cleaned = rawName.replace(/\s+/g, ' ').trim();
    if (!cleaned || cleaned === '-' || isSummaryRow(cleaned)) return;
    if (!activeExcelStaffList.some((e) => staffNamesMatch(e, cleaned))) {
      activeExcelStaffList.push(cleaned);
    }
  };
  splRows.forEach((r) => registerExcelStaff(r.nama));
  bulananRows.forEach((r) => registerExcelStaff(r.nama));
  if (activeExcelStaffList.length === 0) {
    ctapAllRows.forEach((r) =>
      registerExcelStaff(stripCtapStaffCodePrefix(r.namaStaf))
    );
  }

  // 9. Build Per-Staff Radar Metrics (for Blok 4 — Branch Radar)
  const staffRadarList: StaffRadarMetrics[] = activeExcelStaffList.map(
    (staffName) => {
      const sSpl = splRows.filter((r) => staffNamesMatch(r.nama, staffName));
      const sBul = bulananRows.filter((r) =>
        staffNamesMatch(r.nama, staffName)
      );
      const sMon = monItems.filter((r) =>
        staffNamesMatch(r.namaStaf, staffName)
      );
      const sAdm = admItems.filter((r) =>
        staffNamesMatch(r.namaStaf, staffName)
      );

      const os = sSpl.reduce((acc, r) => acc + r.os, 0);
      const parAmount = sSpl.reduce((acc, r) => acc + r.parAmount, 0);
      const parPct =
        os > 0
          ? (parAmount / os) * 100
          : sSpl.length === 1
          ? sSpl[0].parPct
          : 0;

      const osPerubahan = sBul.reduce((acc, r) => acc + r.osPerubahan, 0);
      const parSelesai = sBul.reduce((acc, r) => acc + r.parSelesai, 0);
      const netAnggota = sBul.reduce((acc, r) => acc + r.netAnggota, 0);
      const totalPoin = sBul.reduce((acc, r) => acc + r.totalPoin, 0);

      const monTotal = sMon.length;
      const monCompleted = sMon.filter((m) => m.completed).length;
      const monPending = monTotal - monCompleted;
      const admTotal = sAdm.length;
      const admPending = sAdm.filter((a) => !a.done).length;
      const hasPlan = latestPlans.some((p) =>
        staffNamesMatch(p.staffName, staffName)
      );

      // Compute deterministic supervision priority score
      let supervisionScore = 0;
      const supervisionReasons: string[] = [];

      if (parPct > effectiveThresholds.waspadaMax) {
        supervisionScore += 45 + (parPct - effectiveThresholds.waspadaMax) * 2;
        supervisionReasons.push(`PAR tinggi ${formatPctID(parPct)}`);
      } else if (parPct >= effectiveThresholds.sehatMax) {
        supervisionScore += 20 + (parPct - effectiveThresholds.sehatMax) * 2;
        supervisionReasons.push(`PAR waspada ${formatPctID(parPct)}`);
      }

      if (netAnggota < 0) {
        supervisionScore += Math.min(35, Math.abs(netAnggota) * 6);
        supervisionReasons.push(`Net Anggota ${formatSignedNumberID(netAnggota)}`);
      }

      if (monPending > 0) {
        supervisionScore += Math.min(30, monPending * 2.5);
        supervisionReasons.push(`${formatNumberID(monPending)} monitoring pending`);
      }

      if (osPerubahan > 0) {
        supervisionScore += 15;
        supervisionReasons.push(
          `OS PAR naik ${formatSignedRupiahID(osPerubahan)}`
        );
      }

      return {
        nama: staffName,
        hasSpl: sSpl.length > 0,
        hasBulanan: sBul.length > 0,
        os,
        parAmount,
        parPct,
        osPerubahan,
        parSelesai,
        netAnggota,
        totalPoin,
        monTotal,
        monCompleted,
        monPending,
        admTotal,
        admPending,
        hasPlan,
        supervisionScore,
        supervisionReasons,
      };
    }
  );

  const bulananCandidates = staffRadarList.filter((s) => s.hasBulanan);
  const topPointStaff =
    bulananCandidates.length > 0
      ? [...bulananCandidates].sort((a, b) => b.totalPoin - a.totalPoin)[0]
      : null;

  const bestOsReductionStaff =
    bulananCandidates.length > 0
      ? [...bulananCandidates].sort((a, b) => a.osPerubahan - b.osPerubahan)[0]
      : null;

  const prioritySupervision = [...staffRadarList]
    .filter((s) => s.supervisionScore > 0)
    .sort((a, b) => {
      if (b.supervisionScore !== a.supervisionScore) {
        return b.supervisionScore - a.supervisionScore;
      }
      return b.parPct - a.parPct;
    })
    .slice(0, 2);

  // 10. Scope-filtered slices for Blocks 1, 2, 3, and 5
  const scopedSpl = isBranchScope
    ? splRows
    : splRows.filter((r) => staffNamesMatch(r.nama, selectedStaff));

  const scopedBulanan = isBranchScope
    ? bulananRows
    : bulananRows.filter((r) => staffNamesMatch(r.nama, selectedStaff));

  const scopedCtap = isBranchScope
    ? ctapAllRows
    : ctapAllRows.filter((r) =>
        matchesCtapStaffFilter(r.namaStaf, [selectedStaff], lockedStaffNik)
      );

  const scopedDetailPar = isBranchScope
    ? detailParRows
    : detailParRows.filter((r) =>
        staffNamesMatch(r.officerName, selectedStaff)
      );

  const scopedMon = isBranchScope
    ? monItems
    : monItems.filter((r) => staffNamesMatch(r.namaStaf, selectedStaff));

  const scopedAdm = isBranchScope
    ? admItems
    : admItems.filter((r) => staffNamesMatch(r.namaStaf, selectedStaff));

  // Block 1 Aggregates
  const totalOs = scopedSpl.reduce((acc, r) => acc + r.os, 0);
  const totalParAmount = scopedSpl.reduce((acc, r) => acc + r.parAmount, 0);
  const parPct =
    totalOs > 0
      ? (totalParAmount / totalOs) * 100
      : scopedSpl.length === 1
      ? scopedSpl[0].parPct
      : 0;
  const healthStatus = getHealthStatus(parPct, effectiveThresholds);
  const healthRangeLabel = getHealthRangeLabel(
    healthStatus,
    effectiveThresholds
  );
  const sehatLabel = formatThresholdPctValue(effectiveThresholds.sehatMax);
  const waspadaLabel = formatThresholdPctValue(effectiveThresholds.waspadaMax);

  const osPerubahan = scopedBulanan.reduce((acc, r) => acc + r.osPerubahan, 0);
  const parSelesai = scopedBulanan.reduce((acc, r) => acc + r.parSelesai, 0);
  const osPokokTpk = scopedBulanan.reduce((acc, r) => acc + r.osPokokTpk, 0);
  const netAnggota = scopedBulanan.reduce((acc, r) => acc + r.netAnggota, 0);
  const totalPoin = scopedBulanan.reduce((acc, r) => acc + r.totalPoin, 0);

  const detailParRowsCount = scopedDetailPar.length;
  const detailParBalance = scopedDetailPar.reduce(
    (acc, r) =>
      acc +
      parseParSignedAmount(
        r.rawTotalBalance,
        parseNumericValue(r.rawTotalBalance)
      ),
    0
  );

  const detailParTrafficInput = scopedDetailPar.map((r) => ({
    ketPar: r.ketPar,
    totalBalance: parseParSignedAmount(
      r.rawTotalBalance,
      parseNumericValue(r.rawTotalBalance)
    ),
    rawTotalBalance: r.rawTotalBalance,
    rawTanggal: r.rawTanggal,
    alasanPar: r.alasanPar,
    officerName: r.officerName,
  }));
  const masterRows = getSheetRowsCaseInsensitive(sheets, 'MASTER');
  const weeklyParTraffic = buildWeeklyParTraffic(
    detailParTrafficInput,
    masterRows
  );
  const parRootCause = buildParRootCauseAnalysis(detailParTrafficInput);

  const monTotal = scopedMon.length;
  const monCompleted = scopedMon.filter((m) => m.completed).length;
  const monPending = monTotal - monCompleted;

  const admTotal = scopedAdm.length;
  const admPending = scopedAdm.filter((a) => !a.done).length;

  const hasExcelData =
    splRows.length > 0 ||
    bulananRows.length > 0 ||
    ctapAllRows.length > 0 ||
    monItems.length > 0 ||
    admItems.length > 0 ||
    detailParRows.length > 0;

  const scopeWho = isBranchScope ? 'cabang' : selectedStaff;

  const osShortText =
    osPerubahan < 0
      ? `OS Perubahan turun ${formatRupiah(Math.abs(osPerubahan))}`
      : osPerubahan > 0
      ? `OS Perubahan naik ${formatRupiah(osPerubahan)}`
      : 'OS Perubahan masih Rp 0';

  const netShortText =
    netAnggota > 0
      ? `Net Anggota +${formatNumberID(netAnggota)}`
      : netAnggota < 0
      ? `Net Anggota ${formatSignedNumberID(netAnggota)}`
      : 'Net Anggota masih 0';

  const pulseLine = `${osShortText}, ${netShortText}, dan poin sudah ${formatNumberID(
    Math.round(totalPoin)
  )}.`;

  const healthDirectiveMap: Record<PortfolioHealthStatus, string> = {
    SEHAT:
      osPerubahan > 0
        ? `PAR ${scopeWho} masih di zona hijau (${formatPctID(
            parPct
          )} · ${formatRupiah(totalParAmount)} dari total OS ${formatRupiah(
            totalOs
          )}), namun OS Perubahan PAR sedang naik +${formatRupiah(
            osPerubahan
          )}. ${netShortText}, dan poin sudah ${formatNumberID(
            Math.round(totalPoin)
          )}. Segera evaluasi center yang mulai goyah dan tekan kenaikan PAR agar tidak melebar, sambil menjaga pertumbuhan Net Anggota!`
        : `Keren! PAR ${scopeWho} aman di zona hijau (${formatPctID(
            parPct
          )} · ${formatRupiah(totalParAmount)} dari total OS ${formatRupiah(
            totalOs
          )}). ${pulseLine} Pertahankan ritme solid ini dan terus dorong pertumbuhan Net Anggota sampai tutup bulan!`,
    WASPADA: `PAR ${scopeWho} lagi di zona kuning (${formatPctID(
      parPct
    )} · ${formatRupiah(totalParAmount)} dari total OS ${formatRupiah(
      totalOs
    )}). ${pulseLine} Yuk gas tagih harian, maksimalkan Tanggung Renteng & TPK, dan dorong penambahan anggota baru biar cepat balik ke zona hijau!`,
    KRITIS: `PAR ${scopeWho} lagi di zona merah (${formatPctID(
      parPct
    )} · ${formatRupiah(totalParAmount)} dari total OS ${formatRupiah(
      totalOs
    )}). ${pulseLine} Yuk kebut penagihan prioritas, jalankan TPK, Tanggung Renteng & Recovery Center, serta dorong penambahan anggota baru!`,
  };

  const executiveNarrative = hasExcelData
    ? healthDirectiveMap[healthStatus]
    : 'Belum ada data laporan aktif yang dimuat. Unggah laporan cabang lewat menu Pengaturan biar langsung kelihatan kondisi cabang & langkah lapangannya.';

  // Block 2: Plan (Lain-Lain) vs Realization (Excel)
  const scopedPlans = isBranchScope
    ? latestPlans
    : latestPlans.filter((p) =>
        matchesStaffOrNik(p.staffName, p.staffNik, selectedStaff, lockedStaffNik)
      );

  const singleStaffPlan = !isBranchScope && scopedPlans.length > 0 ? scopedPlans[0] : null;
  const hasAnyPlan = scopedPlans.length > 0;

  const submittedStaffNames: string[] = [];
  const unsubmittedStaffNames: string[] = [];
  if (isBranchScope) {
    activeExcelStaffList.forEach((excelStaff) => {
      const matched = latestPlans.some((p) =>
        staffNamesMatch(p.staffName, excelStaff)
      );
      if (matched) {
        submittedStaffNames.push(excelStaff);
      } else {
        unsubmittedStaffNames.push(excelStaff);
      }
    });
  } else {
    if (hasAnyPlan) {
      submittedStaffNames.push(selectedStaff);
    } else {
      unsubmittedStaffNames.push(selectedStaff);
    }
  }

  const plannedAm = scopedPlans.reduce((acc, p) => acc + p.am, 0);
  const plannedAk = scopedPlans.reduce((acc, p) => acc + p.ak, 0);
  const plannedNetAnggota = scopedPlans.reduce(
    (acc, p) => acc + p.estimasiNet,
    0
  );
  const plannedNetParAgt = scopedPlans.reduce(
    (acc, p) => acc + p.estimasiNetParAgt,
    0
  );
  const plannedNetParOs = scopedPlans.reduce(
    (acc, p) => acc + p.estimasiNetParOs,
    0
  );
  const plannedMonitoring = scopedPlans.reduce(
    (acc, p) => acc + p.rencanaMonitoring,
    0
  );

  // Net Anggota evaluation (positif (+) adalah pertumbuhan anggota bersih yang baik)
  const netGap = Math.round(netAnggota - plannedNetAnggota);
  const hasPositiveNetTarget = hasAnyPlan && plannedNetAnggota > 0;
  let netStatusLabel = 'Target belum diisi';
  let netTone: 'emerald' | 'amber' | 'rose' | 'slate' = 'slate';
  if (hasAnyPlan) {
    if (hasPositiveNetTarget) {
      if (netGap > 0) {
        netStatusLabel = `Lewati target +${formatNumberID(netGap)} Agt`;
        netTone = 'emerald';
      } else if (netGap === 0) {
        netStatusLabel = 'Tercapai sesuai target';
        netTone = 'emerald';
      } else if (netAnggota > 0) {
        netStatusLabel = `Bertumbuh, kurang ${formatNumberID(Math.abs(netGap))} Agt`;
        netTone = 'amber';
      } else {
        netStatusLabel = `Kurang ${formatNumberID(Math.abs(netGap))} Agt`;
        netTone = netAnggota < 0 ? 'rose' : 'amber';
      }
    } else if (netAnggota > 0) {
      netStatusLabel = `Bertumbuh +${formatNumberID(netAnggota)} Agt`;
      netTone = 'emerald';
    } else if (netAnggota === 0) {
      netStatusLabel = 'Belum bertambah (0 Agt)';
      netTone = 'amber';
    } else {
      netStatusLabel = `Turun ${formatSignedNumberID(netAnggota)} Agt`;
      netTone = 'rose';
    }
  } else if (netAnggota > 0) {
    netStatusLabel = `Bertumbuh +${formatNumberID(netAnggota)} Agt`;
    netTone = 'emerald';
  } else if (netAnggota < 0) {
    netStatusLabel = `Turun ${formatSignedNumberID(netAnggota)} Agt`;
    netTone = 'rose';
  }

  // PAR Perubahan evaluation:
  // - Nilai positif (+ / naik) pada OS Perubahan PAR SELALU berarti tunggakan bertambah (tidak bagus / berisiko).
  // - Hanya nilai negatif (- / turun) atau 0 terkendali yang dinilai membaik / on-track.
  const parOsGap = Math.round(osPerubahan - plannedNetParOs);
  const isParRising = osPerubahan > 0;
  let parStatusLabel = 'Target PAR belum diisi';
  let parTone: 'emerald' | 'amber' | 'rose' | 'slate' = 'slate';
  if (isParRising) {
    parTone = 'rose';
    if (hasAnyPlan && parOsGap > 0) {
      parStatusLabel = `PAR naik +${formatRupiah(osPerubahan)} (meleset +${formatRupiah(parOsGap)})`;
    } else {
      parStatusLabel = `PAR naik +${formatRupiah(osPerubahan)} (wajib evaluasi)`;
    }
  } else if (hasAnyPlan) {
    if (parOsGap < 0) {
      parStatusLabel = `PAR turun, lebih baik ${formatRupiah(Math.abs(parOsGap))}`;
      parTone = 'emerald';
    } else if (parOsGap === 0) {
      parStatusLabel =
        osPerubahan < 0 ? 'PAR turun sesuai target' : 'PAR terkendali (Rp 0)';
      parTone = 'emerald';
    } else {
      parStatusLabel =
        osPerubahan < 0
          ? `PAR turun, kurang ${formatRupiah(parOsGap)} ke target`
          : `Belum turun, kurang ${formatRupiah(parOsGap)} ke target`;
      parTone = 'amber';
    }
  } else if (osPerubahan < 0) {
    parStatusLabel = `PAR turun -${formatRupiah(Math.abs(osPerubahan))}`;
    parTone = 'emerald';
  }

  // Monitoring evaluation
  const monGap = Math.round(monCompleted - plannedMonitoring);
  let monStatusLabel = 'Target monitoring belum diisi';
  let monTone: 'emerald' | 'amber' | 'rose' | 'slate' = 'slate';
  if (hasAnyPlan && plannedMonitoring > 0) {
    if (monGap > 0) {
      monStatusLabel = `Lewati target +${formatNumberID(monGap)} monitoring`;
      monTone = 'emerald';
    } else if (monGap === 0) {
      monStatusLabel = 'Pas sesuai target';
      monTone = 'emerald';
    } else {
      monStatusLabel = `Kurang ${formatNumberID(Math.abs(monGap))} monitoring`;
      monTone = monCompleted === 0 ? 'rose' : 'amber';
    }
  } else if (monTotal > 0) {
    monStatusLabel =
      monPending === 0
        ? 'Semua monitoring sudah beres'
        : `Sisa ${formatNumberID(monPending)} belum selesai`;
    monTone = monPending === 0 ? 'emerald' : 'amber';
  }

  // Manager Assigned Targets Reference
  const scopedManagerTargets = isBranchScope
    ? managerAssignedTargets
    : managerAssignedTargets.filter((t) =>
        matchesStaffOrNik(t.staffName, t.staffNik, selectedStaff, lockedStaffNik)
      );
  const managerTargetRef = {
    hasTarget: scopedManagerTargets.length > 0,
    netAnggota: scopedManagerTargets.reduce((acc, t) => acc + (t.netAnggota || 0), 0),
    monitoring: scopedManagerTargets.reduce((acc, t) => acc + (t.monitoring || 0), 0),
    outstandingPar: scopedManagerTargets.reduce(
      (acc, t) => acc + (t.outstandingPar || 0),
      0
    ),
    assignedBy:
      scopedManagerTargets.length === 1
        ? scopedManagerTargets[0].assignedBy
        : undefined,
    updatedAtLabel:
      scopedManagerTargets.length === 1
        ? scopedManagerTargets[0].updatedAtLabel
        : undefined,
  };

  // Block 3: CTAP Risk Patterns & Collection Focus
  const ctapSum = sumDetailParRows(scopedCtap);
  const hasCtapData = scopedCtap.length > 0;

  const conditionRaw = [
    {
      key: 'tidakBergerak',
      label: 'Tidak Bergerak',
      client: ctapSum.tidakBergerakClient,
      os: ctapSum.tidakBergerakOs,
    },
    {
      key: 'belumKetutup',
      label: 'Ada (Belum Ketutup)',
      client: ctapSum.belumKetutupClient,
      os: ctapSum.belumKetutupOs,
    },
    {
      key: 'tidakFull',
      label: 'Ada (Tidak Full)',
      client: ctapSum.tidakFullClient,
      os: ctapSum.tidakFullOs,
    },
    {
      key: 'belumBayar',
      label: 'Ada (Belum Bayar)',
      client: ctapSum.belumBayarClient,
      os: ctapSum.belumBayarOs,
    },
    {
      key: 'sulitKetemu',
      label: 'Sulit Ketemu',
      client: ctapSum.sulitKetemuClient,
      os: ctapSum.sulitKetemuOs,
    },
    {
      key: 'belumTau',
      label: 'Belum Tau',
      client: ctapSum.belumTauClient,
      os: ctapSum.belumTauOs,
    },
    {
      key: 'kaburPindah',
      label: 'Kabur / Pindah',
      client: ctapSum.kaburPindahClient,
      os: ctapSum.kaburPindahOs,
    },
    {
      key: 'baru',
      label: 'PAR Baru',
      client: ctapSum.baruClient,
      os: ctapSum.baruOs,
    },
  ];

  const sumConditionsOs = conditionRaw.reduce((acc, c) => acc + c.os, 0);
  const denomStatusOs =
    ctapSum.totalStatusOs > 0 ? ctapSum.totalStatusOs : sumConditionsOs;

  const conditions: CtapBucketItem[] = conditionRaw.map((c) => ({
    ...c,
    sharePct: denomStatusOs > 0 ? (c.os / denomStatusOs) * 100 : 0,
  }));
  const dominantCondition = pickTopBucket(conditions);

  const quickWinClient =
    ctapSum.belumBayarClient +
    ctapSum.tidakFullClient +
    ctapSum.belumKetutupClient;
  const quickWinOs =
    ctapSum.belumBayarOs + ctapSum.tidakFullOs + ctapSum.belumKetutupOs;

  const risikoBeratClient =
    ctapSum.tidakBergerakClient + ctapSum.kaburPindahClient;
  const risikoBeratOs = ctapSum.tidakBergerakOs + ctapSum.kaburPindahOs;

  const weekdayRaw = [
    { key: 'senin', label: 'Senin', client: ctapSum.seninClient, os: ctapSum.seninOs },
    { key: 'selasa', label: 'Selasa', client: ctapSum.selasaClient, os: ctapSum.selasaOs },
    { key: 'rabu', label: 'Rabu', client: ctapSum.rabuClient, os: ctapSum.rabuOs },
    { key: 'kamis', label: 'Kamis', client: ctapSum.kamisClient, os: ctapSum.kamisOs },
    { key: 'jumat', label: 'Jumat', client: ctapSum.jumatClient, os: ctapSum.jumatOs },
  ];
  const weekdayOsTotal = weekdayRaw.reduce((acc, d) => acc + d.os, 0);
  const weekdays: CtapBucketItem[] = weekdayRaw.map((d) => ({
    ...d,
    sharePct: weekdayOsTotal > 0 ? (d.os / weekdayOsTotal) * 100 : 0,
  }));
  const peakWeekday = pickTopBucket(weekdays);

  const categoryRaw = [
    { key: 'khusus', label: 'Khusus', client: ctapSum.khususClient, os: ctapSum.khususOs },
    { key: 'nonTopUp', label: 'Non Top-Up', client: ctapSum.nonTopUpClient, os: ctapSum.nonTopUpOs },
    { key: 'reguler', label: 'Reguler', client: ctapSum.regulerClient, os: ctapSum.regulerOs },
  ];
  const categoryOsTotal = categoryRaw.reduce((acc, c) => acc + c.os, 0);
  const categories: CtapBucketItem[] = categoryRaw.map((c) => ({
    ...c,
    sharePct: categoryOsTotal > 0 ? (c.os / categoryOsTotal) * 100 : 0,
  }));
  const peakCategory = pickTopBucket(categories);

  const productRaw = [
    { key: 'pUmum', label: 'P. Umum', client: ctapSum.pUmumClient, os: ctapSum.pUmumOs },
    {
      key: 'pMikroBisnis',
      label: 'P. Mikro Bisnis',
      client: ctapSum.pMikroBisnisClient,
      os: ctapSum.pMikroBisnisOs,
    },
    { key: 'pArta', label: 'P. Arta', client: ctapSum.pArtaClient, os: ctapSum.pArtaOs },
    {
      key: 'pRenovasi',
      label: 'P. Renovasi',
      client: ctapSum.pRenovasiClient,
      os: ctapSum.pRenovasiOs,
    },
    { key: 'ppd', label: 'PPD', client: ctapSum.ppdClient, os: ctapSum.ppdOs },
    {
      key: 'pSanitasi',
      label: 'P. Sanitasi',
      client: ctapSum.pSanitasiClient,
      os: ctapSum.pSanitasiOs,
    },
  ];
  const productOsTotal = productRaw.reduce((acc, p) => acc + p.os, 0);
  const products: CtapBucketItem[] = productRaw.map((p) => ({
    ...p,
    sharePct: productOsTotal > 0 ? (p.os / productOsTotal) * 100 : 0,
  }));
  const peakProduct = pickTopBucket(products);

  const ctapRisk: CtapRiskAnalysis = {
    hasData: hasCtapData,
    totalRekPar: ctapSum.jmlRekeningPar,
    totalAgtPar: ctapSum.jmlAnggotaPar,
    totalStatusClient: ctapSum.totalStatusClient,
    totalStatusOs: denomStatusOs,
    conditions,
    dominantCondition,
    quickWin: {
      client: quickWinClient,
      os: quickWinOs,
      sharePct: denomStatusOs > 0 ? (quickWinOs / denomStatusOs) * 100 : 0,
      belumBayarClient: ctapSum.belumBayarClient,
      belumBayarOs: ctapSum.belumBayarOs,
      tidakFullClient: ctapSum.tidakFullClient,
      tidakFullOs: ctapSum.tidakFullOs,
      belumKetutupClient: ctapSum.belumKetutupClient,
      belumKetutupOs: ctapSum.belumKetutupOs,
    },
    risikoBerat: {
      client: risikoBeratClient,
      os: risikoBeratOs,
      sharePct: denomStatusOs > 0 ? (risikoBeratOs / denomStatusOs) * 100 : 0,
      tidakBergerakClient: ctapSum.tidakBergerakClient,
      tidakBergerakOs: ctapSum.tidakBergerakOs,
      kaburPindahClient: ctapSum.kaburPindahClient,
      kaburPindahOs: ctapSum.kaburPindahOs,
    },
    weekdays,
    peakWeekday,
    categories,
    peakCategory,
    products,
    peakProduct,
  };

  // Block 5: Langkah Nyata di Lapangan (4 Jurus Operasional Koperasi + Monitoring/ADM + Pendampingan Tim)
  const actionPlan: ActionPlanItem[] = [];

  const hasParPressure =
    isParRising || totalParAmount > 0 || detailParRowsCount > 0 || parOsGap > 0;
  const isParMissingTarget = hasAnyPlan && parOsGap > 0;
  const isParImprovingOrControlled = !isParRising && !isParMissingTarget;
  const isNetTargetAchieved =
    hasPositiveNetTarget && netAnggota >= plannedNetAnggota;
  const isNetGrowingTowardTarget =
    netAnggota > 0 && hasPositiveNetTarget && netAnggota < plannedNetAnggota;
  const needsNetBoost = netAnggota < 0 || (hasPositiveNetTarget && netGap < 0);

  // 1. RECOVERY CENTER (2-in-1: PAR Beres + Anggota Nambah)
  // Arah penilaian dipisah tegas:
  // - Net Anggota (+) = bagus/bertumbuh (bedakan antara sedang berproses menuju target vs sudah tembus target)
  // - PAR / OS Perubahan PAR (+) = naik / berisiko (TIDAK pernah on-track dan wajib dievaluasi)
  // - PAR (- atau 0 terkendali) = membaik / on-track
  if (netAnggota <= 0 && (isParRising || isParMissingTarget || hasParPressure)) {
    const netDetail =
      hasPositiveNetTarget && netGap < 0
        ? `kekurangan Net Anggota ${formatNumberID(Math.abs(netGap))} orang (hasil ${formatSignedNumberID(
            netAnggota
          )} vs target ${formatSignedNumberID(plannedNetAnggota)})`
        : `Net Anggota yang masih ${formatSignedNumberID(netAnggota)} orang`;
    const parDetail = isParRising
      ? `sekaligus menekan OS Perubahan PAR yang masih naik ${formatSignedRupiahID(
          osPerubahan
        )}${
          isParMissingTarget
            ? ` (meleset +${formatRupiah(parOsGap)} dari target)`
            : ''
        } (total PAR ${formatRupiah(totalParAmount)})`
      : isParMissingTarget
      ? `sekaligus mempercepat penurunan PAR yang masih kurang ${formatRupiah(
          parOsGap
        )} dari target (total PAR ${formatRupiah(totalParAmount)})`
      : `sekaligus bereskan PAR ${formatRupiah(totalParAmount)}`;

    actionPlan.push({
      id: 'act-recovery-center',
      strategyKey: 'RECOVERY_CENTER',
      category: 'RECOVERY CENTER',
      priority: 'TINGGI',
      title: 'Kejar Net Anggota & Tekan PAR Pakai Recovery Center (2-in-1)',
      detail: `Jalankan jurus 2-in-1 (target minimal 1 PAR selesai + 2 anggota baru) untuk menutup ${netDetail} ${parDetail}. Arahkan calon anggota baru yang kelompoknya belum cukup (kurang dari 6–8 orang) agar tetap bisa cair, dengan syarat ikut tanggung renteng membereskan 1 anggota bermasalah di center itu.`,
    });
  } else if (isParRising) {
    // Net Anggota positif (+), NAMUN PAR / OS Perubahan PAR masih naik (+) -> WAJIB EVALUASI!
    const netProgressClause = isNetTargetAchieved
      ? `Net Anggota (${formatSignedNumberID(
          netAnggota
        )} vs target ${formatSignedNumberID(
          plannedNetAnggota
        )}) sudah tercapai dan patut dipertahankan`
      : isNetGrowingTowardTarget
      ? `Net Anggota (${formatSignedNumberID(
          netAnggota
        )}) terus bertumbuh positif menuju target ${formatSignedNumberID(
          plannedNetAnggota
        )} (kurang ${formatNumberID(Math.abs(netGap))} orang)`
      : `Net Anggota (${formatSignedNumberID(
          netAnggota
        )}) menunjukkan pertumbuhan positif`;

    const parGapClause =
      hasAnyPlan && parOsGap > 0
        ? ` (meleset +${formatRupiah(parOsGap)} dari target ${formatSignedRupiahID(
            plannedNetParOs
          )})`
        : '';

    actionPlan.push({
      id: 'act-par-rising-eval',
      strategyKey: 'RECOVERY_CENTER',
      category: 'RECOVERY CENTER',
      priority: 'TINGGI',
      title: isNetTargetAchieved
        ? 'Net Anggota Tercapai, Namun PAR Masih Naik — Wajib Evaluasi'
        : 'Net Anggota Bertumbuh, Namun PAR Masih Naik — Wajib Evaluasi',
      detail: `${netProgressClause}, namun OS Perubahan PAR masih naik ${formatSignedRupiahID(
        osPerubahan
      )}${parGapClause} sehingga kondisi PAR belum aman dan wajib segera dievaluasi. Fokuskan penagihan harian pada tunggakan aktif, tangani center yang mulai goyah, cegah munculnya PAR baru, dan jalankan jurus Recovery Center (1 PAR selesai + 2 anggota baru) agar pertumbuhan anggota diiringi penurunan PAR.`,
    });
  } else if (isParMissingTarget || needsNetBoost) {
    // PAR tidak naik (<= 0), tetapi salah satu atau keduanya belum mencapai target
    if (isParMissingTarget && needsNetBoost) {
      const netPhrase =
        netAnggota > 0 && hasPositiveNetTarget
          ? `Net Anggota (${formatSignedNumberID(
              netAnggota
            )}) terus bertumbuh menuju target ${formatSignedNumberID(
              plannedNetAnggota
            )} (kurang ${formatNumberID(Math.abs(netGap))} orang)`
          : `kejar kekurangan ${formatNumberID(Math.abs(netGap))} Net Anggota`;
      const parPhrase =
        osPerubahan < 0
          ? `OS Perubahan PAR sudah turun ${formatSignedRupiahID(
              osPerubahan
            )}, namun masih perlu tambahan penurunan ${formatRupiah(
              parOsGap
            )} untuk mencapai target ${formatSignedRupiahID(plannedNetParOs)}`
          : `OS Perubahan PAR masih di Rp 0 dan perlu penurunan ${formatRupiah(
              parOsGap
            )} untuk mencapai target ${formatSignedRupiahID(plannedNetParOs)}`;

      actionPlan.push({
        id: 'act-target-net-par',
        strategyKey: 'RECOVERY_CENTER',
        category: 'RECOVERY CENTER',
        priority: parOsGap > 0 || netGap < -2 ? 'TINGGI' : 'SEDANG',
        title: 'Dorong Progres Net Anggota & Percepat Penurunan PAR',
        detail: `${netPhrase}, sementara ${parPhrase}. Fokuskan kunjungan lapangan dengan jurus 2-in-1 Recovery Center (1 PAR selesai + minimal 2 anggota baru) agar target Net Anggota dan penurunan PAR sama-sama tercapai.`,
      });
    } else if (isParMissingTarget) {
      const netClause = isNetTargetAchieved
        ? `Net Anggota (${formatSignedNumberID(
            netAnggota
          )} vs target ${formatSignedNumberID(
            plannedNetAnggota
          )}) sudah tercapai`
        : `Net Anggota (${formatSignedNumberID(
            netAnggota
          )}) bertumbuh positif`;
      const parClause =
        osPerubahan < 0
          ? `OS Perubahan PAR sudah mulai turun (${formatSignedRupiahID(
              osPerubahan
            )}), tetapi masih kurang ${formatRupiah(
              parOsGap
            )} dari target penurunan ${formatSignedRupiahID(plannedNetParOs)}`
          : `OS Perubahan PAR belum turun (Rp 0) dan masih kurang ${formatRupiah(
              parOsGap
            )} dari target ${formatSignedRupiahID(plannedNetParOs)}`;

      actionPlan.push({
        id: 'act-par-target-push',
        strategyKey: 'RECOVERY_CENTER',
        category: 'RECOVERY CENTER',
        priority: 'SEDANG',
        title: 'Jaga Net Anggota & Percepat Penurunan PAR ke Target',
        detail: `${netClause}, namun ${parClause}. Perkuat penagihan pada center bermasalah, cegah PAR baru, dan padukan dengan jurus Recovery Center (1 PAR selesai + 2 anggota baru) sampai target penurunan PAR tercapai.`,
      });
    } else {
      // PAR sudah turun / terkendali sesuai target, hanya Net Anggota yang masih berproses menuju target
      const parOkPhrase =
        osPerubahan < 0
          ? `OS Perubahan PAR membaik (turun ${formatSignedRupiahID(
              osPerubahan
            )})`
          : `OS Perubahan PAR terkendali (Rp 0)`;
      const netProgPhrase =
        netAnggota > 0
          ? `Net Anggota (${formatSignedNumberID(
              netAnggota
            )}) terus bertumbuh menuju target ${formatSignedNumberID(
              plannedNetAnggota
            )} (masih kurang ${formatNumberID(Math.abs(netGap))} orang)`
          : `Net Anggota (${formatSignedNumberID(
              netAnggota
            )}) masih kurang ${formatNumberID(
              Math.abs(netGap)
            )} orang dari target ${formatSignedNumberID(plannedNetAnggota)}`;

      actionPlan.push({
        id: 'act-net-target-push',
        strategyKey: 'RECOVERY_CENTER',
        category: 'RECOVERY CENTER',
        priority: netGap < -2 ? 'TINGGI' : 'SEDANG',
        title:
          netAnggota > 0
            ? 'PAR Terkendali — Dorong Net Anggota Hingga Tembus Target'
            : 'PAR Terkendali — Kejar Kekurangan Target Net Anggota',
        detail: `${parOkPhrase}, sementara ${netProgPhrase}. Pertahankan kedisiplinan angsuran agar tidak muncul PAR baru, sambil percepat rekrutmen anggota berkualitas dan manfaatkan Recovery Center di center yang solid.`,
      });
    }
  } else if (!hasAnyPlan) {
    actionPlan.push({
      id: 'act-target-input',
      strategyKey: 'SUPERVISI_CABANG',
      category: 'PENDAMPINGAN TIM',
      priority: 'SEDANG',
      title: isBranchScope
        ? 'Kunci Target Net Anggota & PAR Semua Staf Bulan Ini'
        : 'Kunci Target Net Anggota & PAR Bulan Ini',
      detail: isBranchScope
        ? 'Belum ada staf yang mengisi target bulan ini. Ajak seluruh tim segera mengunci target AM, AK, PU, PAR, dan Monitoring agar evaluasi progres Net Anggota dan penurunan PAR makin terukur.'
        : 'Isi terlebih dahulu target AM, AK, PU, PAR, dan Monitoring bulan ini agar progres pertumbuhan Net Anggota dan pengendalian PAR memiliki acuan yang jelas.',
    });
  } else if (isNetTargetAchieved && isParImprovingOrControlled) {
    const parGoodLabel =
      osPerubahan < 0
        ? `turun ${formatSignedRupiahID(osPerubahan)}`
        : 'terkendali di Rp 0';
    actionPlan.push({
      id: 'act-plan-maintain',
      strategyKey: 'RECOVERY_CENTER',
      category: 'RECOVERY CENTER',
      priority: 'FOKUS',
      title: 'Keren! Target Net Anggota & PAR Lagi On-Track',
      detail: `Hasil Net Anggota (${formatSignedNumberID(
        netAnggota
      )} vs target ${formatSignedNumberID(
        plannedNetAnggota
      )}) sudah tercapai dan OS Perubahan PAR ${parGoodLabel} sesuai target! Pertahankan ritme solid ini sampai tutup bulan dan tetap pakai jurus Recovery Center (1 PAR selesai + 2 anggota baru) kalau ada center yang mulai goyah.`,
    });
  } else {
    // Target sudah diisi namun target Net Anggota <= 0, sedangkan Net Anggota (+) & PAR turun/terkendali
    const parGoodLabel =
      osPerubahan < 0
        ? `turun ${formatSignedRupiahID(osPerubahan)}`
        : 'terkendali di Rp 0';
    actionPlan.push({
      id: 'act-plan-proportional',
      strategyKey: 'RECOVERY_CENTER',
      category: 'RECOVERY CENTER',
      priority: 'FOKUS',
      title: 'Progres Net Anggota Positif & PAR Terkendali',
      detail: `Net Anggota (${formatSignedNumberID(
        netAnggota
      )}) bertumbuh positif dan OS Perubahan PAR ${parGoodLabel}. Tetapkan target Net Anggota positif yang terukur serta jaga kedisiplinan penagihan dan Recovery Center agar kualitas portofolio tetap sehat sampai tutup bulan.`,
    });
  }

  // 2. GAS TAGIH & TANGGUNG RENTENG (Paling Cepat Bayar: Belum Bayar, Tidak Full, Belum Ketutup)
  if (hasCtapData && (quickWinClient > 0 || peakWeekday)) {
    const dayStr = peakWeekday
      ? ` — kasih perhatian ekstra di hari ${peakWeekday.label} (${formatNumberID(
          peakWeekday.client
        )} klien · ${formatRupiah(peakWeekday.os)})`
      : '';
    actionPlan.push({
      id: 'act-ctap-quickwin',
      strategyKey: 'TANGGUNG_RENTENG',
      category: 'GAS TAGIH & TANGGUNG RENTENG',
      priority: parPct >= effectiveThresholds.sehatMax ? 'TINGGI' : 'SEDANG',
      title: `Gas Tagih ${formatNumberID(
        quickWinClient
      )} Anggota Paling Cepat Bayar (${formatRupiah(quickWinOs)})`,
      detail: `Fokus datangi anggota yang paling gampang bayar (Belum Bayar ${formatNumberID(
        ctapSum.belumBayarClient
      )}, Tidak Full ${formatNumberID(
        ctapSum.tidakFullClient
      )}, Belum Ketutup ${formatNumberID(
        ctapSum.belumKetutupClient
      )})${dayStr}. Di center yang masih kompak, dorong Tanggung Renteng (iuran bareng nutup angsuran) — kalau dirasa keberatan, kecilkan dulu angsurannya pakai TPK.`,
    });
  }

  // 3. TPK (TOP UP KHUSUS) — PAR Berat (Tidak Bergerak & Kabur/Pindah)
  if (
    hasCtapData &&
    (risikoBeratOs > 0 || risikoBeratClient > 0 || peakProduct || peakCategory)
  ) {
    const prodNote =
      peakProduct && peakCategory
        ? ` dan awasi lebih ketat kategori ${peakCategory.label} serta produk ${peakProduct.label} (${formatRupiah(
            peakProduct.os
          )})`
        : peakProduct
        ? ` dan awasi lebih ketat produk ${peakProduct.label} (${formatRupiah(
            peakProduct.os
          )})`
        : '';
    actionPlan.push({
      id: 'act-ctap-heavy',
      strategyKey: 'TPK',
      category: 'TPK (TOP UP KHUSUS)',
      priority:
        risikoBeratOs > 0 && parPct > effectiveThresholds.waspadaMax
          ? 'TINGGI'
          : 'SEDANG',
      title: `Atasi ${formatNumberID(
        risikoBeratClient
      )} Anggota PAR Berat Pakai TPK & Kunjungan Khusus (${formatRupiah(
        risikoBeratOs
      )})`,
      detail: `Untuk ${formatNumberID(
        ctapSum.tidakBergerakClient
      )} anggota PAR berat (Tidak Bergerak), tawarkan jalur aman TPK—sisa pinjaman dicairkan ulang tanpa uang lebih keluar, tenor disesuaikan biar angsuran jadi jauh lebih ringan dan lancar lagi. Lakukan kunjungan khusus & lacak alamat ${formatNumberID(
        ctapSum.kaburPindahClient
      )} anggota Kabur/Pindah${prodNote}.`,
    });
  }

  // 4. KUNJUNGAN & NGOBROL SOLUSI (Alasan PAR Terbanyak & Naik-Turun Mingguan)
  if (parRootCause.hasData || weeklyParTraffic.hasDatedRows) {
    const top3Text = parRootCause.top3
      .map(
        (item, idx) =>
          `${idx + 1}) ${item.label} (${formatNumberID(item.cases)} kasus / ${item.sharePct
            .toFixed(1)
            .replace('.', ',')}%)`
      )
      .join(', ');

    const peakWeekNote = weeklyParTraffic.peakNaikWeek
      ? ` Lonjakan PAR tertinggi ada di ${weeklyParTraffic.peakNaikWeek.fullLabel} (${formatNumberID(
          weeklyParTraffic.peakNaikWeek.naikCases
        )} kasus · ${formatRupiah(weeklyParTraffic.peakNaikWeek.naikOs)}).`
      : '';

    const reasonTitle = parRootCause.dominant
      ? `Bereskan Alasan PAR Terbanyak: ${parRootCause.dominant.label} (${formatNumberID(
          parRootCause.dominant.cases
        )} Kasus)`
      : `Kawal Naik-Turun PAR Mingguan (${weeklyParTraffic.activeMonthLabel})`;

    const leadCauseText =
      parRootCause.hasData && top3Text
        ? `Alasan terbanyak: ${top3Text}.${peakWeekNote} `
        : peakWeekNote
        ? `${peakWeekNote.trim()} `
        : '';

    actionPlan.push({
      id: 'act-par-root-traffic',
      strategyKey: 'KUNJUNGAN_NEGOSIASI',
      category: 'KUNJUNGAN & NGOBROL SOLUSI',
      priority:
        parRootCause.dominant && parRootCause.dominant.sharePct >= 30
          ? 'TINGGI'
          : 'SEDANG',
      title: reasonTitle,
      detail: `${leadCauseText}Datangi langsung anggota yang susah ditemui, ajak ngobrol baik-baik untuk cari kesepakatan bayar yang sama-sama enak, dan perketat cek awal sebelum pencairan.`,
    });
  }

  // 5. MONITORING & ADM
  if (monPending > 0 || admPending > 0) {
    const parts: string[] = [];
    if (monPending > 0) {
      parts.push(
        `${formatNumberID(monPending)} item Monitoring Belum Selesai`
      );
    }
    if (admPending > 0) {
      parts.push(`${formatNumberID(admPending)} berkas Kekurangan ADM`);
    }
    actionPlan.push({
      id: 'act-adm-mon',
      strategyKey: 'MONITORING_ADM',
      category: 'MONITORING & ADM',
      priority: monPending >= 5 || admPending >= 5 ? 'TINGGI' : 'SEDANG',
      title: 'Bereskan Sisa Monitoring & Berkas ADM Hari Ini',
      detail: `Yuk langsung tuntaskan ${parts.join(
        ' dan '
      )} lewat menu Administrasi & Monitoring! Jangan tunggu numpuk di akhir bulan biar berkas pencairan tim tetap bersih dan aman.`,
    });
  } else if (monTotal > 0 || admTotal > 0) {
    actionPlan.push({
      id: 'act-adm-clear',
      strategyKey: 'MONITORING_ADM',
      category: 'MONITORING & ADM',
      priority: 'FOKUS',
      title: 'Mantap! Monitoring & Berkas ADM 100% Beres',
      detail: `Semua ${formatNumberID(
        monTotal
      )} jadwal monitoring dan ${formatNumberID(
        admTotal
      )} catatan ADM sudah tuntas tanpa sisa. Pertahankan kerja rapi ini di pencairan selanjutnya!`,
    });
  }

  // 6. PENDAMPINGAN TIM (Mode Cabang)
  if (isBranchScope && prioritySupervision.length > 0) {
    const names = prioritySupervision
      .map(
        (s) =>
          `${s.nama} (${s.supervisionReasons.slice(0, 2).join(', ')})`
      )
      .join(' dan ');
    actionPlan.push({
      id: 'act-branch-supervision',
      strategyKey: 'SUPERVISI_CABANG',
      category: 'PENDAMPINGAN TIM',
      priority: 'TINGGI',
      title: 'Dampingi Langsung Staf yang Butuh Bantuan Minggu Ini',
      detail: `Yuk turun bareng ke lapangan dan bantu ${names} biar performanya cepat naik lagi.${
        topPointStaff
          ? ` Jadikan ${topPointStaff.nama} (${formatNumberID(
              Math.round(topPointStaff.totalPoin)
            )} poin) sebagai panutan tim dan bagikan cara kerjanya ke rekan lain!`
          : ''
      }`,
    });
  }

  // Guarantee clean up to 6 high-signal action items
  const finalActionPlan = actionPlan.slice(0, 6);

  // Build WhatsApp Briefing Copy Text (santai, tegas, jelas, siap kirim ke grup WA cabang)
  const scopeTitle = isBranchScope
    ? `CABANG (${branchDisplayName})`
    : `STAF: ${selectedStaff.toUpperCase()}`;

  const waLines: string[] = [
    `*BRIEFING TIM LAPANGAN — mY Branch*`,
    `Cakupan: *${scopeTitle}*`,
    `Kondisi PAR: *${healthStatus} (${healthRangeLabel})* · *${formatPctID(parPct)}*`,
    `_${executiveNarrative}_`,
    ``,
    `*1. Cek Kondisi Saat Ini*`,
    `• Total OS: ${formatRupiah(totalOs)}`,
    `• OS Bermasalah (PAR): ${formatRupiah(totalParAmount)} (${formatPctID(parPct)})`,
    `• OS Perubahan: ${formatSignedRupiahID(osPerubahan)} | PAR Selesai: ${formatNumberID(parSelesai)} kasus`,
    `• Net Anggota: ${formatSignedNumberID(netAnggota)} | Total Poin: ${formatNumberID(Math.round(totalPoin))}`,
    ``,
    `*2. Target vs Hasil Nyata*`,
    `• Net Anggota: Hasil ${formatSignedNumberID(netAnggota)} vs Target ${formatSignedNumberID(plannedNetAnggota)} (${netStatusLabel})`,
    `• Perubahan PAR: Hasil ${formatSignedRupiahID(osPerubahan)} vs Target ${formatSignedRupiahID(plannedNetParOs)} (${parStatusLabel})`,
    `• Monitoring: Beres ${formatNumberID(monCompleted)}/${formatNumberID(monTotal)} vs Target ${formatNumberID(plannedMonitoring)} (${monStatusLabel})`,
  ];

  if (isBranchScope) {
    waLines.push(
      `• Kepatuhan Input Target: ${formatNumberID(submittedStaffNames.length)}/${formatNumberID(activeExcelStaffList.length)} orang`
    );
  } else if (singleStaffPlan?.rencanaTarget) {
    waLines.push(`• Catatan Target Staf: "${singleStaffPlan.rencanaTarget}"`);
  }

  if (hasCtapData) {
    waLines.push(
      ``,
      `*3. Peta PAR & Fokus Tagihan*`,
      `• Kondisi Terbanyak: ${
        dominantCondition
          ? `${dominantCondition.label} (${formatNumberID(dominantCondition.client)} klien · ${formatRupiah(dominantCondition.os)})`
          : '-'
      }`,
      `• Gas Tagih (Paling Cepat Bayar): ${formatNumberID(quickWinClient)} klien (${formatRupiah(quickWinOs)})`,
      `• PAR Berat (Butuh Kunjungan Khusus): ${formatNumberID(risikoBeratClient)} klien (${formatRupiah(risikoBeratOs)})`,
      `• Hari Paling Rawan: ${
        peakWeekday
          ? `${peakWeekday.label} (${formatNumberID(peakWeekday.client)} klien · ${formatRupiah(peakWeekday.os)})`
          : '-'
      }`,
      `• Kategori / Produk Paling Rawan: ${peakCategory?.label || '-'} / ${peakProduct?.label || '-'}`
    );
  }

  if (weeklyParTraffic.hasDatedRows) {
    waLines.push(
      ``,
      `*Naik-Turun PAR Mingguan (${weeklyParTraffic.activeMonthLabel}):*`,
      `• ${weeklyParTraffic.summaryText}`
    );
    weeklyParTraffic.weeks
      .filter((w) => w.totalCases > 0)
      .forEach((w) => {
        waLines.push(
          `• ${w.fullLabel}: Naik Kotor ${formatNumberID(w.naikCases)} kss (${formatRupiah(
            w.naikOs
          )}) | Penurunan ${formatNumberID(w.totalPenurunanCases)} kss (${formatRupiah(
            w.totalPenurunanOs === 0 ? 0 : -Math.abs(w.totalPenurunanOs)
          )} = Turun ${formatRupiah(w.turunOs)} + OS Berk. ${formatRupiah(
            w.osBerkurangOs
          )}) | Net ${w.netOs > 0 ? '+' : ''}${formatRupiah(w.netOs)}`
        );
      });
  }

  if (parRootCause.hasData) {
    waLines.push(``, `*Kenapa PAR Naik? (Top 3 Alasan):*`);
    parRootCause.top3.forEach((item, idx) => {
      waLines.push(
        `${idx + 1}. ${item.label}: ${formatNumberID(item.cases)} kasus (${item.sharePct
          .toFixed(1)
          .replace('.', ',')}%) · OS ${formatRupiah(item.totalOs)}`
      );
    });
  }

  if (isBranchScope && (topPointStaff || prioritySupervision.length > 0)) {
    waLines.push(``, `*4. Rapor & Pantauan Tim*`);
    if (topPointStaff) {
      waLines.push(
        `• Poin Tertinggi (Panutan Tim): *${topPointStaff.nama}* (${formatNumberID(Math.round(topPointStaff.totalPoin))} poin)`
      );
    }
    if (bestOsReductionStaff) {
      waLines.push(
        `• Penurunan PAR Terbaik: *${bestOsReductionStaff.nama}* (${formatSignedRupiahID(bestOsReductionStaff.osPerubahan)})`
      );
    }
    if (prioritySupervision.length > 0) {
      waLines.push(
        `• Butuh Pendampingan Khusus: ${prioritySupervision
          .map((s) => `${s.nama} (${s.supervisionReasons.slice(0, 2).join(', ')})`)
          .join(' | ')}`
      );
    }
  }

  waLines.push(``, `*LANGKAH NYATA DI LAPANGAN:*`);
  finalActionPlan.forEach((item, idx) => {
    waLines.push(
      `${idx + 1}. *[${item.category}]* *${item.title}*\n   ${item.detail}`
    );
  });
  waLines.push(
    ``,
    `_4 Jurus Andalan Lapangan: Recovery Center (2-in-1) · Gas Tagih & Tanggung Renteng · TPK (Top Up Khusus) · Kunjungan & Ngobrol Solusi. Semangat gas pol hari ini!_`
  );

  return {
    scopeMode: isBranchScope ? 'BRANCH' : 'STAFF',
    scopeLabel: isBranchScope ? 'Semua Cabang' : selectedStaff,
    availableStaffOptions: canonicalStaffList,
    hasExcelData,
    health: {
      status: healthStatus,
      thresholds: effectiveThresholds,
      rangeLabel: healthRangeLabel,
      totalOs,
      totalParAmount,
      parPct,
      osPerubahan,
      parSelesai,
      osPokokTpk,
      netAnggota,
      totalPoin,
      detailParRowsCount,
      detailParBalance,
      admPending,
      admTotal,
      monPending,
      monCompleted,
      monTotal,
      executiveNarrative,
    },
    planComparison: {
      hasAnyPlan,
      submittedCount: submittedStaffNames.length,
      totalExpectedStaff: isBranchScope ? activeExcelStaffList.length : 1,
      submittedStaffNames,
      unsubmittedStaffNames,
      plannedNetAnggota,
      plannedAm,
      plannedAk,
      actualNetAnggota: netAnggota,
      netGap,
      netProgressPct: computeProgressPct(netAnggota, plannedNetAnggota),
      netStatusLabel,
      netTone,
      plannedNetParAgt,
      plannedNetParOs,
      actualOsPerubahan: osPerubahan,
      actualParSelesai: parSelesai,
      parOsGap,
      parStatusLabel,
      parTone,
      plannedMonitoring,
      actualMonCompleted: monCompleted,
      actualMonTotal: monTotal,
      actualMonPending: monPending,
      monGap,
      monProgressPct:
        plannedMonitoring > 0
          ? computeProgressPct(monCompleted, plannedMonitoring)
          : monTotal > 0
          ? Math.round((monCompleted / monTotal) * 100)
          : 0,
      monStatusLabel,
      monTone,
      singleStaffPlan,
      managerTargetRef,
    },
    ctapRisk,
    weeklyParTraffic,
    parRootCause,
    staffRadar: {
      topPointStaff,
      bestOsReductionStaff,
      prioritySupervision,
    },
    actionPlan: finalActionPlan,
    whatsappBriefing: waLines.join('\n'),
  };
}

export interface ActionScriptExample {
  id: string;
  label: string;
  tone: 'Santai / Persuasif' | 'Tegas / Solutif';
  text: string;
}

export function getActionPlanScripts(
  strategyKey: ActionPlanStrategyKey,
  topStaffName?: string | null
): ActionScriptExample[] {
  const topStaffLabel =
    topStaffName && topStaffName.trim().length > 0
      ? topStaffName.trim()
      : '[Nama Staf Terbaik]';

  switch (strategyKey) {
    case 'RECOVERY_CENTER':
      return [
        {
          id: 'rc-calon',
          label: 'Obrolan ke Calon Anggota Baru',
          tone: 'Santai / Persuasif',
          text: 'Bu, kabar baik! Ibu sama teman-teman tetap bisa cair pinjaman pertama walaupun kelompoknya belum sampai 6–8 orang. Syaratnya gampang, kita pakai sistem Recovery Center—Ibu dan kelompok bantu tanggung renteng sedikit buat nutup tunggakan 1 anggota lama di sini, biar pinjaman Ibu bisa langsung proses.',
        },
        {
          id: 'rc-ketua',
          label: 'Obrolan ke Ketua/Anggota Center',
          tone: 'Tegas / Solutif',
          text: 'Bu, biar center kita makin ramai dan kuotanya aman, kita masukkan calon anggota baru ya. Nanti mereka ikut bantu bereskan tunggakan Ibu [Nama] lewat tanggung renteng, jadi sama-sama untung dan center balik lancar lagi.',
        },
      ];
    case 'TANGGUNG_RENTENG':
      return [
        {
          id: 'tr-tagih',
          label: 'Obrolan Gas Tagih (Anggota Belum Bayar/Tidak Full)',
          tone: 'Santai / Persuasif',
          text: 'Assalamualaikum Bu, saya mampir sebentar mau bantu cek angsuran minggu ini. Kalau hari ini belum bisa penuh, ada berapa dulu yang siap Bu? Biar catatan Ibu tetap aman dan nggak numpuk minggu depan.',
        },
        {
          id: 'tr-center',
          label: 'Obrolan Tanggung Renteng di Center',
          tone: 'Tegas / Solutif',
          text: 'Ibu-ibu, center kita ini kan kompak banget. Kebetulan Ibu [Nama] lagi ada kendala minggu ini. Gimana kalau kita bantu tanggung renteng dulu bareng-bareng biar jadwal center tetap aman? Kalau dirasa berat, nanti sisa pinjamannya kita kecilkan dulu angsurannya pakai TPK.',
        },
      ];
    case 'TPK':
      return [
        {
          id: 'tpk-tawar',
          label: 'Obrolan Tawarkan TPK (PAR Berat/Tidak Bergerak)',
          tone: 'Santai / Persuasif',
          text: 'Bu, saya datang bukan mau menekan, tapi mau kasih jalan keluar paling ringan. Sisa pinjaman Ibu sekarang tinggal Rp [Sisa], kalau angsuran yang sekarang terasa berat, kita pakai jalur TPK aja. Ini bukan utang baru yang keluar uang lagi, tapi sisa pinjamannya kita atur ulang jangka waktunya biar angsurannya jauh lebih kecil dan Ibu bisa bayar dengan tenang.',
        },
        {
          id: 'tpk-kunjungan',
          label: 'Obrolan Kunjungan Khusus',
          tone: 'Tegas / Solutif',
          text: 'Bu, kita cari jalan tengahnya bareng-bareng ya. Dari kemampuan Ibu sekarang, sanggupnya menyicil berapa per minggu? Nanti saya bantu hitungkan skema TPK-nya di aplikasi biar Ibu lihat langsung ringannya.',
        },
      ];
    case 'KUNJUNGAN_NEGOSIASI':
      return [
        {
          id: 'kn-susah',
          label: 'Obrolan Anggota Susah Ditemui',
          tone: 'Santai / Persuasif',
          text: 'Assalamualaikum Bu, maaf saya mampir sore/pagi biar pas Ibu ada di rumah. Saya cuma mau silaturahmi dan ngobrol santai aja soal pinjaman Ibu, kira-kira kendalanya di mana biar kita cari solusi yang sama-sama enak.',
        },
        {
          id: 'kn-atas-nama',
          label: 'Obrolan Pinjaman Atas Nama',
          tone: 'Tegas / Solutif',
          text: 'Bu, karena pinjaman ini tercatat atas nama Ibu, saya bantu dampingi ya. Yuk kita temui bareng pihak yang pakai dananya biar ada kesepakatan tertulis yang jelas, supaya nama baik Ibu di koperasi tetap terjaga.',
        },
      ];
    case 'MONITORING_ADM':
      return [
        {
          id: 'mon-berkas',
          label: 'Obrolan Minta Kelengkapan Berkas/Monitoring',
          tone: 'Santai / Persuasif',
          text: 'Bu, pinjaman Ibu kemarin sudah cair ya, semoga usahanya makin lancar! Saya izin mampir 5 menit buat foto monitoring usaha dan lengkapi tanda tangan/berkas administrasi yang kemarin kurang, biar arsip Ibu aman dan nanti kalau mau pinjam lagi prosesnya makin cepat.',
        },
        {
          id: 'mon-wa',
          label: 'Obrolan Pengingat Jadwal via WA',
          tone: 'Tegas / Solutif',
          text: 'Assalamualaikum Bu, izin mengingatkan jadwal foto monitoring usaha dan tanda tangan kelengkapan berkas pinjaman kemarin ya. Hari ini Ibu luang jam berapa biar saya mampir sebentar 5 menit saja, supaya arsip pinjaman Ibu beres hari ini.',
        },
      ];
    case 'SUPERVISI_CABANG':
    default:
      return [
        {
          id: 'sup-briefing',
          label: 'Obrolan Briefing Manajer ke Staf',
          tone: 'Santai / Persuasif',
          text: `Yuk minggu ini kita turun bareng ke lapangan, bukan buat nyalahin tapi buat beresin bareng-bareng center yang lagi berat. Nanti kita coba pakai cara kerja Mas/Mbak ${topStaffLabel} yang poinnya paling tinggi biar target kita cepat kejar.`,
        },
        {
          id: 'sup-target',
          label: 'Obrolan Kunci Target Harian ke Staf',
          tone: 'Tegas / Solutif',
          text: 'Hari ini kita fokus kunci 3 center prioritas dulu ya. Targetnya selesaikan PAR yang paling cepat bayar sambil jalanin Recovery Center—kalau ketemu anggota yang alot, langsung kabari biar kita datangi bareng.',
        },
      ];
  }
}


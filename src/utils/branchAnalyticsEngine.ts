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
  DEFAULT_REKAP_SHEET_CONFIG,
  extractRekapSheetData,
  formatThresholdPctValue,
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

export interface ActionPlanItem {
  id: string;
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

  // 4. Parse DETAIL PAR (respecting parColumns)
  const detailParRows = getSheetRowsCaseInsensitive(sheets, 'DETAIL PAR')
    .map((r) => getParRowFields(r, effectiveParCols))
    .filter(
      (f) =>
        Boolean(f.clientName) &&
        !isSummaryRow(f.clientName) &&
        !isSummaryRow(f.officerName)
    );

  // 5. Parse DETAIL MONITORING (respecting monitoringColumns + admChecklist)
  const monRaw = getSheetRowsCaseInsensitive(sheets, 'DETAIL MONITORING');
  const monItems = monRaw
    .map((r, idx) => {
      const fields = getMonitoringRowFields(r, effectiveMonCols);
      const rowKey = `MON_${idx}_${fields.namaAnggota}_${fields.center}`.replace(
        /[^a-zA-Z0-9_]/g,
        '_'
      );
      const checkState = admChecklist[rowKey] || { done: false, note: '' };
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
      const rowKey = `ADM_${idx}_${namaAnggota}_${center}`.replace(
        /[^a-zA-Z0-9_]/g,
        '_'
      );
      const checkState = admChecklist[rowKey] || { done: false, note: '' };
      return {
        namaStaf,
        namaAnggota,
        done: Boolean(checkState.done),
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
    (acc, r) => acc + parseNumericValue(r.rawTotalBalance),
    0
  );

  const detailParTrafficInput = scopedDetailPar.map((r) => ({
    ketPar: r.ketPar,
    totalBalance: parseNumericValue(r.rawTotalBalance),
    rawTanggal: r.rawTanggal,
    alasanPar: r.alasanPar,
  }));
  const weeklyParTraffic = buildWeeklyParTraffic(detailParTrafficInput);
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

  const scopeSubject = isBranchScope
    ? 'Portofolio cabang'
    : `Portofolio staf ${selectedStaff}`;

  const statusTextMap: Record<PortfolioHealthStatus, string> = {
    SEHAT: `berada pada kategori SEHAT (< ${sehatLabel}%)`,
    WASPADA: `berada pada kategori WASPADA (${sehatLabel}%–${waspadaLabel}%) dan memerlukan pengendalian aktif`,
    KRITIS: `berada pada kategori KRITIS (> ${waspadaLabel}%) sehingga perlu percepatan penagihan prioritas`,
  };

  const osTrendText =
    osPerubahan < 0
      ? `OS Perubahan membaik (turun ${formatRupiah(Math.abs(osPerubahan))})`
      : osPerubahan > 0
      ? `OS Perubahan mengalami kenaikan ${formatRupiah(osPerubahan)}`
      : 'OS Perubahan berada di posisi stagnan (Rp 0)';

  const netTrendText =
    netAnggota > 0
      ? `Net Anggota tumbuh ${formatSignedNumberID(netAnggota)} anggota`
      : netAnggota < 0
      ? `Net Anggota mengalami penyusutan ${formatSignedNumberID(netAnggota)} anggota`
      : 'Net Anggota masih stagnan (0 anggota)';

  const executiveNarrative = hasExcelData
    ? `${scopeSubject} ${statusTextMap[healthStatus]} dengan tingkat PAR ${formatPctID(
        parPct
      )} (OS Bermasalah ${formatRupiah(totalParAmount)} dari total OS ${formatRupiah(
        totalOs
      )}). Pada periode berjalan, ${osTrendText}, ${netTrendText}, serta mengumpulkan capaian ${formatNumberID(
        Math.round(totalPoin)
      )} poin.`
    : 'Belum ada data laporan aktif yang dimuat. Unggah laporan cabang melalui menu Pengaturan untuk menampilkan ringkasan portofolio.';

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

  // Net Anggota evaluation
  const netGap = Math.round(netAnggota - plannedNetAnggota);
  let netStatusLabel = 'Belum ada input rencana';
  let netTone: 'emerald' | 'amber' | 'rose' | 'slate' = 'slate';
  if (hasAnyPlan) {
    if (netGap > 0) {
      netStatusLabel = `Melampaui +${formatNumberID(netGap)} Agt`;
      netTone = 'emerald';
    } else if (netGap === 0) {
      netStatusLabel = 'Tercapai sesuai rencana';
      netTone = 'emerald';
    } else {
      netStatusLabel = `Kurang ${formatNumberID(Math.abs(netGap))} Agt`;
      netTone = netAnggota < 0 ? 'rose' : 'amber';
    }
  }

  // PAR Perubahan evaluation (more negative OS Perubahan is better)
  const parOsGap = Math.round(osPerubahan - plannedNetParOs);
  let parStatusLabel = 'Belum ada estimasi PAR';
  let parTone: 'emerald' | 'amber' | 'rose' | 'slate' = 'slate';
  if (hasAnyPlan) {
    if (parOsGap < 0) {
      parStatusLabel = `Lebih baik ${formatRupiah(Math.abs(parOsGap))} dari rencana`;
      parTone = 'emerald';
    } else if (parOsGap === 0) {
      parStatusLabel = 'Sesuai estimasi rencana';
      parTone = 'emerald';
    } else {
      parStatusLabel = `Deviasi naik +${formatRupiah(parOsGap)} dari rencana`;
      parTone = 'rose';
    }
  }

  // Monitoring evaluation
  const monGap = Math.round(monCompleted - plannedMonitoring);
  let monStatusLabel = 'Belum ada rencana monitoring';
  let monTone: 'emerald' | 'amber' | 'rose' | 'slate' = 'slate';
  if (hasAnyPlan && plannedMonitoring > 0) {
    if (monGap > 0) {
      monStatusLabel = `Melampaui +${formatNumberID(monGap)} monitoring`;
      monTone = 'emerald';
    } else if (monGap === 0) {
      monStatusLabel = 'Tercapai sesuai rencana';
      monTone = 'emerald';
    } else {
      monStatusLabel = `Kurang ${formatNumberID(Math.abs(monGap))} monitoring`;
      monTone = monCompleted === 0 ? 'rose' : 'amber';
    }
  } else if (monTotal > 0) {
    monStatusLabel =
      monPending === 0
        ? 'Seluruh monitoring selesai'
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

  // Di sheet CTAP bagian Hari (AI–AR), Kategori (AS–AX), dan Produk (BA–BL),
  // posisi kolom nominal OS dan jumlah klien pada sumber berada terbalik dari pasangan Status (P–AG).
  // Tukar pemetaan client & os agar jumlah klien, nominal Rupiah, label Puncak/Tertinggi,
  // serta panjang batang di menu Analisa selalu membaca variabel yang benar.
  const weekdayRaw = [
    { key: 'senin', label: 'Senin', client: ctapSum.seninOs, os: ctapSum.seninClient },
    { key: 'selasa', label: 'Selasa', client: ctapSum.selasaOs, os: ctapSum.selasaClient },
    { key: 'rabu', label: 'Rabu', client: ctapSum.rabuOs, os: ctapSum.rabuClient },
    { key: 'kamis', label: 'Kamis', client: ctapSum.kamisOs, os: ctapSum.kamisClient },
    { key: 'jumat', label: 'Jumat', client: ctapSum.jumatOs, os: ctapSum.jumatClient },
  ];
  const weekdayOsTotal = weekdayRaw.reduce((acc, d) => acc + d.os, 0);
  const weekdays: CtapBucketItem[] = weekdayRaw.map((d) => ({
    ...d,
    sharePct: weekdayOsTotal > 0 ? (d.os / weekdayOsTotal) * 100 : 0,
  }));
  const peakWeekday = pickTopBucket(weekdays);

  const categoryRaw = [
    { key: 'khusus', label: 'Khusus', client: ctapSum.khususOs, os: ctapSum.khususClient },
    { key: 'nonTopUp', label: 'Non Top-Up', client: ctapSum.nonTopUpOs, os: ctapSum.nonTopUpClient },
    { key: 'reguler', label: 'Reguler', client: ctapSum.regulerOs, os: ctapSum.regulerClient },
  ];
  const categoryOsTotal = categoryRaw.reduce((acc, c) => acc + c.os, 0);
  const categories: CtapBucketItem[] = categoryRaw.map((c) => ({
    ...c,
    sharePct: categoryOsTotal > 0 ? (c.os / categoryOsTotal) * 100 : 0,
  }));
  const peakCategory = pickTopBucket(categories);

  const productRaw = [
    { key: 'pUmum', label: 'P. Umum', client: ctapSum.pUmumOs, os: ctapSum.pUmumClient },
    {
      key: 'pMikroBisnis',
      label: 'P. Mikro Bisnis',
      client: ctapSum.pMikroBisnisOs,
      os: ctapSum.pMikroBisnisClient,
    },
    { key: 'pArta', label: 'P. Arta', client: ctapSum.pArtaOs, os: ctapSum.pArtaClient },
    {
      key: 'pRenovasi',
      label: 'P. Renovasi',
      client: ctapSum.pRenovasiOs,
      os: ctapSum.pRenovasiClient,
    },
    { key: 'ppd', label: 'PPD', client: ctapSum.ppdOs, os: ctapSum.ppdClient },
    {
      key: 'pSanitasi',
      label: 'P. Sanitasi',
      client: ctapSum.pSanitasiOs,
      os: ctapSum.pSanitasiClient,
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

  // Block 5: Rule-Based Concrete Action Plan (3-5 points)
  const actionPlan: ActionPlanItem[] = [];

  // 1. Plan vs Realization (Lain-Lain)
  if (!hasAnyPlan) {
    actionPlan.push({
      id: 'act-plan-input',
      category: 'Rencana Lain-Lain',
      priority: 'TINGGI',
      title: isBranchScope
        ? 'Lengkapi Input Rencana Target Staf di Menu Lain-Lain'
        : 'Segera Isi Rencana Target Pribadi di Menu Lain-Lain',
      detail: isBranchScope
        ? 'Belum ada input rencana target staf yang tercatat. Instruksikan staf lapang mengisi target AM, AK, Estimasi PAR, dan Monitoring agar evaluasi rencana berjalan akurat.'
        : 'Anda belum mengisi rencana target di menu Lain-Lain. Lengkapi estimasi AM, AK, PAR, dan strategi pencapaian sebagai panduan kerja bulanan.',
    });
  } else {
    const gapParts: string[] = [];
    if (netGap < 0) {
      gapParts.push(
        `kejar selisih Net Anggota sebesar ${formatNumberID(Math.abs(netGap))} anggota`
      );
    }
    if (parOsGap > 0) {
      gapParts.push(
        `tekan deviasi OS PAR sebesar ${formatRupiah(parOsGap)} agar kembali ke jalur rencana`
      );
    }
    if (isBranchScope && unsubmittedStaffNames.length > 0) {
      gapParts.push(
        `pastikan ${formatNumberID(
          unsubmittedStaffNames.length
        )} staf (${unsubmittedStaffNames.slice(0, 3).join(', ')}${
          unsubmittedStaffNames.length > 3 ? ', dll.' : ''
        }) melengkapi inputan menu Lain-Lain`
      );
    }

    if (gapParts.length > 0) {
      actionPlan.push({
        id: 'act-plan-gap',
        category: 'Evaluasi Target',
        priority: parOsGap > 0 || netGap < -2 ? 'TINGGI' : 'SEDANG',
        title: 'Kejar Gap Realisasi Terhadap Rencana Lain-Lain',
        detail: `Fokuskan tindak lanjut untuk ${gapParts.join('; ')}.`,
      });
    } else {
      actionPlan.push({
        id: 'act-plan-maintain',
        category: 'Evaluasi Target',
        priority: 'FOKUS',
        title: 'Pertahankan Momentum Pencapaian di Atas Rencana',
        detail: `Realisasi Net Anggota (${formatSignedNumberID(
          netAnggota
        )}) dan tren OS Perubahan (${formatSignedRupiahID(
          osPerubahan
        )}) sudah selaras atau melampaui rencana menu Lain-Lain. Jaga konsistensi hingga tutup bulan.`,
      });
    }
  }

  // 2. Quick Win Collection & Peak Weekday (CTAP)
  if (hasCtapData && (quickWinClient > 0 || peakWeekday)) {
    const dayStr = peakWeekday
      ? ` dengan jadwal pendampingan ekstra pada hari ${peakWeekday.label} (${formatNumberID(
          peakWeekday.client
        )} klien · ${formatRupiah(peakWeekday.os)})`
      : '';
    actionPlan.push({
      id: 'act-ctap-quickwin',
      category: 'Penagihan Quick Win',
      priority: parPct >= effectiveThresholds.sehatMax ? 'TINGGI' : 'SEDANG',
      title: `Prioritaskan Penagihan ${formatNumberID(
        quickWinClient
      )} Klien Quick Win (${formatRupiah(quickWinOs)})`,
      detail: `Fokus penagihan rutin pada kelompok peluang bayar tinggi (Belum Bayar ${formatNumberID(
        ctapSum.belumBayarClient
      )}, Tidak Full ${formatNumberID(
        ctapSum.tidakFullClient
      )}, Belum Ketutup ${formatNumberID(
        ctapSum.belumKetutupClient
      )})${dayStr}.`,
    });
  }

  // 3. Heavy Risk & Peak Risk Product/Category (CTAP)
  if (hasCtapData && (risikoBeratOs > 0 || peakProduct || peakCategory)) {
    const prodNote =
      peakProduct && peakCategory
        ? `Perketat mitigasi pada kategori ${peakCategory.label} dan produk ${peakProduct.label} (${formatRupiah(
            peakProduct.os
          )}).`
        : peakProduct
        ? `Perketat mitigasi pada produk ${peakProduct.label} (${formatRupiah(
            peakProduct.os
          )}).`
        : '';
    actionPlan.push({
      id: 'act-ctap-heavy',
      category: 'Mitigasi Risiko Berat',
      priority:
        risikoBeratOs > 0 && parPct > effectiveThresholds.waspadaMax
          ? 'TINGGI'
          : 'SEDANG',
      title: `Tangani Risiko Berat & Kunjungan Bersama (${formatNumberID(
        risikoBeratClient
      )} Klien · ${formatRupiah(risikoBeratOs)})`,
      detail: `Jadwalkan kunjungan bersama / penelusuran alamat untuk klien Tidak Bergerak (${formatNumberID(
        ctapSum.tidakBergerakClient
      )}) dan Kabur/Pindah (${formatNumberID(
        ctapSum.kaburPindahClient
      )}). ${prodNote}`.trim(),
    });
  }

  // 3B. Root Cause (Alasan PAR Col AT) & Weekly Traffic (Col AV)
  if (parRootCause.hasData || weeklyParTraffic.hasDatedRows) {
    const top3Text = parRootCause.top3
      .map(
        (item, idx) =>
          `${idx + 1}) ${item.label} (${formatNumberID(item.cases)} kasus / ${item.sharePct
            .toFixed(1)
            .replace('.', ',')}%)`
      )
      .join(', ');

    const trafficNote = weeklyParTraffic.peakNaikWeek
      ? `Puncak Naik PAR tercatat pada ${weeklyParTraffic.peakNaikWeek.fullLabel} (${formatNumberID(
          weeklyParTraffic.peakNaikWeek.naikCases
        )} kasus · ${formatRupiah(weeklyParTraffic.peakNaikWeek.naikOs)}).`
      : weeklyParTraffic.hasDatedRows
      ? weeklyParTraffic.summaryText
      : '';

    const reasonTitle = parRootCause.dominant
      ? `Evaluasi Akar Masalah PAR: ${parRootCause.dominant.label} (${formatNumberID(
          parRootCause.dominant.cases
        )} Kasus)`
      : `Pantau Traffic PAR Mingguan (${weeklyParTraffic.activeMonthLabel})`;

    const detailSegments: string[] = [];
    if (parRootCause.hasData && top3Text) {
      detailSegments.push(`Top 3 penyebab PAR: ${top3Text}.`);
    }
    if (trafficNote) {
      detailSegments.push(trafficNote);
    }
    detailSegments.push(
      'Lakukan pencegahan saat pencairan/kunjungan awal untuk menekan faktor pemicu dominan.'
    );

    actionPlan.push({
      id: 'act-par-root-traffic',
      category: 'Akar Masalah & Traffic PAR',
      priority: parRootCause.dominant && parRootCause.dominant.sharePct >= 30 ? 'TINGGI' : 'SEDANG',
      title: reasonTitle,
      detail: detailSegments.join(' '),
    });
  }

  // 4. Monitoring & ADM Clearance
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
      category: 'Monitoring & ADM',
      priority: monPending >= 5 || admPending >= 5 ? 'TINGGI' : 'SEDANG',
      title: 'Tuntaskan Sisa Monitoring & Kekurangan Administrasi',
      detail: `Selesaikan ${parts.join(
        ' serta '
      )} melalui menu Administrasi & Monitoring agar tidak menjadi temuan akhir bulan.`,
    });
  } else if (monTotal > 0 || admTotal > 0) {
    actionPlan.push({
      id: 'act-adm-clear',
      category: 'Monitoring & ADM',
      priority: 'FOKUS',
      title: 'Kepatuhan Monitoring & Administrasi 100% Tuntas',
      detail: `Seluruh ${formatNumberID(
        monTotal
      )} jadwal monitoring dan ${formatNumberID(
        admTotal
      )} catatan ADM pada cakupan ini telah terselesaikan. Pertahankan ketertiban berkas pada pencairan berikutnya.`,
    });
  }

  // 5. Branch Supervision Callout (Branch Mode Only)
  if (isBranchScope && prioritySupervision.length > 0) {
    const names = prioritySupervision
      .map(
        (s) =>
          `${s.nama} (${s.supervisionReasons.slice(0, 2).join(', ')})`
      )
      .join(' dan ');
    actionPlan.push({
      id: 'act-branch-supervision',
      category: 'Supervisi Cabang',
      priority: 'TINGGI',
      title: 'Lakukan Pendampingan Khusus Staf Prioritas',
      detail: `Laksanakan supervisi lapangan serta evaluasi mingguan terhadap ${names}.${
        topPointStaff
          ? ` Berikan apresiasi kepada ${topPointStaff.nama} (${formatNumberID(
              Math.round(topPointStaff.totalPoin)
            )} poin) sebagai acuan praktik terbaik tim.`
          : ''
      }`,
    });
  }

  // Guarantee clean 3-6 action items (prioritizing high-signal items without dropping Root Cause/Traffic)
  const finalActionPlan = actionPlan.slice(0, 6);

  // Build WhatsApp Briefing Copy Text
  const scopeTitle = isBranchScope
    ? `CABANG (${branchDisplayName})`
    : `STAF: ${selectedStaff.toUpperCase()}`;

  const waLines: string[] = [
    `*BRIEFING ANALISA OPERASIONAL — mY Branch.*`,
    `Cakupan: *${scopeTitle}*`,
    `Status Kesehatan Portofolio: *${healthStatus} (${healthRangeLabel})* — PAR ${formatPctID(parPct)}`,
    ``,
    `*1. Ringkasan Kinerja*`,
    `• Total OS: ${formatRupiah(totalOs)}`,
    `• OS Bermasalah (PAR): ${formatRupiah(totalParAmount)} (${formatPctID(parPct)})`,
    `• OS Perubahan: ${formatSignedRupiahID(osPerubahan)} | PAR Selesai: ${formatNumberID(parSelesai)}`,
    `• Net Anggota: ${formatSignedNumberID(netAnggota)} | Total Poin: ${formatNumberID(Math.round(totalPoin))}`,
    ``,
    `*2. Evaluasi Rencana vs Realisasi*`,
    `• Net Anggota: Aktual ${formatSignedNumberID(netAnggota)} vs Rencana ${formatSignedNumberID(plannedNetAnggota)} (${netStatusLabel})`,
    `• Perubahan PAR: Aktual ${formatSignedRupiahID(osPerubahan)} vs Est. Net PAR ${formatSignedRupiahID(plannedNetParOs)} (${parStatusLabel})`,
    `• Monitoring: Selesai ${formatNumberID(monCompleted)}/${formatNumberID(monTotal)} vs Rencana ${formatNumberID(plannedMonitoring)} (${monStatusLabel})`,
  ];

  if (isBranchScope) {
    waLines.push(
      `• Kepatuhan Input Lain-Lain: ${formatNumberID(submittedStaffNames.length)}/${formatNumberID(activeExcelStaffList.length)} staf sudah mengisi`
    );
  } else if (singleStaffPlan?.rencanaTarget) {
    waLines.push(`• Catatan Strategi Staf: "${singleStaffPlan.rencanaTarget}"`);
  }

  if (hasCtapData) {
    waLines.push(
      ``,
      `*3. Pola Risiko & Fokus Penagihan*`,
      `• Kondisi Dominan: ${
        dominantCondition
          ? `${dominantCondition.label} (${formatNumberID(dominantCondition.client)} klien · ${formatRupiah(dominantCondition.os)})`
          : '-'
      }`,
      `• Target Quick Win: ${formatNumberID(quickWinClient)} klien (${formatRupiah(quickWinOs)})`,
      `• Risiko Berat: ${formatNumberID(risikoBeratClient)} klien (${formatRupiah(risikoBeratOs)})`,
      `• Hari Paling Rawan: ${
        peakWeekday
          ? `${peakWeekday.label} (${formatNumberID(peakWeekday.client)} klien · ${formatRupiah(peakWeekday.os)})`
          : '-'
      }`,
      `• Kategori / Produk Paling Berisiko: ${peakCategory?.label || '-'} / ${peakProduct?.label || '-'}`
    );
  }

  if (weeklyParTraffic.hasDatedRows) {
    waLines.push(
      ``,
      `*Traffic PAR Mingguan (${weeklyParTraffic.activeMonthLabel}):*`,
      `• ${weeklyParTraffic.summaryText}`
    );
    weeklyParTraffic.weeks
      .filter((w) => w.totalCases > 0)
      .forEach((w) => {
        waLines.push(
          `• ${w.fullLabel}: Naik ${formatNumberID(w.naikCases)} kss (${formatRupiah(
            w.naikOs
          )}) | Turun ${formatNumberID(w.turunCases)} kss (${formatRupiah(
            w.turunOs
          )}) | OS Berkurang ${formatNumberID(w.osBerkurangCases)} kss (${formatRupiah(
            w.osBerkurangOs
          )})`
        );
      });
  }

  if (parRootCause.hasData) {
    waLines.push(``, `*Top 3 Penyebab / Alasan PAR:*`);
    parRootCause.top3.forEach((item, idx) => {
      waLines.push(
        `${idx + 1}. ${item.label}: ${formatNumberID(item.cases)} kasus (${item.sharePct
          .toFixed(1)
          .replace('.', ',')}%) · OS ${formatRupiah(item.totalOs)}`
      );
    });
    waLines.push(`• Kesimpulan: ${parRootCause.conclusionText}`);
  }

  if (isBranchScope && (topPointStaff || prioritySupervision.length > 0)) {
    waLines.push(``, `*4. Radar Evaluasi Staf*`);
    if (topPointStaff) {
      waLines.push(
        `• Apresiasi Poin Tertinggi: ${topPointStaff.nama} (${formatNumberID(Math.round(topPointStaff.totalPoin))} poin)`
      );
    }
    if (bestOsReductionStaff) {
      waLines.push(
        `• Penurunan OS Terbaik: ${bestOsReductionStaff.nama} (${formatSignedRupiahID(bestOsReductionStaff.osPerubahan)})`
      );
    }
    if (prioritySupervision.length > 0) {
      waLines.push(
        `• Prioritas Pendampingan: ${prioritySupervision
          .map((s) => `${s.nama} (${s.supervisionReasons.slice(0, 2).join(', ')})`)
          .join(' | ')}`
      );
    }
  }

  waLines.push(``, `*Rekomendasi Aksi Konkret:*`);
  finalActionPlan.forEach((item, idx) => {
    waLines.push(`${idx + 1}. *${item.title}* — ${item.detail}`);
  });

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

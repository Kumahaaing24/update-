import { Fragment, useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  Calendar,
  CheckCircle2,
  ClipboardList,
  Minus,
  Plus,
  RotateCcw,
  Save,
  Search,
  Send,
  ShieldCheck,
  Target,
  Trash2,
  Users,
  X,
} from 'lucide-react';
import type {
  EligibleTargetStaffOption,
  ExcelSheetsMap,
  ManagerAssignedTarget,
  ParEstimationEntry,
  ParThresholdsConfig,
  StaffTargetReport,
  TargetWeekSlot,
  UserProfile,
} from '../types/branch';
import { normalizeNikText } from '../utils/authCrypto';
import {
  createGlobalStaffSessionFilter,
  DEFAULT_PAR_THRESHOLDS,
  formatThresholdPctValue,
  sanitizeParThresholds,
} from '../utils/excelParser';
import {
  formatCtrLabel,
  formatNumberID,
  formatRupiah,
} from '../utils/formatters';
import {
  doesTargetMatchDatePreset,
  formatIndonesianFullDate,
  formatMonthKey,
  formatWeekSlotLabel,
  getEffectiveTargetDateDisplay,
  getEffectiveWeekRangeLabel,
  getEffectiveWeekSlot,
  getMonFriRangeForIsoDate,
  getMonFriRangeForReference,
  getWorkweeksForMonth,
  isValidIsoDateString,
  parseIsoDateToLocalDate,
  parseValidWeekSlot,
  TARGET_WEEK_SLOTS,
  type TargetDatePresetValue,
  type TargetWeekFilterValue,
} from '../utils/targetWeekCalendar';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { TableFullscreenWrapper } from './TableFullscreenWrapper';
import { TwoLineDateCell } from './TwoLineDateCell';

interface LainLainViewProps {
  profile: UserProfile;
  isManagerOrAdmin: boolean;
  readOnly?: boolean;
  cloudUserUid: string | null;
  branchNotes: string[];
  sheets?: ExcelSheetsMap;
  staffTargets: StaffTargetReport[];
  onValidationError?: (message: string) => void;
  onSubmitTarget: (input: {
    am: string;
    ak: string;
    monitoring: string;
    tpk: string;
    tpkOs: string;
    parNaikAgt: string;
    parNaikOs: string;
    parNaikItems: ParEstimationEntry[];
    parTurunAgt: string;
    parTurunOs: string;
    parTurunItems: ParEstimationEntry[];
    netParAgt: string;
    netParOs: string;
    weekSlot: TargetWeekSlot;
    weekMonthKey: string;
    weekRangeLabel: string;
    targetDate: string;
    targetDateLabel: string;
    rencanaTarget: string;
  }) => Promise<void> | void;
  onDeleteTarget: (
    targetId: string,
    scope?: 'staff' | 'manager'
  ) => Promise<void> | void;
  onClearAllTargets: () => Promise<void> | void;
  onAddNote: (note: string) => void;
  onDeleteNote: (index: number) => void;
  eligibleTargetStaff?: EligibleTargetStaffOption[];
  managerAssignedTargets?: ManagerAssignedTarget[];
  onSaveAssignedTarget?: (input: {
    staffNik: string;
    staffName: string;
    netAnggota: number;
    monitoring: number;
    jumlahTpk: number;
    nominalTpk: number;
    pu: number;
    outstandingPar: number;
  }) => Promise<void> | void;
  onDeleteAssignedTarget?: (targetId: string) => Promise<void> | void;
  canManageParThresholds?: boolean;
  parThresholds?: ParThresholdsConfig;
  onSaveParThresholds?: (
    thresholds: ParThresholdsConfig
  ) => Promise<void> | void;
  onResetParThresholds?: () => Promise<void> | void;
}

type ParEstimationKind = 'NAIK' | 'TURUN';

interface UnifiedParRow extends ParEstimationEntry {
  id: string;
  kind: ParEstimationKind;
}

let unifiedParRowSeq = 1;

const createEmptyUnifiedParRow = (
  kind: ParEstimationKind = 'NAIK'
): UnifiedParRow => ({
  id: `par_${unifiedParRowSeq++}`,
  kind,
  namaAnggota: '',
  center: '',
  outstanding: '',
  keterangan: '',
});

function parseTargetNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const raw = String(val ?? '')
    .replace(/rp/gi, '')
    .replace(/\s+/g, '')
    .trim();
  if (!raw || raw === '-' || raw.toLowerCase() === 'nan') return 0;

  // Handle Indonesian thousand-separated numbers like "15.000.000" or "-15.000.000"
  const dotGroups = raw.match(/^-?\d{1,3}(?:\.\d{3})+$/);
  if (dotGroups) {
    const normalized = dotGroups[0].replace(/\./g, '');
    const parsed = parseFloat(normalized);
    return Number.isFinite(parsed) ? parsed : 0;
  }

  const numMatch = raw.replace(',', '.').match(/-?\d+(?:\.\d+)?/);
  if (!numMatch) return 0;
  const parsed = parseFloat(numMatch[0]);
  return Number.isFinite(parsed) ? parsed : 0;
}

function sanitizeIntegerInput(val: string): string {
  return val.replace(/\D/g, '').slice(0, 9);
}

function sanitizeRupiahInput(val: string): string {
  const digits = val.replace(/\D/g, '').slice(0, 15);
  if (!digits) return '';
  return Number(digits).toLocaleString('id-ID');
}

function sanitizeDecimalPctInput(val: string): string {
  const cleaned = val.replace(/,/g, '.').replace(/[^0-9.]/g, '');
  const parts = cleaned.split('.');
  if (parts.length <= 1) {
    return parts[0].slice(0, 3);
  }
  return `${parts[0].slice(0, 3)}.${parts.slice(1).join('').slice(0, 2)}`;
}

function parseDecimalPctValue(val: string): number {
  const normalized = String(val ?? '')
    .trim()
    .replace(/,/g, '.');
  if (!normalized || normalized === '.') return Number.NaN;
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? Math.round(parsed * 100) / 100 : Number.NaN;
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

function formatSignedCount(val: number): string {
  const safe = Number.isFinite(val) ? Math.round(val) : 0;
  if (safe > 0) return `+${formatNumberID(safe)}`;
  if (safe < 0) return `-${formatNumberID(Math.abs(safe))}`;
  return '0';
}

function formatSignedRupiah(val: number): string {
  const safe = Number.isFinite(val) ? Math.round(val) : 0;
  if (safe > 0) return `+${formatRupiah(safe)}`;
  if (safe < 0) return `-${formatRupiah(Math.abs(safe))}`;
  return 'Rp 0';
}

function getParColorClass(val: number, isDarkSurface = false): string {
  const safe = Number.isFinite(val) ? Math.round(val) : 0;
  if (safe > 0) return isDarkSurface ? 'text-rose-300' : 'text-rose-600';
  if (safe < 0) return isDarkSurface ? 'text-emerald-300' : 'text-emerald-700';
  return isDarkSurface ? 'text-white' : 'text-slate-900';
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

function getParSideSummary(
  items: ParEstimationEntry[] | undefined,
  fallbackAgt: unknown,
  fallbackOs: unknown
): { entries: ParEstimationEntry[]; totalAgt: number; totalOs: number } {
  const validEntries = Array.isArray(items)
    ? items.filter((e) => hasParEntryContent(e))
    : [];

  if (validEntries.length > 0) {
    let totalAgt = 0;
    let totalOs = 0;
    validEntries.forEach((e) => {
      const osVal = Math.abs(parseTargetNumber(e.outstanding));
      totalOs += osVal;
      totalAgt += countMembersInEntry(e);
    });
    return { entries: validEntries, totalAgt, totalOs };
  }

  const agt = Math.abs(parseTargetNumber(fallbackAgt));
  const os = Math.abs(parseTargetNumber(fallbackOs));
  return {
    entries: [],
    totalAgt: Number.isFinite(agt) ? agt : 0,
    totalOs: Number.isFinite(os) ? os : 0,
  };
}

function computeSignedParMetrics(
  naikSummary: { totalAgt: number; totalOs: number },
  turunSummary: { totalAgt: number; totalOs: number }
): {
  naikAgt: number;
  naikOs: number;
  turunAgt: number;
  turunOs: number;
  netParAgt: number;
  netParOs: number;
} {
  const naikAgt = Math.abs(naikSummary.totalAgt);
  const naikOs = Math.abs(naikSummary.totalOs);
  const turunAgt = -Math.abs(turunSummary.totalAgt);
  const turunOs = -Math.abs(turunSummary.totalOs);
  return {
    naikAgt,
    naikOs,
    turunAgt,
    turunOs,
    netParAgt: naikAgt + turunAgt,
    netParOs: naikOs + turunOs,
  };
}

interface TargetTotalsSummary {
  am: number;
  ak: number;
  net: number;
  monitoring: number;
  tpk: number;
  tpkOs: number;
  parNaikAgt: number;
  parNaikOs: number;
  parTurunAgt: number;
  parTurunOs: number;
  netParAgt: number;
  netParOs: number;
}

function computeTargetTotals(items: StaffTargetReport[]): TargetTotalsSummary {
  return items.reduce<TargetTotalsSummary>(
    (acc, item) => {
      const amVal = parseTargetNumber(item.am);
      const akVal = parseTargetNumber(item.ak);
      const monVal = parseTargetNumber(item.monitoring);
      const tpkVal = parseTargetNumber(item.tpk);
      const tpkOsVal = parseTargetNumber(item.tpkOs);
      const naikSummary = getParSideSummary(
        item.parNaikItems,
        item.parNaikAgt,
        item.parNaikOs
      );
      const turunSummary = getParSideSummary(
        item.parTurunItems,
        item.parTurunAgt,
        item.parTurunOs
      );
      const parSigned = computeSignedParMetrics(naikSummary, turunSummary);
      return {
        am: acc.am + amVal,
        ak: acc.ak + akVal,
        net: acc.net + (amVal - akVal),
        monitoring: acc.monitoring + monVal,
        tpk: acc.tpk + tpkVal,
        tpkOs: acc.tpkOs + tpkOsVal,
        parNaikAgt: acc.parNaikAgt + parSigned.naikAgt,
        parNaikOs: acc.parNaikOs + parSigned.naikOs,
        parTurunAgt: acc.parTurunAgt + parSigned.turunAgt,
        parTurunOs: acc.parTurunOs + parSigned.turunOs,
        netParAgt: acc.netParAgt + parSigned.netParAgt,
        netParOs: acc.netParOs + parSigned.netParOs,
      };
    },
    {
      am: 0,
      ak: 0,
      net: 0,
      monitoring: 0,
      tpk: 0,
      tpkOs: 0,
      parNaikAgt: 0,
      parNaikOs: 0,
      parTurunAgt: 0,
      parTurunOs: 0,
      netParAgt: 0,
      netParOs: 0,
    }
  );
}

export function LainLainView({
  profile,
  isManagerOrAdmin,
  readOnly = false,
  cloudUserUid,
  staffTargets,
  onValidationError,
  onSubmitTarget,
  onDeleteTarget,
  onClearAllTargets,
  eligibleTargetStaff = [],
  managerAssignedTargets = [],
  onSaveAssignedTarget,
  onDeleteAssignedTarget,
  canManageParThresholds,
  parThresholds,
  onSaveParThresholds,
  onResetParThresholds,
}: LainLainViewProps) {
  const { getCustomHeader } = useTableCustomization();
  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const effectiveReadOnly = readOnly || sessionFilter.isReadOnlyGuest;
  const effectiveIsManager =
    isManagerOrAdmin &&
    sessionFilter.canEditBranchConfig &&
    !effectiveReadOnly;
  const effectiveCanManageParThresholds =
    Boolean(
      canManageParThresholds ??
        (sessionFilter.roleScope === 'MANAJER' ||
          sessionFilter.roleScope === 'ASMEN')
    ) && !effectiveReadOnly;

  const [targetPageTab, setTargetPageTab] = useState<'input' | 'laporan'>(() =>
    effectiveIsManager || effectiveReadOnly ? 'laporan' : 'input'
  );

  useEffect(() => {
    setTargetPageTab(
      effectiveIsManager || effectiveReadOnly ? 'laporan' : 'input'
    );
  }, [effectiveIsManager, effectiveReadOnly]);

  // Standar Ambang Batas Kesehatan PAR (khusus MANAJER & ASMEN)
  const resolvedParThresholds = useMemo(
    () => sanitizeParThresholds(parThresholds),
    [parThresholds]
  );
  const [sehatMaxInput, setSehatMaxInput] = useState<string>(
    String(resolvedParThresholds.sehatMax)
  );
  const [waspadaMaxInput, setWaspadaMaxInput] = useState<string>(
    String(resolvedParThresholds.waspadaMax)
  );
  const [thresholdError, setThresholdError] = useState<string | null>(null);
  const [savingThresholds, setSavingThresholds] = useState(false);

  useEffect(() => {
    setSehatMaxInput(String(resolvedParThresholds.sehatMax));
    setWaspadaMaxInput(String(resolvedParThresholds.waspadaMax));
    setThresholdError(null);
  }, [resolvedParThresholds.sehatMax, resolvedParThresholds.waspadaMax]);

  const parsedSehatInput = parseDecimalPctValue(sehatMaxInput);
  const parsedWaspadaInput = parseDecimalPctValue(waspadaMaxInput);
  const isDraftThresholdValid =
    Number.isFinite(parsedSehatInput) &&
    Number.isFinite(parsedWaspadaInput) &&
    parsedSehatInput > 0 &&
    parsedSehatInput < 100 &&
    parsedWaspadaInput > parsedSehatInput &&
    parsedWaspadaInput <= 100;

  const previewThresholds: ParThresholdsConfig = isDraftThresholdValid
    ? { sehatMax: parsedSehatInput, waspadaMax: parsedWaspadaInput }
    : resolvedParThresholds;
  const previewSehatText = formatThresholdPctValue(previewThresholds.sehatMax);
  const previewWaspadaText = formatThresholdPctValue(
    previewThresholds.waspadaMax
  );

  const handleSaveThresholds = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!effectiveCanManageParThresholds || !onSaveParThresholds) return;

    const sehatVal = parseDecimalPctValue(sehatMaxInput);
    const waspadaVal = parseDecimalPctValue(waspadaMaxInput);

    if (!Number.isFinite(sehatVal) || sehatVal <= 0 || sehatVal >= 100) {
      const msg =
        'Batas Maksimal SEHAT (%) harus berupa angka lebih dari 0 dan kurang dari 100.';
      setThresholdError(msg);
      onValidationError?.(msg);
      return;
    }
    if (!Number.isFinite(waspadaVal) || waspadaVal <= 0 || waspadaVal > 100) {
      const msg =
        'Batas Maksimal WASPADA (%) harus berupa angka antara 0 dan 100.';
      setThresholdError(msg);
      onValidationError?.(msg);
      return;
    }
    if (waspadaVal <= sehatVal) {
      const msg =
        'Batas Maksimal WASPADA (%) harus lebih besar dari Batas Maksimal SEHAT (%).';
      setThresholdError(msg);
      onValidationError?.(msg);
      return;
    }

    setThresholdError(null);
    setSavingThresholds(true);
    try {
      await onSaveParThresholds({
        sehatMax: sehatVal,
        waspadaMax: waspadaVal,
      });
    } finally {
      setSavingThresholds(false);
    }
  };

  const handleResetThresholds = async () => {
    if (!effectiveCanManageParThresholds || !onResetParThresholds) return;
    setThresholdError(null);
    setSehatMaxInput(String(DEFAULT_PAR_THRESHOLDS.sehatMax));
    setWaspadaMaxInput(String(DEFAULT_PAR_THRESHOLDS.waspadaMax));
    setSavingThresholds(true);
    try {
      await onResetParThresholds();
    } finally {
      setSavingThresholds(false);
    }
  };

  // Form inputs: Penetapan Target Staf (MANAJER & ASMEN)
  const [selectedAssignNik, setSelectedAssignNik] = useState('');
  const [assignNetAnggota, setAssignNetAnggota] = useState('0');
  const [assignMonitoring, setAssignMonitoring] = useState('0');
  const [assignJumlahTpk, setAssignJumlahTpk] = useState('0');
  const [assignNominalTpk, setAssignNominalTpk] = useState('0');
  const [assignPu, setAssignPu] = useState('0');
  const [assignOutstandingPar, setAssignOutstandingPar] = useState('0');
  const [assignErrors, setAssignErrors] = useState<Record<string, boolean>>({});
  const [assignErrorMsg, setAssignErrorMsg] = useState<string | null>(null);
  const [assignSaving, setAssignSaving] = useState(false);
  const [confirmDeleteAssignedId, setConfirmDeleteAssignedId] = useState<
    string | null
  >(null);

  // Kalender Hari Kerja Senin–Jumat (untuk referensi filter tabel laporan)
  const weeklyCalendarMeta = useMemo(() => {
    const now = new Date();
    const workweeks = getWorkweeksForMonth(now.getFullYear(), now.getMonth(), now);
    const thisWeekRange = getMonFriRangeForReference(now, 0);
    const lastWeekRange = getMonFriRangeForReference(now, -1);
    const monthTitle = now.toLocaleDateString('id-ID', {
      month: 'long',
      year: 'numeric',
    });
    return {
      workweeks,
      thisWeekRange,
      lastWeekRange,
      monthTitle,
    };
  }, []);

  // Pilihan manual Pos Minggu (Minggu ke-1 s.d. ke-5) & Tanggal pada Form Input Target Staf
  const [selectedInputWeekSlot, setSelectedInputWeekSlot] = useState<
    TargetWeekSlot | ''
  >('');
  const [selectedInputDate, setSelectedInputDate] = useState<string>('');
  const selectedInputDateFormatted = useMemo(
    () => formatIndonesianFullDate(selectedInputDate),
    [selectedInputDate]
  );

  // Form inputs: AM, AK, Monitoring, Jumlah TPK, Nominal TPK (Rp), Keterangan / Rencana
  const [amInput, setAmInput] = useState('');
  const [akInput, setAkInput] = useState('');
  const [monitoringInput, setMonitoringInput] = useState('');
  const [tpkInput, setTpkInput] = useState('');
  const [tpkOsInput, setTpkOsInput] = useState('');
  const [rencanaInput, setRencanaInput] = useState('');

  // Form inputs: Estimasi Naik / Turun PAR (terpadu, multi-anggota)
  const [parRows, setParRows] = useState<UnifiedParRow[]>(() => [
    createEmptyUnifiedParRow('NAIK'),
  ]);

  const [fieldErrors, setFieldErrors] = useState<Record<string, boolean>>({});
  const [missingFieldLabels, setMissingFieldLabels] = useState<string[]>([]);
  const [submitting, setSubmitting] = useState(false);
  const [managerSearch, setManagerSearch] = useState('');
  const [selectedWeekFilter, setSelectedWeekFilter] =
    useState<TargetWeekFilterValue>('ALL');
  const [datePresetFilter, setDatePresetFilter] =
    useState<TargetDatePresetValue>('ALL');
  const [customFilterDate, setCustomFilterDate] = useState<string>('');
  const [expandedTargetIds, setExpandedTargetIds] = useState<
    Record<string, boolean>
  >({});
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [confirmClearAll, setConfirmClearAll] = useState(false);

  const customFilterRange = useMemo(
    () => getMonFriRangeForIsoDate(customFilterDate),
    [customFilterDate]
  );

  const clearFieldError = (key: string) => {
    setFieldErrors((prev) => {
      if (!prev[key]) return prev;
      const next = { ...prev };
      delete next[key];
      return next;
    });
  };

  const clearAssignError = (key: string) => {
    setAssignErrorMsg(null);
    setAssignErrors((prev) => {
      if (!prev[key]) return prev;
      const next = { ...prev };
      delete next[key];
      return next;
    });
  };

  const myAssignedTarget = useMemo(() => {
    const myNormNik = normalizeNikText(profile.nik);
    return (
      managerAssignedTargets.find((item) => {
        if (
          myNormNik &&
          myNormNik !== '-' &&
          normalizeNikText(item.staffNik) === myNormNik
        ) {
          return true;
        }
        return (
          sessionFilter.isStaffRestricted &&
          sessionFilter.matches(item.staffName)
        );
      }) || null
    );
  }, [managerAssignedTargets, profile.nik, sessionFilter]);

  const sortedAssignedTargets = useMemo(() => {
    return [...managerAssignedTargets].sort((a, b) =>
      a.staffName.localeCompare(b.staffName, 'id')
    );
  }, [managerAssignedTargets]);

  const assignerBadgeRole = useMemo(() => {
    const pos = String(profile.position || '').trim();
    if (pos && pos !== '-') return pos.toUpperCase();
    return 'MANAJER';
  }, [profile.position]);

  const handleSelectAssignStaff = (nikValue: string) => {
    setSelectedAssignNik(nikValue);
    setAssignErrors({});
    setAssignErrorMsg(null);
    if (!nikValue) {
      setAssignNetAnggota('0');
      setAssignMonitoring('0');
      setAssignJumlahTpk('0');
      setAssignNominalTpk('0');
      setAssignPu('0');
      setAssignOutstandingPar('0');
      return;
    }
    const existing = managerAssignedTargets.find(
      (item) => normalizeNikText(item.staffNik) === normalizeNikText(nikValue)
    );
    if (existing) {
      setAssignNetAnggota(String(Math.max(0, Math.round(existing.netAnggota || 0))));
      setAssignMonitoring(String(Math.max(0, Math.round(existing.monitoring || 0))));
      setAssignJumlahTpk(String(Math.max(0, Math.round(existing.jumlahTpk || 0))));
      setAssignNominalTpk(
        Math.max(0, Math.round(existing.nominalTpk || 0)).toLocaleString('id-ID')
      );
      setAssignPu(String(Math.max(0, Math.round(existing.pu || 0))));
      setAssignOutstandingPar(
        Math.abs(Math.round(existing.outstandingPar || 0)).toLocaleString(
          'id-ID'
        )
      );
    } else {
      setAssignNetAnggota('0');
      setAssignMonitoring('0');
      setAssignJumlahTpk('0');
      setAssignNominalTpk('0');
      setAssignPu('0');
      setAssignOutstandingPar('0');
    }
  };

  const handleAssignSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!onSaveAssignedTarget) return;

    const chosenStaff = eligibleTargetStaff.find(
      (st) => normalizeNikText(st.nik) === normalizeNikText(selectedAssignNik)
    );
    const nextErrs: Record<string, boolean> = {};
    const missing: string[] = [];

    if (!chosenStaff) {
      nextErrs.staffNik = true;
      missing.push('Pilihan Staf');
    }
    if (!assignNetAnggota.trim()) {
      nextErrs.netAnggota = true;
      missing.push('Net Anggota');
    }
    if (!assignMonitoring.trim()) {
      nextErrs.monitoring = true;
      missing.push('Monitoring');
    }
    if (!assignJumlahTpk.trim()) {
      nextErrs.jumlahTpk = true;
      missing.push('Jumlah TPK');
    }
    if (!assignNominalTpk.trim()) {
      nextErrs.nominalTpk = true;
      missing.push('Nominal TPK (Rp)');
    }
    if (!assignPu.trim()) {
      nextErrs.pu = true;
      missing.push('PU');
    }
    if (!assignOutstandingPar.trim()) {
      nextErrs.outstandingPar = true;
      missing.push('Outstanding PAR');
    }

    if (missing.length > 0 || !chosenStaff) {
      setAssignErrors(nextErrs);
      const msg = `Lengkapi kolom wajib berikut: ${missing.join(', ')}`;
      setAssignErrorMsg(msg);
      onValidationError?.(msg);
      return;
    }

    setAssignErrors({});
    setAssignErrorMsg(null);
    setAssignSaving(true);
    try {
      const absOutPar = Math.abs(
        Math.round(parseTargetNumber(assignOutstandingPar))
      );
      await onSaveAssignedTarget({
        staffNik: chosenStaff.nik,
        staffName: chosenStaff.name,
        netAnggota: Math.max(0, Math.round(parseTargetNumber(assignNetAnggota))),
        monitoring: Math.max(0, Math.round(parseTargetNumber(assignMonitoring))),
        jumlahTpk: Math.max(0, Math.round(parseTargetNumber(assignJumlahTpk))),
        nominalTpk: Math.max(0, Math.round(parseTargetNumber(assignNominalTpk))),
        pu: Math.max(0, Math.round(parseTargetNumber(assignPu))),
        outstandingPar: absOutPar === 0 ? 0 : -absOutPar,
      });
    } finally {
      setAssignSaving(false);
    }
  };

  const liveAm = parseTargetNumber(amInput);
  const liveAk = parseTargetNumber(akInput);
  const liveNet = liveAm - liveAk;

  const parNaikRows = useMemo(
    () => parRows.filter((row) => row.kind === 'NAIK'),
    [parRows]
  );
  const parTurunRows = useMemo(
    () => parRows.filter((row) => row.kind === 'TURUN'),
    [parRows]
  );

  const liveParNaikSummary = useMemo(
    () => getParSideSummary(parNaikRows, 0, 0),
    [parNaikRows]
  );
  const liveParTurunSummary = useMemo(
    () => getParSideSummary(parTurunRows, 0, 0),
    [parTurunRows]
  );
  const liveParSigned = useMemo(
    () => computeSignedParMetrics(liveParNaikSummary, liveParTurunSummary),
    [liveParNaikSummary, liveParTurunSummary]
  );
  const liveNetParAgt = liveParSigned.netParAgt;
  const liveNetParOs = liveParSigned.netParOs;

  // Staf: melihat laporan target miliknya sendiri per pos minggu (Minggu ke-1 s.d. ke-5)
  const myTargets = useMemo(() => {
    const myNormNik = normalizeNikText(profile.nik);
    const activeName = (profile.name || '').trim().toUpperCase();
    const seen = new Set<string>();
    return staffTargets
      .filter((item) => {
        const sameByNik =
          Boolean(myNormNik && myNormNik !== '-') &&
          normalizeNikText(item.staffNik) === myNormNik;
        const sameStaffName = sessionFilter.isStaffRestricted
          ? sessionFilter.matches(item.staffName)
          : item.staffName.trim().toUpperCase() === activeName;
        const isOwn = sameByNik || sameStaffName;
        if (profile.isLocalPreview) {
          return isOwn;
        }
        if (cloudUserUid && !effectiveIsManager) {
          return (
            isOwn &&
            (item.createdByUid === cloudUserUid ||
              item.createdByUid === 'local' ||
              sameByNik)
          );
        }
        return isOwn;
      })
      .filter((item) => {
        const baseKey =
          normalizeNikText(item.staffNik) ||
          item.staffName.trim().toUpperCase();
        const weekSlot = getEffectiveWeekSlot(item);
        const key = `${baseKey}__W${weekSlot}`;
        if (seen.has(key)) return false;
        seen.add(key);
        return true;
      })
      .filter((item) => !item.hiddenFromStaff)
      .sort((a, b) => {
        const weekDiff = getEffectiveWeekSlot(a) - getEffectiveWeekSlot(b);
        if (weekDiff !== 0) return weekDiff;
        return (b.createdAtMs || 0) - (a.createdAtMs || 0);
      });
  }, [
    staffTargets,
    cloudUserUid,
    profile.name,
    profile.nik,
    profile.isLocalPreview,
    effectiveIsManager,
    sessionFilter,
  ]);

  const mySubmittedWeekSlots = useMemo(() => {
    const set = new Set<TargetWeekSlot>();
    myTargets.forEach((item) => set.add(getEffectiveWeekSlot(item)));
    return set;
  }, [myTargets]);

  // Seluruh data SENT cabang dari Minggu ke-1 s.d. Minggu ke-5 (1 data terbaru per staf per pos minggu)
  const allWeeklySentTargets = useMemo(() => {
    const seen = new Set<string>();
    const deduped = staffTargets
      .filter((item) => item.status === 'SENT')
      .filter((item) => {
        const staffKey = (item.staffName || '').trim().toUpperCase();
        const weekSlot = getEffectiveWeekSlot(item);
        if (!staffKey) return true;
        const compositeKey = `${staffKey}__W${weekSlot}`;
        if (seen.has(compositeKey)) return false;
        seen.add(compositeKey);
        return true;
      });

    return deduped.sort((a, b) => {
      const weekDiff = getEffectiveWeekSlot(a) - getEffectiveWeekSlot(b);
      if (weekDiff !== 0) return weekDiff;
      return (b.createdAtMs || 0) - (a.createdAtMs || 0);
    });
  }, [staffTargets]);

  const weekSlotCounts = useMemo(() => {
    const counts: Record<TargetWeekSlot, number> = {
      1: 0,
      2: 0,
      3: 0,
      4: 0,
      5: 0,
    };
    allWeeklySentTargets.forEach((item) => {
      const slot = getEffectiveWeekSlot(item);
      counts[slot] = (counts[slot] || 0) + 1;
    });
    return counts;
  }, [allWeeklySentTargets]);

  const uniqueOverallStaffCount = useMemo(() => {
    const names = new Set<string>();
    allWeeklySentTargets.forEach((item) => {
      const key = (item.staffName || '').trim().toUpperCase();
      if (key) names.add(key);
    });
    return names.size;
  }, [allWeeklySentTargets]);

  const laporanBadgeCount =
    effectiveIsManager || effectiveReadOnly
      ? allWeeklySentTargets.length
      : myTargets.length;

  // Manajer: tabel laporan yang difilter sesuai pos minggu (Minggu ke-1 s.d. ke-5), rentang Senin–Jumat, & pencarian
  const managerSentTargets = useMemo(() => {
    const q = managerSearch.trim().toLowerCase();

    return allWeeklySentTargets.filter((item) => {
      const itemSlot = getEffectiveWeekSlot(item);
      if (selectedWeekFilter !== 'ALL' && itemSlot !== selectedWeekFilter) {
        return false;
      }
      if (
        datePresetFilter !== 'ALL' &&
        !doesTargetMatchDatePreset(item, datePresetFilter, customFilterDate)
      ) {
        return false;
      }
      if (!q) return true;

      const weekLabel = formatWeekSlotLabel(itemSlot).toLowerCase();
      const weekRange = getEffectiveWeekRangeLabel(item).toLowerCase();
      const dateDisplay = getEffectiveTargetDateDisplay(item).toLowerCase();
      const rawDate = (item.targetDate || '').toLowerCase();
      const inNaikItems = (item.parNaikItems || []).some(
        (e) =>
          (e.namaAnggota || '').toLowerCase().includes(q) ||
          (e.center || '').toLowerCase().includes(q) ||
          formatCtrLabel(e.center).toLowerCase().includes(q) ||
          (e.keterangan || '').toLowerCase().includes(q)
      );
      const inTurunItems = (item.parTurunItems || []).some(
        (e) =>
          (e.namaAnggota || '').toLowerCase().includes(q) ||
          (e.center || '').toLowerCase().includes(q) ||
          formatCtrLabel(e.center).toLowerCase().includes(q) ||
          (e.keterangan || '').toLowerCase().includes(q)
      );
      return (
        item.staffName.toLowerCase().includes(q) ||
        item.staffNik.toLowerCase().includes(q) ||
        item.rencanaTarget.toLowerCase().includes(q) ||
        item.am.toLowerCase().includes(q) ||
        item.ak.toLowerCase().includes(q) ||
        item.monitoring.toLowerCase().includes(q) ||
        (item.tpk || '').toLowerCase().includes(q) ||
        (item.tpkOs || '').toLowerCase().includes(q) ||
        (item.parNaikAgt || '').toLowerCase().includes(q) ||
        (item.parNaikOs || '').toLowerCase().includes(q) ||
        (item.parTurunAgt || '').toLowerCase().includes(q) ||
        (item.parTurunOs || '').toLowerCase().includes(q) ||
        weekLabel.includes(q) ||
        weekRange.includes(q) ||
        dateDisplay.includes(q) ||
        rawDate.includes(q) ||
        inNaikItems ||
        inTurunItems
      );
    });
  }, [
    allWeeklySentTargets,
    selectedWeekFilter,
    datePresetFilter,
    customFilterDate,
    managerSearch,
  ]);

  // Total baris TOTAL pada tabel (hanya mengikuti filter pos minggu & pencarian yang sedang aktif)
  const managerTotals = useMemo(
    () => computeTargetTotals(managerSentTargets),
    [managerSentTargets]
  );

  // Total kartu "Jumlah & Total Hasil Keseluruhan Cabang" (selalu akumulasi penuh Minggu ke-1 s.d. Minggu ke-5)
  const branchOverallTotals = useMemo(
    () => computeTargetTotals(allWeeklySentTargets),
    [allWeeklySentTargets]
  );

  const activeFilterSummaryLabel = useMemo(() => {
    if (datePresetFilter === 'THIS_WEEK') {
      return `Minggu Ini (Senin–Jumat) · ${weeklyCalendarMeta.thisWeekRange.rangeLabel}`;
    }
    if (datePresetFilter === 'LAST_WEEK') {
      return `Minggu Lalu (Senin–Jumat) · ${weeklyCalendarMeta.lastWeekRange.rangeLabel}`;
    }
    if (datePresetFilter === 'CUSTOM_DATE' && customFilterRange) {
      const pickedLabel = formatIndonesianFullDate(customFilterDate);
      return `Rentang Hari Kerja Senin–Jumat · ${customFilterRange.rangeLabel}${
        pickedLabel ? ` (Tanggal dipilih: ${pickedLabel})` : ''
      }`;
    }
    if (selectedWeekFilter !== 'ALL') {
      return `Pos ${formatWeekSlotLabel(selectedWeekFilter)} · Menampilkan data yang masuk ke ${formatWeekSlotLabel(selectedWeekFilter)}`;
    }
    return `Semua Minggu (Minggu ke-1 s.d. ke-5) · Hari Kerja Senin–Jumat (${weeklyCalendarMeta.monthTitle})`;
  }, [
    datePresetFilter,
    customFilterRange,
    customFilterDate,
    selectedWeekFilter,
    weeklyCalendarMeta,
  ]);

  const updateParRowField = (
    rowId: string,
    field: keyof ParEstimationEntry,
    value: string
  ) => {
    clearFieldError(`par_${rowId}_${field}`);
    setParRows((prev) =>
      prev.map((row) =>
        row.id === rowId
          ? {
              ...row,
              [field]:
                field === 'outstanding' ? sanitizeRupiahInput(value) : value,
            }
          : row
      )
    );
  };

  const updateParRowKind = (rowId: string, kind: ParEstimationKind) => {
    setParRows((prev) =>
      prev.map((row) => (row.id === rowId ? { ...row, kind } : row))
    );
  };

  const removeParRow = (rowId: string) => {
    setParRows((prev) => prev.filter((row) => row.id !== rowId));
    setFieldErrors((prev) => {
      const next: Record<string, boolean> = {};
      const prefix = `par_${rowId}_`;
      Object.keys(prev).forEach((k) => {
        if (!k.startsWith(prefix)) next[k] = prev[k];
      });
      return next;
    });
  };

  const handleTargetSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const am = amInput.trim();
    const ak = akInput.trim();
    const monitoring = monitoringInput.trim();
    const tpk = tpkInput.trim();
    const tpkOs = tpkOsInput.trim();
    const rencanaTarget = rencanaInput.trim();
    const chosenWeekSlot = parseValidWeekSlot(selectedInputWeekSlot);
    const chosenDateIso = selectedInputDate.trim();
    const chosenDateValid = isValidIsoDateString(chosenDateIso);

    const nextErrors: Record<string, boolean> = {};
    const missing: string[] = [];

    if (!chosenWeekSlot) {
      nextErrors.weekSlot = true;
      missing.push('Pos Minggu (Minggu ke-1 s.d. ke-5)');
    }
    if (!chosenDateValid) {
      nextErrors.targetDate = true;
      missing.push('Tanggal Pelaporan');
    }
    if (!am) {
      nextErrors.am = true;
      missing.push('Anggota Masuk (AM)');
    }
    if (!ak) {
      nextErrors.ak = true;
      missing.push('Anggota Keluar (AK)');
    }
    if (!monitoring) {
      nextErrors.monitoring = true;
      missing.push('Monitoring');
    }
    if (!tpk) {
      nextErrors.tpk = true;
      missing.push('Jumlah TPK');
    }
    if (!tpkOs) {
      nextErrors.tpkOs = true;
      missing.push('Nominal Outstanding TPK (Rp)');
    }

    parRows.forEach((row, idx) => {
      const kindLabel = row.kind === 'NAIK' ? 'Naik PAR' : 'Turun PAR';
      const suffix = parRows.length > 1 ? ` #${idx + 1}` : '';
      if (!row.namaAnggota.trim()) {
        nextErrors[`par_${row.id}_namaAnggota`] = true;
        missing.push(`${kindLabel} - Nama Anggota${suffix}`);
      }
      if (!row.center.trim()) {
        nextErrors[`par_${row.id}_center`] = true;
        missing.push(`${kindLabel} - Center${suffix}`);
      }
      if (!row.outstanding.trim()) {
        nextErrors[`par_${row.id}_outstanding`] = true;
        missing.push(`${kindLabel} - Outstanding${suffix}`);
      }
      if (!row.keterangan.trim()) {
        nextErrors[`par_${row.id}_keterangan`] = true;
        missing.push(`${kindLabel} - Keterangan${suffix}`);
      }
    });

    if (!rencanaTarget) {
      nextErrors.rencana = true;
      missing.push('Keterangan / Rencana Mencapai Target');
    }

    if (missing.length > 0 || !chosenWeekSlot || !chosenDateValid) {
      setFieldErrors(nextErrors);
      setMissingFieldLabels(missing);
      onValidationError?.(
        `Harap lengkapi kolom berikut: ${missing.join(', ')}`
      );
      return;
    }

    setFieldErrors({});
    setMissingFieldLabels([]);

    const parsedDate = parseIsoDateToLocalDate(chosenDateIso);
    const resolvedMonthKey = parsedDate
      ? formatMonthKey(parsedDate)
      : formatMonthKey(new Date());
    const resolvedWorkweek = parsedDate
      ? getWorkweeksForMonth(
          parsedDate.getFullYear(),
          parsedDate.getMonth(),
          parsedDate
        ).find((w) => w.slot === chosenWeekSlot)
      : weeklyCalendarMeta.workweeks.find((w) => w.slot === chosenWeekSlot);
    const resolvedDateLabel = formatIndonesianFullDate(chosenDateIso);

    const cleanNaikItems: ParEstimationEntry[] = parNaikRows
      .filter((row) => hasParEntryContent(row))
      .map((row) => ({
        namaAnggota: row.namaAnggota.trim(),
        center: row.center.trim(),
        outstanding: String(parseTargetNumber(row.outstanding)),
        keterangan: row.keterangan.trim(),
      }));

    const cleanTurunItems: ParEstimationEntry[] = parTurunRows
      .filter((row) => hasParEntryContent(row))
      .map((row) => ({
        namaAnggota: row.namaAnggota.trim(),
        center: row.center.trim(),
        outstanding: String(parseTargetNumber(row.outstanding)),
        keterangan: row.keterangan.trim(),
      }));

    setSubmitting(true);
    try {
      await onSubmitTarget({
        am,
        ak,
        monitoring,
        tpk,
        tpkOs: String(parseTargetNumber(tpkOs)),
        parNaikAgt: String(liveParSigned.naikAgt),
        parNaikOs: String(liveParSigned.naikOs),
        parNaikItems: cleanNaikItems,
        parTurunAgt: String(liveParSigned.turunAgt),
        parTurunOs: String(liveParSigned.turunOs),
        parTurunItems: cleanTurunItems,
        netParAgt: String(liveNetParAgt),
        netParOs: String(liveNetParOs),
        weekSlot: chosenWeekSlot,
        weekMonthKey: resolvedMonthKey,
        weekRangeLabel:
          resolvedWorkweek?.rangeLabel || formatWeekSlotLabel(chosenWeekSlot),
        targetDate: chosenDateIso,
        targetDateLabel: resolvedDateLabel,
        rencanaTarget,
      });
      setSelectedInputWeekSlot('');
      setSelectedInputDate('');
      setAmInput('');
      setAkInput('');
      setMonitoringInput('');
      setTpkInput('');
      setTpkOsInput('');
      setParRows([createEmptyUnifiedParRow('NAIK')]);
      setRencanaInput('');
      setFieldErrors({});
      setMissingFieldLabels([]);
    } finally {
      setSubmitting(false);
    }
  };

  return (
    <section className="animate-view space-y-6">
      <div className="space-y-3.5">
        <div>
          <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
            Target &amp; Rencana Operasional
          </h1>
          <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
            Penetapan target, input rencana staf &amp; laporan capaian
          </p>
        </div>

        {/* 2 Tab Navigasi (Segmented Control: Penuh di HP, Ringkas di Desktop) */}
        <div
          role="tablist"
          aria-label="Navigasi Halaman Target"
          className="grid grid-cols-2 sm:inline-grid sm:grid-cols-2 gap-1 p-1 rounded-xl bg-slate-100 border border-slate-200 w-full sm:w-auto"
        >
          <button
            type="button"
            role="tab"
            aria-selected={targetPageTab === 'input'}
            onClick={() => setTargetPageTab('input')}
            className={`flex items-center justify-center gap-1.5 px-3 sm:px-4 py-2.5 sm:py-2 rounded-lg text-xs font-bold transition-all cursor-pointer ${
              targetPageTab === 'input'
                ? 'bg-white text-[#0f5c63] shadow-xs border border-slate-200'
                : 'text-slate-600 hover:text-slate-900 border border-transparent'
            }`}
          >
            <Target className="w-3.5 h-3.5 shrink-0" />
            <span className="truncate">Input Target</span>
          </button>

          <button
            type="button"
            role="tab"
            aria-selected={targetPageTab === 'laporan'}
            onClick={() => setTargetPageTab('laporan')}
            className={`flex items-center justify-center gap-1.5 px-3 sm:px-4 py-2.5 sm:py-2 rounded-lg text-xs font-bold transition-all cursor-pointer ${
              targetPageTab === 'laporan'
                ? 'bg-white text-[#0f5c63] shadow-xs border border-slate-200'
                : 'text-slate-600 hover:text-slate-900 border border-transparent'
            }`}
          >
            <ClipboardList className="w-3.5 h-3.5 shrink-0" />
            <span className="truncate">Laporan</span>
            <span
              className={`px-1.5 py-0.5 rounded-md text-[10px] font-mono font-bold tabular-nums shrink-0 ${
                targetPageTab === 'laporan'
                  ? 'bg-teal-50 text-[#0f5c63] border border-teal-200'
                  : 'bg-slate-200/80 text-slate-700'
              }`}
            >
              {laporanBadgeCount}
            </span>
          </button>
        </div>
      </div>

      {/* ================= TAB 1: INPUT TARGET ================= */}
      {/* PENETAPAN TARGET STAF (KHUSUS MANAJER & ASMEN) */}
      {targetPageTab === 'input' && effectiveIsManager && !effectiveReadOnly && (
        <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-4">
          <div className="flex flex-wrap items-start justify-between gap-2 pb-3 border-b border-slate-100">
            <div className="flex items-start gap-2.5">
              <div className="w-9 h-9 rounded-xl bg-teal-50 border border-teal-200 text-teal-800 flex items-center justify-center shrink-0">
                <Target className="w-4 h-4" />
              </div>
              <div>
                <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
                  Penetapan Target Staf
                </h2>
                <p className="text-[11px] text-slate-500">
                  Tetapkan target operasional langsung ke staf terdaftar yang
                  sudah login
                </p>
              </div>
            </div>
            <span className="inline-flex items-center px-2.5 py-1 rounded-lg bg-teal-50 border border-teal-200 text-teal-800 text-[11px] font-bold">
              {profile.name} • {assignerBadgeRole}
            </span>
          </div>

          <form onSubmit={handleAssignSubmit} noValidate className="space-y-4">
            <div>
              <label
                htmlFor="assign-staff-select"
                className="block text-[11px] font-bold text-slate-700 mb-1.5"
              >
                Pilihan Staf <span className="text-rose-600">*</span>
              </label>
              <select
                id="assign-staff-select"
                value={selectedAssignNik}
                onChange={(e) => {
                  clearAssignError('staffNik');
                  handleSelectAssignStaff(e.target.value);
                }}
                className={`w-full text-sm font-semibold px-3 py-2.5 rounded-xl border bg-white outline-none transition-colors ${
                  assignErrors.staffNik
                    ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                    : 'border-slate-200 focus:border-teal-800'
                }`}
              >
                <option value="">
                  -- Pilih Staf Terdaftar yang Sudah Login --
                </option>
                {eligibleTargetStaff.map((st) => (
                  <option key={st.nik} value={st.nik}>
                    {st.name} - {st.nik}
                  </option>
                ))}
              </select>
              {eligibleTargetStaff.length === 0 && (
                <p className="text-[11px] text-slate-500 mt-1.5">
                  Belum ada akun staf lapangan yang berstatus sudah login di
                  menu Daftar Staf &amp; Kode Akses.
                </p>
              )}
            </div>

            <div className="grid grid-cols-2 gap-3 sm:gap-4">
              {/* Baris 1: Net Anggota & Monitoring */}
              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">
                  Net Anggota <span className="text-rose-600">*</span>
                </label>
                <input
                  type="text"
                  inputMode="numeric"
                  value={assignNetAnggota}
                  onChange={(e) => {
                    clearAssignError('netAnggota');
                    setAssignNetAnggota(sanitizeIntegerInput(e.target.value));
                  }}
                  placeholder="0"
                  className={`w-full text-sm font-mono font-bold px-3 py-2 rounded-xl border outline-none transition-colors ${
                    assignErrors.netAnggota
                      ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                      : 'border-slate-200 focus:border-teal-800'
                  }`}
                />
              </div>

              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">
                  Monitoring <span className="text-rose-600">*</span>
                </label>
                <input
                  type="text"
                  inputMode="numeric"
                  value={assignMonitoring}
                  onChange={(e) => {
                    clearAssignError('monitoring');
                    setAssignMonitoring(sanitizeIntegerInput(e.target.value));
                  }}
                  placeholder="0"
                  className={`w-full text-sm font-mono font-bold px-3 py-2 rounded-xl border outline-none transition-colors ${
                    assignErrors.monitoring
                      ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                      : 'border-slate-200 focus:border-teal-800'
                  }`}
                />
              </div>

              {/* Baris 2: Jumlah TPK & Nominal TPK (Rp) */}
              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">
                  Jumlah TPK <span className="text-rose-600">*</span>
                </label>
                <input
                  type="text"
                  inputMode="numeric"
                  value={assignJumlahTpk}
                  onChange={(e) => {
                    clearAssignError('jumlahTpk');
                    setAssignJumlahTpk(sanitizeIntegerInput(e.target.value));
                  }}
                  placeholder="0"
                  className={`w-full text-sm font-mono font-bold px-3 py-2 rounded-xl border outline-none transition-colors ${
                    assignErrors.jumlahTpk
                      ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                      : 'border-slate-200 focus:border-teal-800'
                  }`}
                />
              </div>

              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">
                  Nominal TPK (Rp) <span className="text-rose-600">*</span>
                </label>
                <div className="relative">
                  <span className="absolute left-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400 pointer-events-none">
                    Rp
                  </span>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={assignNominalTpk}
                    onChange={(e) => {
                      clearAssignError('nominalTpk');
                      setAssignNominalTpk(sanitizeRupiahInput(e.target.value));
                    }}
                    placeholder="0"
                    className={`w-full text-sm font-mono font-bold pl-8 pr-3 py-2 rounded-xl border outline-none transition-colors ${
                      assignErrors.nominalTpk
                        ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                        : 'border-slate-200 focus:border-teal-800'
                    }`}
                  />
                </div>
              </div>

              {/* Baris 3: PU & Outstanding PAR */}
              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">
                  PU <span className="text-rose-600">*</span>
                </label>
                <input
                  type="text"
                  inputMode="numeric"
                  value={assignPu}
                  onChange={(e) => {
                    clearAssignError('pu');
                    setAssignPu(sanitizeIntegerInput(e.target.value));
                  }}
                  placeholder="0"
                  className={`w-full text-sm font-mono font-bold px-3 py-2 rounded-xl border outline-none transition-colors ${
                    assignErrors.pu
                      ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                      : 'border-slate-200 focus:border-teal-800'
                  }`}
                />
              </div>

              <div>
                <label className="block text-[11px] font-bold text-slate-700 mb-1">
                  Outstanding PAR <span className="text-rose-600">*</span>
                </label>
                <div className="relative">
                  <span className="absolute left-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400 pointer-events-none">
                    Rp
                  </span>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={assignOutstandingPar}
                    onChange={(e) => {
                      clearAssignError('outstandingPar');
                      setAssignOutstandingPar(
                        sanitizeRupiahInput(e.target.value)
                      );
                    }}
                    placeholder="0"
                    className={`w-full text-sm font-mono font-bold pl-8 pr-3 py-2 rounded-xl border outline-none transition-colors ${
                      assignErrors.outstandingPar
                        ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                        : 'border-slate-200 focus:border-teal-800'
                    }`}
                  />
                </div>
                <p className="text-[10px] text-emerald-700 font-medium mt-1 leading-snug">
                  Otomatis tercatat minus (−) sebagai target penurunan PAR
                  {parseTargetNumber(assignOutstandingPar) > 0
                    ? ` (-${formatRupiah(
                        Math.abs(
                          Math.round(parseTargetNumber(assignOutstandingPar))
                        )
                      )})`
                    : ''}
                </p>
              </div>
            </div>

            {assignErrorMsg && (
              <div
                role="alert"
                className="rounded-xl border border-rose-300 bg-rose-50 px-3.5 py-2.5 text-xs text-rose-800 flex items-center gap-2 font-semibold"
              >
                <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
                <span>{assignErrorMsg}</span>
              </div>
            )}

            <div className="flex justify-end pt-0.5">
              <button
                type="submit"
                disabled={assignSaving}
                className="w-full sm:w-auto inline-flex items-center justify-center gap-2 text-xs sm:text-sm font-bold px-5 py-2.5 rounded-xl bg-teal-800 hover:bg-teal-900 disabled:opacity-60 text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[42px]"
              >
                <Send className="w-4 h-4" />
                <span>
                  {assignSaving
                    ? 'Menyimpan Target...'
                    : 'Simpan & Kirim Target Staf'}
                </span>
              </button>
            </div>
          </form>

          {/* Ringkasan Target Ditetapkan ke Staf */}
          <div className="pt-4 border-t border-slate-100 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <ClipboardList className="w-4 h-4 text-teal-800" />
                <h3 className="text-xs sm:text-sm font-extrabold text-slate-800">
                  Target Ditetapkan ke Staf ({sortedAssignedTargets.length})
                </h3>
              </div>
            </div>

            {sortedAssignedTargets.length === 0 ? (
              <div className="py-5 text-center text-xs text-slate-400 bg-slate-50 rounded-xl border border-slate-200/60">
                Belum ada target yang ditetapkan untuk staf. Pilih staf di atas
                lalu klik <strong>Simpan &amp; Kirim Target Staf</strong>.
              </div>
            ) : (
              <>
                {/* Desktop & Tablet Table */}
                <TableFullscreenWrapper
                  tableId="lainlain_target_staf"
                  defaultSheet="BULANAN"
                  defaultStartCol="A"
                  defaultEndCol="J"
                  builtinColumns={[
                    { key: 'staff', defaultLabel: 'Staf & NIK' },
                    { key: 'netAnggota', defaultLabel: 'Net Anggota' },
                    { key: 'monitoring', defaultLabel: 'Monitoring' },
                    { key: 'jmlTpk', defaultLabel: 'Jml TPK' },
                    { key: 'nominalTpk', defaultLabel: 'Nominal TPK' },
                    { key: 'pu', defaultLabel: 'PU' },
                    { key: 'outstandingPar', defaultLabel: 'Outstanding PAR' },
                    { key: 'ditetapkanOleh', defaultLabel: 'Ditetapkan Oleh' },
                  ]}
                  title="Target Ditetapkan ke Staf"
                  subtitle={`${sortedAssignedTargets.length} staf · Kolom pertama & judul terkunci`}
                  maxHeightClass="max-h-[420px]"
                  containerClassName="hidden md:block"
                >
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="sticky top-0 z-20">
                      <tr className="bg-slate-50 border-b border-slate-200 text-slate-600 font-bold">
                        <th className="py-2.5 px-3 whitespace-nowrap sticky left-0 z-30 bg-slate-50 border-r border-slate-200 sticky-col-shadow">
                          {getCustomHeader('lainlain_target_staf', 'staff', 'Staf & NIK')}
                        </th>
                        <th className="py-2.5 px-2.5 text-right whitespace-nowrap">
                          {getCustomHeader('lainlain_target_staf', 'netAnggota', 'Net Anggota')}
                        </th>
                        <th className="py-2.5 px-2.5 text-right whitespace-nowrap">
                          {getCustomHeader('lainlain_target_staf', 'monitoring', 'Monitoring')}
                        </th>
                        <th className="py-2.5 px-2.5 text-right whitespace-nowrap">
                          {getCustomHeader('lainlain_target_staf', 'jmlTpk', 'Jml TPK')}
                        </th>
                        <th className="py-2.5 px-2.5 text-right whitespace-nowrap">
                          {getCustomHeader('lainlain_target_staf', 'nominalTpk', 'Nominal TPK')}
                        </th>
                        <th className="py-2.5 px-2.5 text-right whitespace-nowrap">
                          {getCustomHeader('lainlain_target_staf', 'pu', 'PU')}
                        </th>
                        <th className="py-2.5 px-2.5 text-right whitespace-nowrap">
                          {getCustomHeader('lainlain_target_staf', 'outstandingPar', 'Outstanding PAR')}
                        </th>
                        <th className="py-2.5 px-3 whitespace-nowrap">
                          {getCustomHeader('lainlain_target_staf', 'ditetapkanOleh', 'Ditetapkan Oleh')}
                        </th>
                        <th className="py-2.5 px-3 text-right whitespace-nowrap">Aksi</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 bg-white">
                      {sortedAssignedTargets.map((item) => {
                        const isConfirming =
                          confirmDeleteAssignedId === item.id;
                        return (
                          <tr
                            key={item.id}
                            className="group hover:bg-slate-50/70 transition-colors"
                          >
                            <td className="py-2.5 px-3 sticky left-0 z-10 bg-white group-hover:bg-slate-50 border-r border-slate-200/80 sticky-col-shadow whitespace-nowrap">
                              <div className="font-extrabold text-slate-900">
                                {item.staffName}
                              </div>
                              <div className="font-mono text-[11px] text-slate-500">
                                NIK {item.staffNik}
                              </div>
                            </td>
                            <td className="py-2.5 px-2.5 text-right font-mono font-bold text-slate-900 tabular-nums">
                              {formatNumberID(item.netAnggota)}
                            </td>
                            <td className="py-2.5 px-2.5 text-right font-mono font-bold text-slate-900 tabular-nums">
                              {formatNumberID(item.monitoring)}
                            </td>
                            <td className="py-2.5 px-2.5 text-right font-mono font-bold text-slate-900 tabular-nums">
                              {formatNumberID(item.jumlahTpk)}
                            </td>
                            <td className="py-2.5 px-2.5 text-right font-mono font-bold text-teal-800 tabular-nums whitespace-nowrap">
                              {formatRupiah(item.nominalTpk)}
                            </td>
                            <td className="py-2.5 px-2.5 text-right font-mono font-bold text-slate-900 tabular-nums">
                              {formatNumberID(item.pu)}
                            </td>
                            <td className="py-2.5 px-2.5 text-right font-mono font-bold text-emerald-700 tabular-nums whitespace-nowrap">
                              {formatRupiah(
                                item.outstandingPar > 0
                                  ? -item.outstandingPar
                                  : item.outstandingPar
                              )}
                            </td>
                            <td className="py-2.5 px-3">
                              <div className="flex items-center gap-1.5 flex-wrap">
                                <span
                                  className={`px-1.5 py-0.5 rounded text-[10px] font-extrabold ${
                                    item.assignedRole === 'ASMEN'
                                      ? 'bg-sky-50 text-sky-800 border border-sky-200'
                                      : 'bg-teal-50 text-teal-800 border border-teal-200'
                                  }`}
                                >
                                  {item.assignedRole}
                                </span>
                                <span className="font-semibold text-slate-700 truncate max-w-[140px]">
                                  {item.assignedBy}
                                </span>
                              </div>
                              {(item.updatedAtMs || item.updatedAtLabel) && (
                                <TwoLineDateCell
                                  value={item.updatedAtMs || item.updatedAtLabel}
                                  align="left"
                                  className="mt-1"
                                  dayClassName="text-[10px] font-bold text-slate-600"
                                  dateClassName="text-[10px] text-slate-400"
                                />
                              )}
                            </td>
                            <td className="py-2.5 px-3 text-right whitespace-nowrap">
                              {isConfirming ? (
                                <div className="inline-flex items-center gap-1">
                                  <button
                                    type="button"
                                    onClick={async () => {
                                      await onDeleteAssignedTarget?.(item.id);
                                      setConfirmDeleteAssignedId(null);
                                    }}
                                    className="px-2 py-1 rounded bg-rose-700 hover:bg-rose-800 text-white text-[11px] font-bold cursor-pointer"
                                  >
                                    Hapus
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setConfirmDeleteAssignedId(null)
                                    }
                                    className="px-2 py-1 rounded bg-white border border-slate-300 text-slate-700 text-[11px] font-bold cursor-pointer"
                                  >
                                    Batal
                                  </button>
                                </div>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() =>
                                    setConfirmDeleteAssignedId(item.id)
                                  }
                                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 font-bold text-[11px] transition-colors cursor-pointer"
                                  title="Hapus target staf"
                                >
                                  <Trash2 className="w-3 h-3" />
                                  <span>Hapus</span>
                                </button>
                              )}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </TableFullscreenWrapper>

                {/* Mobile Cards */}
                <div className="md:hidden space-y-2.5">
                  {sortedAssignedTargets.map((item) => {
                    const isConfirming = confirmDeleteAssignedId === item.id;
                    return (
                      <div
                        key={item.id}
                        className="rounded-xl border border-slate-200 bg-white p-3 space-y-2.5 text-xs"
                      >
                        <div className="flex items-start justify-between gap-2">
                          <div>
                            <div className="font-extrabold text-slate-900">
                              {item.staffName}
                            </div>
                            <div className="font-mono text-[11px] text-slate-500">
                              NIK {item.staffNik}
                            </div>
                          </div>
                          <span
                            className={`px-2 py-0.5 rounded text-[10px] font-extrabold shrink-0 ${
                              item.assignedRole === 'ASMEN'
                                ? 'bg-sky-50 text-sky-800 border border-sky-200'
                                : 'bg-teal-50 text-teal-800 border border-teal-200'
                            }`}
                          >
                            {item.assignedRole} · {item.assignedBy}
                          </span>
                        </div>

                        <div className="grid grid-cols-2 gap-2 text-[11px]">
                          <div className="rounded-lg bg-slate-50 px-2.5 py-1.5 border border-slate-200/70">
                            <span className="text-slate-500 block">
                              Net Anggota
                            </span>
                            <span className="font-mono font-extrabold text-slate-900">
                              {formatNumberID(item.netAnggota)}
                            </span>
                          </div>
                          <div className="rounded-lg bg-slate-50 px-2.5 py-1.5 border border-slate-200/70">
                            <span className="text-slate-500 block">
                              Monitoring
                            </span>
                            <span className="font-mono font-extrabold text-slate-900">
                              {formatNumberID(item.monitoring)}
                            </span>
                          </div>
                          <div className="rounded-lg bg-slate-50 px-2.5 py-1.5 border border-slate-200/70">
                            <span className="text-slate-500 block">
                              Jumlah TPK
                            </span>
                            <span className="font-mono font-extrabold text-slate-900">
                              {formatNumberID(item.jumlahTpk)}
                            </span>
                          </div>
                          <div className="rounded-lg bg-slate-50 px-2.5 py-1.5 border border-slate-200/70">
                            <span className="text-slate-500 block">
                              Nominal TPK
                            </span>
                            <span className="font-mono font-extrabold text-teal-800">
                              {formatRupiah(item.nominalTpk)}
                            </span>
                          </div>
                          <div className="rounded-lg bg-slate-50 px-2.5 py-1.5 border border-slate-200/70">
                            <span className="text-slate-500 block">PU</span>
                            <span className="font-mono font-extrabold text-slate-900">
                              {formatNumberID(item.pu)}
                            </span>
                          </div>
                          <div className="rounded-lg bg-slate-50 px-2.5 py-1.5 border border-slate-200/70">
                            <span className="text-slate-500 block">
                              Outstanding PAR
                            </span>
                            <span className="font-mono font-extrabold text-emerald-700">
                              {formatRupiah(
                                item.outstandingPar > 0
                                  ? -item.outstandingPar
                                  : item.outstandingPar
                              )}
                            </span>
                          </div>
                        </div>

                        <div className="flex items-center justify-between gap-2 pt-1 border-t border-slate-100">
                          <span className="text-[10px] text-slate-400">
                            {item.updatedAtLabel || '-'}
                          </span>
                          {isConfirming ? (
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={async () => {
                                  await onDeleteAssignedTarget?.(item.id);
                                  setConfirmDeleteAssignedId(null);
                                }}
                                className="px-2.5 py-1 rounded bg-rose-700 text-white text-[11px] font-bold cursor-pointer"
                              >
                                Ya, Hapus
                              </button>
                              <button
                                type="button"
                                onClick={() => setConfirmDeleteAssignedId(null)}
                                className="px-2.5 py-1 rounded bg-white border border-slate-300 text-slate-700 text-[11px] font-bold cursor-pointer"
                              >
                                Batal
                              </button>
                            </div>
                          ) : (
                            <button
                              type="button"
                              onClick={() =>
                                setConfirmDeleteAssignedId(item.id)
                              }
                              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 font-bold text-[11px] cursor-pointer"
                            >
                              <Trash2 className="w-3 h-3" />
                              <span>Hapus Target</span>
                            </button>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </>
            )}
          </div>

          {/* Standar Kesehatan PAR (%) — Khusus MANAJER & ASMEN */}
          {effectiveCanManageParThresholds && (
            <div className="pt-4 border-t border-slate-100">
              <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 sm:p-4 space-y-3.5">
                <div className="flex flex-wrap items-start justify-between gap-2">
                  <div className="flex items-start gap-2.5">
                    <div className="w-8 h-8 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-700 flex items-center justify-center shrink-0">
                      <ShieldCheck className="w-4 h-4" />
                    </div>
                    <div>
                      <h3 className="text-xs sm:text-sm font-extrabold text-slate-900">
                        Standar Kesehatan PAR (%)
                      </h3>
                      <p className="text-[11px] text-slate-500">
                        Atur ambang batas penilaian portofolio cabang yang
                        terhubung otomatis ke halaman Analisa
                      </p>
                    </div>
                  </div>
                  <span className="inline-flex items-center px-2 py-0.5 rounded-md bg-white border border-slate-200 text-slate-600 text-[10px] font-bold">
                    MANAJER &amp; ASMEN
                  </span>
                </div>

                <form
                  onSubmit={handleSaveThresholds}
                  noValidate
                  className="space-y-3"
                >
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <div>
                      <label
                        htmlFor="par-threshold-sehat"
                        className="block text-[11px] font-bold text-slate-700 mb-1"
                      >
                        Batas Maksimal SEHAT (%){' '}
                        <span className="text-rose-600">*</span>
                      </label>
                      <div className="relative">
                        <input
                          id="par-threshold-sehat"
                          type="text"
                          inputMode="decimal"
                          value={sehatMaxInput}
                          onChange={(e) => {
                            setThresholdError(null);
                            setSehatMaxInput(
                              sanitizeDecimalPctInput(e.target.value)
                            );
                          }}
                          placeholder="5"
                          className="w-full text-sm font-mono font-bold pl-3 pr-8 py-2 rounded-xl border border-slate-200 bg-white focus:border-teal-800 outline-none transition-colors"
                        />
                        <span className="absolute right-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400 pointer-events-none">
                          %
                        </span>
                      </div>
                      <p className="text-[10px] text-slate-500 mt-1">
                        Mendukung angka desimal (contoh: 2.5, 3, atau 5)
                      </p>
                    </div>

                    <div>
                      <label
                        htmlFor="par-threshold-waspada"
                        className="block text-[11px] font-bold text-slate-700 mb-1"
                      >
                        Batas Maksimal WASPADA (%){' '}
                        <span className="text-rose-600">*</span>
                      </label>
                      <div className="relative">
                        <input
                          id="par-threshold-waspada"
                          type="text"
                          inputMode="decimal"
                          value={waspadaMaxInput}
                          onChange={(e) => {
                            setThresholdError(null);
                            setWaspadaMaxInput(
                              sanitizeDecimalPctInput(e.target.value)
                            );
                          }}
                          placeholder="10"
                          className="w-full text-sm font-mono font-bold pl-3 pr-8 py-2 rounded-xl border border-slate-200 bg-white focus:border-teal-800 outline-none transition-colors"
                        />
                        <span className="absolute right-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400 pointer-events-none">
                          %
                        </span>
                      </div>
                      <p className="text-[10px] text-slate-500 mt-1">
                        Harus lebih besar dari batas Sehat
                      </p>
                    </div>
                  </div>

                  {/* Pratinjau Otomatis 3 Kategori */}
                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                    <div className="rounded-xl bg-emerald-50 border border-emerald-200 px-3 py-2 flex sm:flex-col items-center sm:items-start justify-between gap-1">
                      <span className="text-[10px] font-extrabold uppercase tracking-wider text-emerald-700">
                        SEHAT
                      </span>
                      <span className="text-xs sm:text-sm font-mono font-extrabold text-emerald-900 tabular-nums">
                        &lt; {previewSehatText}%
                      </span>
                    </div>

                    <div className="rounded-xl bg-amber-50 border border-amber-200 px-3 py-2 flex sm:flex-col items-center sm:items-start justify-between gap-1">
                      <span className="text-[10px] font-extrabold uppercase tracking-wider text-amber-700">
                        WASPADA
                      </span>
                      <span className="text-xs sm:text-sm font-mono font-extrabold text-amber-900 tabular-nums">
                        {previewSehatText}% – {previewWaspadaText}%
                      </span>
                    </div>

                    <div className="rounded-xl bg-rose-50 border border-rose-200 px-3 py-2 flex sm:flex-col items-center sm:items-start justify-between gap-1">
                      <span className="text-[10px] font-extrabold uppercase tracking-wider text-rose-700">
                        KRITIS
                      </span>
                      <span className="text-xs sm:text-sm font-mono font-extrabold text-rose-900 tabular-nums">
                        &gt; {previewWaspadaText}%
                      </span>
                    </div>
                  </div>

                  {thresholdError && (
                    <div
                      role="alert"
                      className="rounded-xl border border-rose-300 bg-rose-50 px-3 py-2 text-xs text-rose-800 flex items-center gap-2 font-semibold"
                    >
                      <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
                      <span>{thresholdError}</span>
                    </div>
                  )}

                  <div className="flex flex-wrap items-center justify-end gap-2 pt-0.5">
                    <button
                      type="button"
                      disabled={savingThresholds}
                      onClick={() => void handleResetThresholds()}
                      className="inline-flex items-center justify-center gap-1.5 text-xs font-bold px-3.5 py-2 rounded-xl bg-white hover:bg-slate-100 disabled:opacity-60 text-slate-700 border border-slate-300 transition-colors cursor-pointer min-h-[38px]"
                    >
                      <RotateCcw className="w-3.5 h-3.5" />
                      <span>Reset Default (5% / 10%)</span>
                    </button>
                    <button
                      type="submit"
                      disabled={savingThresholds}
                      className="inline-flex items-center justify-center gap-1.5 text-xs font-bold px-4 py-2 rounded-xl bg-teal-800 hover:bg-teal-900 disabled:opacity-60 text-white transition-colors cursor-pointer min-h-[38px]"
                    >
                      <Save className="w-3.5 h-3.5" />
                      <span>
                        {savingThresholds ? 'Menyimpan...' : 'Simpan Standar'}
                      </span>
                    </button>
                  </div>
                </form>
              </div>
            </div>
          )}
        </div>
      )}

      {/* TARGET DARI MANAJER / ASMEN (KHUSUS AKUN STAF TERISOLASI PER NIK) */}
      {targetPageTab === 'input' && !effectiveIsManager && !effectiveReadOnly && (
        <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
          <div className="flex flex-wrap items-start justify-between gap-2 pb-3 border-b border-slate-100">
            <div className="flex items-start gap-2.5">
              <div className="w-9 h-9 rounded-xl bg-teal-50 border border-teal-200 text-teal-800 flex items-center justify-center shrink-0">
                <Target className="w-4 h-4" />
              </div>
              <div>
                <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
                  Target dari Manajer / Asmen
                </h2>
                <p className="text-[11px] text-slate-500">
                  Target operasional resmi yang ditetapkan untuk NIK Anda
                </p>
              </div>
            </div>
            <span className="inline-flex items-center px-2.5 py-1 rounded-lg bg-teal-50 border border-teal-200 text-teal-800 text-[11px] font-bold">
              {profile.name}
              {profile.nik && profile.nik !== '-' ? ` · ${profile.nik}` : ''}
            </span>
          </div>

          {!myAssignedTarget ? (
            <div className="py-5 text-center text-xs text-slate-500 bg-slate-50 rounded-xl border border-slate-200/70">
              Belum ada target yang ditetapkan oleh Manajer / Asmen untuk NIK
              Anda saat ini.
            </div>
          ) : (
            <div className="space-y-3">
              <div className="grid grid-cols-2 sm:grid-cols-3 gap-2.5 sm:gap-3">
                <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-3">
                  <div className="text-[11px] font-semibold text-slate-500">
                    Net Anggota
                  </div>
                  <div className="text-base sm:text-lg font-mono font-extrabold text-slate-900 mt-0.5 tabular-nums">
                    {formatNumberID(myAssignedTarget.netAnggota)}
                  </div>
                </div>

                <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-3">
                  <div className="text-[11px] font-semibold text-slate-500">
                    Monitoring
                  </div>
                  <div className="text-base sm:text-lg font-mono font-extrabold text-slate-900 mt-0.5 tabular-nums">
                    {formatNumberID(myAssignedTarget.monitoring)}
                  </div>
                </div>

                <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-3">
                  <div className="text-[11px] font-semibold text-slate-500">
                    Jumlah TPK
                  </div>
                  <div className="text-base sm:text-lg font-mono font-extrabold text-slate-900 mt-0.5 tabular-nums">
                    {formatNumberID(myAssignedTarget.jumlahTpk)}
                  </div>
                </div>

                <div className="rounded-xl bg-teal-50/70 border border-teal-200/80 p-3">
                  <div className="text-[11px] font-semibold text-teal-800">
                    Nominal TPK (Rp)
                  </div>
                  <div className="text-base sm:text-lg font-mono font-extrabold text-teal-900 mt-0.5 tabular-nums">
                    {formatRupiah(myAssignedTarget.nominalTpk)}
                  </div>
                </div>

                <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-3">
                  <div className="text-[11px] font-semibold text-slate-500">
                    PU
                  </div>
                  <div className="text-base sm:text-lg font-mono font-extrabold text-slate-900 mt-0.5 tabular-nums">
                    {formatNumberID(myAssignedTarget.pu)}
                  </div>
                </div>

                <div className="rounded-xl bg-emerald-50/60 border border-emerald-200/80 p-3">
                  <div className="text-[11px] font-semibold text-emerald-800">
                    Outstanding PAR
                  </div>
                  <div className="text-base sm:text-lg font-mono font-extrabold text-emerald-800 mt-0.5 tabular-nums">
                    {formatRupiah(
                      myAssignedTarget.outstandingPar > 0
                        ? -myAssignedTarget.outstandingPar
                        : myAssignedTarget.outstandingPar
                    )}
                  </div>
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500 pt-1">
                <div className="inline-flex items-center gap-1.5">
                  <span>Ditetapkan oleh:</span>
                  <span
                    className={`px-1.5 py-0.5 rounded text-[10px] font-extrabold ${
                      myAssignedTarget.assignedRole === 'ASMEN'
                        ? 'bg-sky-50 text-sky-800 border border-sky-200'
                        : 'bg-teal-50 text-teal-800 border border-teal-200'
                    }`}
                  >
                    {myAssignedTarget.assignedRole}
                  </span>
                  <strong className="text-slate-700">
                    {myAssignedTarget.assignedBy}
                  </strong>
                </div>
                {myAssignedTarget.updatedAtLabel && (
                  <span>Diperbarui: {myAssignedTarget.updatedAtLabel}</span>
                )}
              </div>
            </div>
          )}
        </div>
      )}

      {/* FORM INPUT TARGET OPERASIONAL STAF (RINGKAS DI HP & WAJIB ISI SEMUA) */}
      {targetPageTab === 'input' && !readOnly && (
        <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
        <div className="flex flex-wrap items-start justify-between gap-2">
          <div>
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Form Input Target Staf
            </h2>
            <p className="text-[11px] text-slate-500">
              Semua kolom wajib diisi (ketik 0 atau - jika nihil)
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <span className="text-xs font-semibold text-[#0f5c63]">
              {profile.name}
              {profile.nik && profile.nik !== '-' ? ` · ${profile.nik}` : ''}
            </span>
            {selectedInputWeekSlot ? (
              mySubmittedWeekSlots.has(selectedInputWeekSlot) ? (
                <button
                  type="button"
                  onClick={() => setTargetPageTab('laporan')}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 text-emerald-800 text-[11px] font-bold transition-colors cursor-pointer whitespace-nowrap"
                >
                  <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                  <span>
                    {formatWeekSlotLabel(selectedInputWeekSlot)} Terkirim ·
                    Lihat Laporan
                  </span>
                </button>
              ) : (
                <span className="text-[11px] font-semibold text-amber-700 whitespace-nowrap">
                  {formatWeekSlotLabel(selectedInputWeekSlot)} Belum Dikirim
                </span>
              )
            ) : (
              <span className="text-[11px] font-medium text-slate-500 whitespace-nowrap">
                Pilih Pos Minggu &amp; Tanggal
              </span>
            )}
          </div>
        </div>

        <form onSubmit={handleTargetSubmit} noValidate className="space-y-3.5">
          {/* Pilihan Manual Pos Minggu (Minggu ke-1 s.d. ke-5) & Tanggal Bebas */}
          <div className="rounded-xl border border-slate-200/90 bg-slate-50/75 p-3 sm:p-4">
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 sm:gap-4">
              <div>
                <label
                  htmlFor="target-week-slot-select"
                  className="block text-[11px] font-bold text-slate-700 mb-1"
                >
                  Pos Minggu Pelaporan <span className="text-rose-600">*</span>
                </label>
                <select
                  id="target-week-slot-select"
                  value={selectedInputWeekSlot}
                  onChange={(e) => {
                    clearFieldError('weekSlot');
                    const parsed = parseValidWeekSlot(e.target.value);
                    setSelectedInputWeekSlot(parsed ?? '');
                  }}
                  className={`w-full text-sm font-semibold px-3 py-2.5 rounded-xl border bg-white outline-none transition-colors min-h-[42px] ${
                    fieldErrors.weekSlot
                      ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                      : 'border-slate-200 focus:border-[#0f5c63]'
                  }`}
                >
                  <option value="">-- Pilih Pos Minggu --</option>
                  {TARGET_WEEK_SLOTS.map((slot) => {
                    const alreadySent = mySubmittedWeekSlots.has(slot);
                    return (
                      <option key={slot} value={slot}>
                        {formatWeekSlotLabel(slot)}
                        {alreadySent ? ' (Sudah dikirim)' : ''}
                      </option>
                    );
                  })}
                </select>
                <p className="text-[11px] text-slate-500 mt-1 leading-snug">
                  {selectedInputWeekSlot &&
                  mySubmittedWeekSlots.has(selectedInputWeekSlot)
                    ? `Laporan ${formatWeekSlotLabel(selectedInputWeekSlot)} sudah ada; kirim ulang untuk memperbarui pos minggu ini.`
                    : 'Pilih langsung pos Minggu ke-1 sampai Minggu ke-5 sesuai periode laporan.'}
                </p>
              </div>

              <div>
                <label
                  htmlFor="target-date-input"
                  className="block text-[11px] font-bold text-slate-700 mb-1"
                >
                  Tanggal <span className="text-rose-600">*</span>
                </label>
                <input
                  id="target-date-input"
                  type="date"
                  value={selectedInputDate}
                  onChange={(e) => {
                    clearFieldError('targetDate');
                    setSelectedInputDate(e.target.value);
                  }}
                  className={`w-full text-sm font-mono font-semibold px-3 py-2.5 rounded-xl border bg-white outline-none transition-colors min-h-[42px] ${
                    fieldErrors.targetDate
                      ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                      : 'border-slate-200 focus:border-[#0f5c63]'
                  }`}
                />
                <div className="mt-1 flex items-center gap-1.5 text-[11px] leading-snug">
                  <Calendar
                    className={`w-3.5 h-3.5 shrink-0 ${
                      selectedInputDateFormatted
                        ? 'text-[#0f5c63]'
                        : 'text-slate-400'
                    }`}
                  />
                  {selectedInputDateFormatted ? (
                    <span className="font-bold text-[#0f5c63] tabular-nums">
                      {selectedInputDateFormatted}
                    </span>
                  ) : (
                    <span className="text-slate-500">
                      Pilih tanggal bebas — hari tampil otomatis (contoh: Senin,
                      07 Des 2026)
                    </span>
                  )}
                </div>
              </div>
            </div>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5">
            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                AM (Masuk) <span className="text-rose-600">*</span>
              </label>
              <input
                type="text"
                inputMode="numeric"
                value={amInput}
                onChange={(e) => {
                  clearFieldError('am');
                  setAmInput(sanitizeIntegerInput(e.target.value));
                }}
                placeholder="0"
                className={`w-full text-sm font-mono font-bold px-3 py-2 rounded-xl border outline-none transition-colors ${
                  fieldErrors.am
                    ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                    : 'border-slate-200 focus:border-[#0f5c63]'
                }`}
              />
            </div>

            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                AK (Keluar) <span className="text-rose-600">*</span>
              </label>
              <input
                type="text"
                inputMode="numeric"
                value={akInput}
                onChange={(e) => {
                  clearFieldError('ak');
                  setAkInput(sanitizeIntegerInput(e.target.value));
                }}
                placeholder="0"
                className={`w-full text-sm font-mono font-bold px-3 py-2 rounded-xl border outline-none transition-colors ${
                  fieldErrors.ak
                    ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                    : 'border-slate-200 focus:border-[#0f5c63]'
                }`}
              />
            </div>

            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                Monitoring <span className="text-rose-600">*</span>
              </label>
              <input
                type="text"
                inputMode="numeric"
                value={monitoringInput}
                onChange={(e) => {
                  clearFieldError('monitoring');
                  setMonitoringInput(sanitizeIntegerInput(e.target.value));
                }}
                placeholder="0"
                className={`w-full text-sm font-mono font-bold px-3 py-2 rounded-xl border outline-none transition-colors ${
                  fieldErrors.monitoring
                    ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                    : 'border-slate-200 focus:border-[#0f5c63]'
                }`}
              />
            </div>

            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                Jumlah TPK <span className="text-rose-600">*</span>
              </label>
              <input
                type="text"
                inputMode="numeric"
                value={tpkInput}
                onChange={(e) => {
                  clearFieldError('tpk');
                  setTpkInput(sanitizeIntegerInput(e.target.value));
                }}
                placeholder="0"
                className={`w-full text-sm font-mono font-bold px-3 py-2 rounded-xl border outline-none transition-colors ${
                  fieldErrors.tpk
                    ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                    : 'border-slate-200 focus:border-[#0f5c63]'
                }`}
              />
            </div>

            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                Nominal TPK (Rp) <span className="text-rose-600">*</span>
              </label>
              <div className="relative">
                <span className="absolute left-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400 pointer-events-none">
                  Rp
                </span>
                <input
                  type="text"
                  inputMode="numeric"
                  value={tpkOsInput}
                  onChange={(e) => {
                    clearFieldError('tpkOs');
                    setTpkOsInput(sanitizeRupiahInput(e.target.value));
                  }}
                  placeholder="0"
                  className={`w-full text-sm font-mono font-bold pl-8 pr-3 py-2 rounded-xl border outline-none transition-colors ${
                    fieldErrors.tpkOs
                      ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                      : 'border-slate-200 focus:border-[#0f5c63]'
                  }`}
                />
              </div>
            </div>

            <div>
              <label className="block text-[11px] font-bold text-slate-700 mb-1">
                Net Anggota
              </label>
              <div className="w-full px-3 py-2 rounded-xl bg-slate-50 border border-slate-200/80 flex items-center justify-between text-sm">
                <span className="text-[11px] font-semibold text-slate-500">
                  AM−AK
                </span>
                <span
                  className={`font-mono font-extrabold tabular-nums ${
                    liveNet > 0
                      ? 'text-teal-700'
                      : liveNet < 0
                      ? 'text-rose-600'
                      : 'text-slate-900'
                  }`}
                >
                  {liveNet > 0 ? `+${formatNumberID(liveNet)}` : formatNumberID(liveNet)}
                </span>
              </div>
            </div>
          </div>

          {/* Estimasi Naik / Turun PAR (1 Kartu Tunggal Terpadu) */}
          <div className="pt-0.5">
            <div className="rounded-xl border border-slate-200/90 bg-slate-50/70 p-3 sm:p-3.5 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-x-3 gap-y-1">
                <div className="flex flex-wrap items-center gap-x-2.5 gap-y-0.5">
                  <span className="text-xs sm:text-[13px] font-extrabold text-slate-800">
                    Estimasi Naik / Turun PAR
                  </span>
                  <span className="inline-flex items-center gap-1.5 text-[11px] font-bold tabular-nums text-slate-500">
                    <span
                      className={
                        liveParNaikSummary.totalOs > 0
                          ? 'text-rose-600'
                          : 'text-slate-500'
                      }
                    >
                      Naik: {formatRupiah(liveParNaikSummary.totalOs)}
                    </span>
                    <span className="text-slate-300">·</span>
                    <span
                      className={
                        liveParTurunSummary.totalOs > 0
                          ? 'text-emerald-700'
                          : 'text-slate-500'
                      }
                    >
                      Turun: {formatRupiah(liveParTurunSummary.totalOs)}
                    </span>
                  </span>
                </div>
                <span className="text-[10px] sm:text-[11px] font-semibold text-slate-500">
                  Isi 0 / - jika nihil
                </span>
              </div>

              <div className="space-y-2">
                {parRows.map((row, idx) => (
                  <div
                    key={row.id}
                    className={`rounded-xl border p-2.5 transition-colors bg-white ${
                      row.kind === 'NAIK'
                        ? 'border-rose-200/75'
                        : 'border-emerald-200/75'
                    }`}
                  >
                    <div className="flex flex-col xl:flex-row xl:items-end gap-2">
                      {/* Pilihan Jenis (Segmented Toggle Pill) + Tombol Hapus Mobile/Tablet */}
                      <div className="flex items-center justify-between gap-2 xl:w-[228px] xl:shrink-0">
                        <div className="flex-1 md:flex-none xl:flex-1">
                          <span className="hidden xl:block text-[11px] font-bold text-slate-600 mb-1">
                            Jenis Estimasi
                          </span>
                          <div
                            role="group"
                            aria-label={`Jenis Estimasi PAR baris ${idx + 1}`}
                            className="grid grid-cols-2 gap-1 p-1 xl:p-0.5 xl:h-[38px] rounded-xl bg-slate-100/90 border border-slate-200/80"
                          >
                            <button
                              type="button"
                              aria-pressed={row.kind === 'NAIK'}
                              onClick={() => updateParRowKind(row.id, 'NAIK')}
                              className={`px-2.5 xl:px-2 py-1.5 xl:py-0 rounded-lg text-xs xl:text-[11px] leading-tight whitespace-nowrap transition-all cursor-pointer flex items-center justify-center ${
                                row.kind === 'NAIK'
                                  ? 'bg-rose-50 text-rose-700 border border-rose-200 font-extrabold shadow-2xs'
                                  : 'text-slate-500 hover:text-slate-700 border border-transparent font-semibold'
                              }`}
                            >
                              Estimasi Naik
                            </button>
                            <button
                              type="button"
                              aria-pressed={row.kind === 'TURUN'}
                              onClick={() => updateParRowKind(row.id, 'TURUN')}
                              className={`px-2.5 xl:px-2 py-1.5 xl:py-0 rounded-lg text-xs xl:text-[11px] leading-tight whitespace-nowrap transition-all cursor-pointer flex items-center justify-center ${
                                row.kind === 'TURUN'
                                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200 font-extrabold shadow-2xs'
                                  : 'text-slate-500 hover:text-slate-700 border border-transparent font-semibold'
                              }`}
                            >
                              Estimasi Turun
                            </button>
                          </div>
                        </div>

                        {parRows.length > 1 && (
                          <button
                            type="button"
                            onClick={() => removeParRow(row.id)}
                            title="Hapus baris anggota"
                            aria-label={`Hapus baris anggota ${idx + 1}`}
                            className="xl:hidden w-8 h-8 rounded-lg border border-slate-200 bg-white text-slate-400 hover:text-rose-600 hover:border-rose-200 hover:bg-rose-50 inline-flex items-center justify-center transition-colors shrink-0 cursor-pointer"
                          >
                            <X className="w-4 h-4" />
                          </button>
                        )}
                      </div>

                      {/* 4 Kolom Input Anggota */}
                      <div className="flex-1 grid grid-cols-2 md:grid-cols-12 gap-2">
                        <div className="md:col-span-4">
                          <label className="block text-[11px] font-bold text-slate-600 mb-1">
                            Nama Anggota <span className="text-rose-600">*</span>
                          </label>
                          <input
                            type="text"
                            value={row.namaAnggota}
                            onChange={(e) =>
                              updateParRowField(
                                row.id,
                                'namaAnggota',
                                e.target.value
                              )
                            }
                            maxLength={200}
                            placeholder="Nama / -"
                            className={`w-full text-sm px-3 py-2 rounded-xl border bg-white outline-none transition-colors ${
                              fieldErrors[`par_${row.id}_namaAnggota`]
                                ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                                : 'border-slate-200 focus:border-[#0f5c63]'
                            }`}
                          />
                        </div>

                        <div className="md:col-span-2">
                          <label className="block text-[11px] font-bold text-slate-600 mb-1">
                            Center <span className="text-rose-600">*</span>
                          </label>
                          <input
                            type="text"
                            value={row.center}
                            onChange={(e) =>
                              updateParRowField(row.id, 'center', e.target.value)
                            }
                            maxLength={64}
                            placeholder="Ctr / -"
                            className={`w-full text-sm px-3 py-2 rounded-xl border bg-white outline-none transition-colors ${
                              fieldErrors[`par_${row.id}_center`]
                                ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                                : 'border-slate-200 focus:border-[#0f5c63]'
                            }`}
                          />
                        </div>

                        <div className="md:col-span-3">
                          <label className="block text-[11px] font-bold text-slate-600 mb-1">
                            Outstanding <span className="text-rose-600">*</span>
                          </label>
                          <div className="relative">
                            <span className="absolute left-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400 pointer-events-none">
                              Rp
                            </span>
                            <input
                              type="text"
                              inputMode="numeric"
                              value={row.outstanding}
                              onChange={(e) =>
                                updateParRowField(
                                  row.id,
                                  'outstanding',
                                  e.target.value
                                )
                              }
                              placeholder="0"
                              className={`w-full text-sm font-mono font-bold pl-8 pr-3 py-2 rounded-xl border bg-white outline-none transition-colors ${
                                fieldErrors[`par_${row.id}_outstanding`]
                                  ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                                  : 'border-slate-200 focus:border-[#0f5c63]'
                              }`}
                            />
                          </div>
                        </div>

                        <div className="md:col-span-3">
                          <label className="block text-[11px] font-bold text-slate-600 mb-1">
                            Keterangan <span className="text-rose-600">*</span>
                          </label>
                          <input
                            type="text"
                            value={row.keterangan}
                            onChange={(e) =>
                              updateParRowField(
                                row.id,
                                'keterangan',
                                e.target.value
                              )
                            }
                            maxLength={300}
                            placeholder="Alasan / -"
                            className={`w-full text-sm px-3 py-2 rounded-xl border bg-white outline-none transition-colors ${
                              fieldErrors[`par_${row.id}_keterangan`]
                                ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                                : 'border-slate-200 focus:border-[#0f5c63]'
                            }`}
                          />
                        </div>
                      </div>

                      {/* Tombol Hapus Desktop Lebar */}
                      {parRows.length > 1 && (
                        <button
                          type="button"
                          onClick={() => removeParRow(row.id)}
                          title="Hapus baris anggota"
                          aria-label={`Hapus baris anggota ${idx + 1}`}
                          className="hidden xl:inline-flex w-[38px] h-[38px] rounded-xl border border-slate-200 bg-white text-slate-400 hover:text-rose-600 hover:border-rose-200 hover:bg-rose-50 items-center justify-center transition-colors shrink-0 cursor-pointer"
                        >
                          <X className="w-4 h-4" />
                        </button>
                      )}
                    </div>
                  </div>
                ))}
              </div>

              <button
                type="button"
                onClick={() =>
                  setParRows((prev) => [
                    ...prev,
                    createEmptyUnifiedParRow('NAIK'),
                  ])
                }
                className="w-full sm:w-auto inline-flex items-center justify-center gap-1.5 text-xs font-bold py-2 px-3.5 rounded-xl border border-teal-200 bg-white hover:bg-teal-50 text-[#0f5c63] transition-colors cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Tambah Anggota PAR</span>
              </button>
            </div>
          </div>

          {/* Keterangan / Rencana Mencapai Target */}
          <div>
            <label className="block text-[11px] font-bold text-slate-700 mb-1">
              Keterangan / Rencana Mencapai Target{' '}
              <span className="text-rose-600">*</span>
            </label>
            <textarea
              rows={2}
              value={rencanaInput}
              onChange={(e) => {
                clearFieldError('rencana');
                setRencanaInput(e.target.value);
              }}
              maxLength={1000}
              placeholder="Tuliskan keterangan, rencana kunjungan center, atau strategi pencapaian target..."
              className={`w-full text-sm px-3 py-2 rounded-xl border outline-none transition-colors ${
                fieldErrors.rencana
                  ? 'border-rose-500 ring-1 ring-rose-500/30 bg-rose-50/40 focus:border-rose-600'
                  : 'border-slate-200 focus:border-[#0f5c63]'
              }`}
            />
          </div>

          {missingFieldLabels.length > 0 && (
            <div
              role="alert"
              className="rounded-xl border border-rose-300 bg-rose-50 px-3.5 py-2.5 text-xs text-rose-800 space-y-1"
            >
              <div className="flex items-center gap-1.5 font-extrabold text-rose-900">
                <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
                <span>
                  Lengkapi semua kolom wajib sebelum menyimpan ({missingFieldLabels.length}{' '}
                  kolom masih kosong):
                </span>
              </div>
              <div className="text-[11px] font-semibold text-rose-700 leading-relaxed pl-5">
                {missingFieldLabels.join(' · ')}
              </div>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-end gap-2 pt-0.5">
            <button
              type="submit"
              disabled={submitting}
              className="w-full sm:w-auto inline-flex items-center justify-center gap-2 text-xs sm:text-sm font-bold px-5 py-2.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-60 text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[42px]"
            >
              <Send className="w-4 h-4" />
              <span>
                {submitting ? 'Menyimpan & Mengirim...' : 'Simpan & Kirim'}
              </span>
            </button>
          </div>
        </form>
      </div>
      )}

      {targetPageTab === 'input' && readOnly && (
        <div className="bg-white rounded-2xl p-6 border border-slate-200/80 text-center space-y-2">
          <div className="text-sm font-extrabold text-slate-800">
            Mode Hanya Lihat
          </div>
          <p className="text-xs text-slate-500">
            Akun Anda hanya dapat melihat rekap laporan target pada tab{' '}
            <strong>Laporan</strong>.
          </p>
          <button
            type="button"
            onClick={() => setTargetPageTab('laporan')}
            className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white text-xs font-bold cursor-pointer transition-colors"
          >
            <ClipboardList className="w-3.5 h-3.5" />
            <span>Buka Tab Laporan</span>
          </button>
        </div>
      )}

      {/* ================= TAB 2: LAPORAN ================= */}
      {/* REKAPITULASI INPUTAN STAF (STAF MELIHAT LAPORANNYA SENDIRI; MANAJER MELIHAT JIKA PERNAH INPUT) */}
      {targetPageTab === 'laporan' &&
        !readOnly &&
        (!effectiveIsManager || myTargets.length > 0) && (
        <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-3.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
                Rekapitulasi Inputan Staf ({myTargets.length})
              </h2>
              <p className="text-[11px] text-slate-500">
                Laporan target operasional Anda per pos minggu (Minggu ke-1 s.d.
                Minggu ke-5)
              </p>
            </div>
            <button
              type="button"
              onClick={() => setTargetPageTab('input')}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-teal-50 hover:bg-teal-100 border border-teal-200 text-[#0f5c63] text-xs font-bold transition-colors cursor-pointer"
            >
              <Target className="w-3.5 h-3.5" />
              <span>{myTargets.length > 0 ? 'Input / Perbarui Target' : 'Isi Target'}</span>
            </button>
          </div>

          {myTargets.length === 0 ? (
            <div className="py-6 text-center text-xs text-slate-500 bg-slate-50 rounded-xl border border-slate-200/60 space-y-2.5">
              <div>
                Belum ada target yang dikirim. Silakan isi form di tab{' '}
                <strong>Input Target</strong> lalu tekan{' '}
                <strong>Simpan &amp; Kirim</strong>.
              </div>
            </div>
          ) : (
            <div className="space-y-3">
              {myTargets.map((item) => {
                const amVal = parseTargetNumber(item.am);
                const akVal = parseTargetNumber(item.ak);
                const netVal = amVal - akVal;
                const monVal = parseTargetNumber(item.monitoring);
                const tpkVal = parseTargetNumber(item.tpk);
                const tpkOsVal = parseTargetNumber(item.tpkOs);
                const naikSummary = getParSideSummary(
                  item.parNaikItems,
                  item.parNaikAgt,
                  item.parNaikOs
                );
                const turunSummary = getParSideSummary(
                  item.parTurunItems,
                  item.parTurunAgt,
                  item.parTurunOs
                );
                const parSigned = computeSignedParMetrics(
                  naikSummary,
                  turunSummary
                );
                const netParAgt = parSigned.netParAgt;
                const netParOs = parSigned.netParOs;
                const itemWeekSlot = getEffectiveWeekSlot(item);
                const itemDateDisplay = getEffectiveTargetDateDisplay(item);
                const isConfirmingThis = confirmDeleteId === `my_${item.id}`;

                return (
                  <div
                    key={item.id}
                    className="rounded-xl p-4 border bg-[#eaf6f7] border-teal-200/80 space-y-3"
                  >
                    <div className="flex flex-wrap items-start justify-between gap-2">
                      <div className="space-y-0.5">
                        <div className="text-xs sm:text-sm font-extrabold text-slate-900">
                          {item.staffName}{' '}
                          <span className="text-xs font-mono font-medium text-slate-500">
                            · NIK: {item.staffNik || '-'}
                          </span>
                        </div>
                        <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs font-bold">
                          <span className="text-[#0f5c63]">
                            {formatWeekSlotLabel(itemWeekSlot)}
                          </span>
                          <span className="text-slate-400" aria-hidden="true">
                            ·
                          </span>
                          <span className="text-slate-700 font-semibold tabular-nums">
                            {itemDateDisplay}
                          </span>
                          <span className="text-slate-400" aria-hidden="true">
                            ·
                          </span>
                          <span className="inline-flex items-center gap-1 text-[#0f5c63]">
                            <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                            <span>Terkirim</span>
                          </span>
                        </div>
                      </div>

                      {!isConfirmingThis ? (
                        <button
                          type="button"
                          onClick={() => setConfirmDeleteId(`my_${item.id}`)}
                          className="inline-flex items-center gap-1 text-xs font-bold px-2.5 py-1.5 rounded-lg bg-white border border-rose-200 text-rose-700 hover:bg-rose-50 transition-colors cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                          <span>Hapus</span>
                        </button>
                      ) : (
                        <div className="flex items-center gap-1.5 bg-white px-2.5 py-1.5 rounded-lg border border-rose-200 text-xs">
                          <span className="font-semibold text-rose-800">
                            Hapus dari layar?
                          </span>
                          <button
                            type="button"
                            onClick={() => {
                              setConfirmDeleteId(null);
                              void onDeleteTarget(item.id, 'staff');
                            }}
                            className="px-2 py-0.5 rounded bg-rose-700 text-white font-bold hover:bg-rose-800 cursor-pointer"
                          >
                            Ya
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(null)}
                            className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 font-bold hover:bg-slate-200 cursor-pointer"
                          >
                            Batal
                          </button>
                        </div>
                      )}
                    </div>

                    <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2 text-xs">
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Anggota Masuk
                        </div>
                        <div className="font-mono font-extrabold tabular-nums text-slate-900 mt-0.5">
                          {formatNumberID(amVal)}
                        </div>
                      </div>
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Anggota Keluar
                        </div>
                        <div className="font-mono font-extrabold tabular-nums text-slate-900 mt-0.5">
                          {formatNumberID(akVal)}
                        </div>
                      </div>
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Net Anggota
                        </div>
                        <div
                          className={`font-mono font-extrabold tabular-nums mt-0.5 ${
                            netVal > 0
                              ? 'text-teal-700'
                              : netVal < 0
                              ? 'text-rose-600'
                              : 'text-slate-900'
                          }`}
                        >
                          {netVal > 0
                            ? `+${formatNumberID(netVal)}`
                            : formatNumberID(netVal)}
                        </div>
                      </div>
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Monitoring
                        </div>
                        <div className="font-mono font-extrabold tabular-nums text-slate-900 mt-0.5">
                          {formatNumberID(monVal)}
                        </div>
                      </div>
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Jumlah TPK
                        </div>
                        <div className="font-mono font-extrabold tabular-nums text-slate-900 mt-0.5">
                          {formatNumberID(tpkVal)}
                        </div>
                      </div>
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80">
                        <div className="text-[11px] font-semibold text-slate-500">
                          Nominal TPK (Rp)
                        </div>
                        <div className="font-mono font-extrabold tabular-nums text-[#0f5c63] mt-0.5">
                          {formatRupiah(tpkOsVal)}
                        </div>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 text-xs">
                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80 space-y-2">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-[11px] font-semibold text-slate-500">
                            Estimasi Kenaikan PAR
                          </span>
                          <span
                            className={`font-mono font-extrabold tabular-nums ${getParColorClass(
                              parSigned.naikOs
                            )}`}
                          >
                            {formatSignedRupiah(parSigned.naikOs)}
                          </span>
                        </div>
                        {naikSummary.entries.length > 0 ? (
                          <div className="space-y-1.5">
                            {naikSummary.entries.map((entry, eIdx) => {
                              const entrySignedOs = Math.abs(
                                parseTargetNumber(entry.outstanding)
                              );
                              return (
                                <div
                                  key={`my_naik_${eIdx}`}
                                  className="rounded-lg bg-slate-50 border border-slate-200/70 px-2.5 py-2 space-y-0.5 text-[11px]"
                                >
                                  <div className="flex flex-wrap items-center justify-between gap-1">
                                    <span className="font-bold text-slate-900">
                                      {entry.namaAnggota || '-'}
                                    </span>
                                    <span
                                      className={`font-mono font-bold tabular-nums ${getParColorClass(
                                        entrySignedOs
                                      )}`}
                                    >
                                      {formatSignedRupiah(entrySignedOs)}
                                    </span>
                                  </div>
                                  <div className="text-[11px] font-mono font-medium text-slate-500">
                                    {formatCtrLabel(entry.center)}
                                  </div>
                                  {entry.keterangan && (
                                    <div className="text-slate-600">
                                      Ket: {entry.keterangan}
                                    </div>
                                  )}
                                </div>
                              );
                            })}
                          </div>
                        ) : (
                          <div className="font-mono font-bold text-[11px] tabular-nums">
                            <span className={getParColorClass(parSigned.naikAgt)}>
                              {formatSignedCount(parSigned.naikAgt)} Agt
                            </span>
                            <span className="text-slate-400"> · </span>
                            <span className={getParColorClass(parSigned.naikOs)}>
                              {formatSignedRupiah(parSigned.naikOs)}
                            </span>
                          </div>
                        )}
                      </div>

                      <div className="bg-white rounded-lg p-2.5 border border-slate-200/80 space-y-2">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-[11px] font-semibold text-slate-500">
                            Estimasi Penurunan PAR
                          </span>
                          <span
                            className={`font-mono font-extrabold tabular-nums ${getParColorClass(
                              parSigned.turunOs
                            )}`}
                          >
                            {formatSignedRupiah(parSigned.turunOs)}
                          </span>
                        </div>
                        {turunSummary.entries.length > 0 ? (
                          <div className="space-y-1.5">
                            {turunSummary.entries.map((entry, eIdx) => {
                              const entrySignedOs = -Math.abs(
                                parseTargetNumber(entry.outstanding)
                              );
                              return (
                                <div
                                  key={`my_turun_${eIdx}`}
                                  className="rounded-lg bg-slate-50 border border-slate-200/70 px-2.5 py-2 space-y-0.5 text-[11px]"
                                >
                                  <div className="flex flex-wrap items-center justify-between gap-1">
                                    <span className="font-bold text-slate-900">
                                      {entry.namaAnggota || '-'}
                                    </span>
                                    <span
                                      className={`font-mono font-bold tabular-nums ${getParColorClass(
                                        entrySignedOs
                                      )}`}
                                    >
                                      {formatSignedRupiah(entrySignedOs)}
                                    </span>
                                  </div>
                                  <div className="text-[11px] font-mono font-medium text-slate-500">
                                    {formatCtrLabel(entry.center)}
                                  </div>
                                  {entry.keterangan && (
                                    <div className="text-slate-600">
                                      Ket: {entry.keterangan}
                                    </div>
                                  )}
                                </div>
                              );
                            })}
                          </div>
                        ) : (
                          <div className="font-mono font-bold text-[11px] tabular-nums">
                            <span className={getParColorClass(parSigned.turunAgt)}>
                              {formatSignedCount(parSigned.turunAgt)} Agt
                            </span>
                            <span className="text-slate-400"> · </span>
                            <span className={getParColorClass(parSigned.turunOs)}>
                              {formatSignedRupiah(parSigned.turunOs)}
                            </span>
                          </div>
                        )}
                      </div>
                    </div>

                    <div className="rounded-lg border border-teal-200/90 bg-white p-3 space-y-2 text-xs">
                      <div className="text-[11px] font-extrabold text-[#004d4d]">
                        Net Estimasi PAR
                      </div>
                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                        <div className="rounded-lg bg-slate-50/80 px-3 py-2 border border-slate-200/70 flex items-center justify-between gap-2">
                          <span className="text-[11px] font-semibold text-slate-600">
                            Net Anggota PAR
                          </span>
                          <span
                            className={`font-mono font-extrabold tabular-nums ${getParColorClass(
                              netParAgt
                            )}`}
                          >
                            {formatSignedCount(netParAgt)}
                          </span>
                        </div>
                        <div className="rounded-lg bg-slate-50/80 px-3 py-2 border border-slate-200/70 flex items-center justify-between gap-2">
                          <span className="text-[11px] font-semibold text-slate-600">
                            Net Outstanding PAR (Rp)
                          </span>
                          <span
                            className={`font-mono font-extrabold tabular-nums ${getParColorClass(
                              netParOs
                            )}`}
                          >
                            {formatSignedRupiah(netParOs)}
                          </span>
                        </div>
                      </div>
                    </div>

                    <div className="bg-white rounded-lg p-3 border border-slate-200/80 text-xs">
                      <div className="text-[11px] font-semibold text-slate-500">
                        Keterangan / Rencana Mencapai Target
                      </div>
                      <div className="text-slate-800 mt-1 whitespace-pre-line leading-relaxed">
                        {item.rencanaTarget || '-'}
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      )}

      {/* TABEL LAPORAN TARGET KESELURUHAN (MANAJER / MSA / FSA & READ-ONLY TAMU) */}
      {targetPageTab === 'laporan' && (effectiveIsManager || effectiveReadOnly) && (
        <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-4">
          <div className="space-y-3">
            {/* Baris 1: Judul, Kotak Pencarian & Tombol Aksi */}
            <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
              <div className="flex items-start gap-2.5 min-w-0">
                <div className="w-9 h-9 rounded-xl bg-[#eaf6f7] text-[#0f5c63] flex items-center justify-center shrink-0">
                  <Users className="w-4 h-4" />
                </div>
                <div className="min-w-0">
                  <h2 className="text-sm sm:text-base font-extrabold text-slate-900 leading-snug">
                    Laporan Target Staf —{' '}
                    {effectiveReadOnly ? 'Mode Hanya Lihat' : 'Akun Manajer'} (
                    {managerSentTargets.length})
                  </h2>
                  <p className="text-[11px] text-slate-500 mt-0.5 leading-snug">
                    {activeFilterSummaryLabel}
                  </p>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <div className="relative w-full sm:w-64">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={managerSearch}
                    onChange={(e) => {
                      setManagerSearch(e.target.value);
                      setExpandedTargetIds({});
                    }}
                    placeholder="Cari nama staf / anggota / center..."
                    className="w-full text-xs pl-9 pr-8 py-2 rounded-xl border border-slate-200 focus:border-[#0f5c63] outline-none min-h-[38px]"
                  />
                  {managerSearch && (
                    <button
                      type="button"
                      onClick={() => {
                        setManagerSearch('');
                        setExpandedTargetIds({});
                      }}
                      aria-label="Hapus pencarian"
                      className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  )}
                </div>

                {managerSentTargets.length > 0 && (
                  <div className="inline-flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        const allOpen: Record<string, boolean> = {};
                        managerSentTargets.forEach((t) => {
                          allOpen[t.id] = true;
                        });
                        setExpandedTargetIds(allOpen);
                      }}
                      className="inline-flex items-center gap-1 text-xs font-bold px-2.5 py-2 rounded-xl bg-teal-50 hover:bg-teal-100 text-[#0f5c63] border border-teal-200 transition-colors cursor-pointer min-h-[38px] whitespace-nowrap"
                      title="Buka rincian semua baris staf"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Buka Semua</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        const allClosed: Record<string, boolean> = {};
                        managerSentTargets.forEach((t) => {
                          allClosed[t.id] = false;
                        });
                        setExpandedTargetIds(allClosed);
                      }}
                      className="inline-flex items-center gap-1 text-xs font-bold px-2.5 py-2 rounded-xl bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 transition-colors cursor-pointer min-h-[38px] whitespace-nowrap"
                      title="Tutup rincian semua baris staf"
                    >
                      <Minus className="w-3.5 h-3.5" />
                      <span>Tutup Semua</span>
                    </button>
                  </div>
                )}

                {!readOnly && staffTargets.length > 0 && !confirmClearAll && (
                  <button
                    type="button"
                    onClick={() => setConfirmClearAll(true)}
                    className="inline-flex items-center gap-1.5 text-xs font-bold px-3 py-2 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 transition-colors cursor-pointer min-h-[38px] whitespace-nowrap"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    <span>Hapus Data Target</span>
                  </button>
                )}
              </div>
            </div>

            {/* Baris 2: Pilihan Pos Minggu (Minggu ke-1 s.d. ke-5 + Semua Minggu) & Filter Hari Kerja Senin–Jumat */}
            <div className="pt-3 border-t border-slate-100 flex flex-col xl:flex-row xl:items-center justify-between gap-2.5">
              {/* Pilihan Pos Minggu */}
              <div
                role="tablist"
                aria-label="Filter Pos Minggu Laporan Target"
                className="flex items-center gap-1 p-1 rounded-xl bg-slate-100 border border-slate-200/80 overflow-x-auto max-w-full"
              >
                <button
                  type="button"
                  role="tab"
                  aria-selected={
                    selectedWeekFilter === 'ALL' && datePresetFilter === 'ALL'
                  }
                  onClick={() => {
                    setSelectedWeekFilter('ALL');
                    setDatePresetFilter('ALL');
                    setCustomFilterDate('');
                    setExpandedTargetIds({});
                  }}
                  className={`px-3 py-1.5 rounded-lg text-[11px] sm:text-xs font-bold transition-all whitespace-nowrap shrink-0 cursor-pointer min-h-[36px] ${
                    selectedWeekFilter === 'ALL' && datePresetFilter === 'ALL'
                      ? 'bg-[#0f5c63] text-white shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-white/70'
                  }`}
                >
                  <span>Semua Minggu</span>
                  <span
                    className={`ml-1 font-mono tabular-nums text-[10px] ${
                      selectedWeekFilter === 'ALL' && datePresetFilter === 'ALL'
                        ? 'text-teal-200'
                        : 'text-slate-400'
                    }`}
                  >
                    ({allWeeklySentTargets.length})
                  </span>
                </button>

                {TARGET_WEEK_SLOTS.map((slot) => {
                  const isActive =
                    selectedWeekFilter === slot && datePresetFilter === 'ALL';
                  const count = weekSlotCounts[slot] || 0;
                  return (
                    <button
                      key={slot}
                      type="button"
                      role="tab"
                      aria-selected={isActive}
                      title={formatWeekSlotLabel(slot)}
                      onClick={() => {
                        setSelectedWeekFilter(slot);
                        setDatePresetFilter('ALL');
                        setCustomFilterDate('');
                        setExpandedTargetIds({});
                      }}
                      className={`px-2.5 sm:px-3 py-1.5 rounded-lg text-[11px] sm:text-xs font-bold transition-all whitespace-nowrap shrink-0 cursor-pointer min-h-[36px] ${
                        isActive
                          ? 'bg-[#0f5c63] text-white shadow-2xs'
                          : 'text-slate-600 hover:text-slate-900 hover:bg-white/70'
                      }`}
                    >
                      <span className="sm:hidden">Mgg {slot}</span>
                      <span className="hidden sm:inline">Minggu ke-{slot}</span>
                      {count > 0 && (
                        <span
                          className={`ml-1 font-mono tabular-nums text-[10px] ${
                            isActive ? 'text-teal-200' : 'text-slate-400'
                          }`}
                        >
                          ({count})
                        </span>
                      )}
                    </button>
                  );
                })}
              </div>

              {/* Filter Rentang Hari Kerja Senin–Jumat (Minggu Ini, Minggu Lalu, atau Tanggal Bebas) */}
              <div className="flex flex-wrap items-center gap-2">
                <div
                  role="group"
                  aria-label="Filter rentang hari kerja Senin sampai Jumat"
                  className="inline-flex items-center gap-1 p-1 rounded-xl bg-slate-100 border border-slate-200/80 overflow-x-auto max-w-full"
                >
                  <button
                    type="button"
                    aria-pressed={datePresetFilter === 'THIS_WEEK'}
                    title={`Minggu Ini (Senin–Jumat): ${weeklyCalendarMeta.thisWeekRange.rangeLabel}`}
                    onClick={() => {
                      const next =
                        datePresetFilter === 'THIS_WEEK' ? 'ALL' : 'THIS_WEEK';
                      setDatePresetFilter(next);
                      setCustomFilterDate('');
                      if (next !== 'ALL') setSelectedWeekFilter('ALL');
                      setExpandedTargetIds({});
                    }}
                    className={`inline-flex items-center gap-1.5 px-2.5 sm:px-3 py-1.5 rounded-lg text-[11px] font-bold transition-all whitespace-nowrap shrink-0 cursor-pointer min-h-[36px] ${
                      datePresetFilter === 'THIS_WEEK'
                        ? 'bg-[#0f5c63] text-white shadow-2xs'
                        : 'text-slate-600 hover:text-slate-900 hover:bg-white/70'
                    }`}
                  >
                    <Calendar className="w-3.5 h-3.5 shrink-0" />
                    <span>Minggu Ini (Sen–Jum)</span>
                  </button>
                  <button
                    type="button"
                    aria-pressed={datePresetFilter === 'LAST_WEEK'}
                    title={`Minggu Lalu (Senin–Jumat): ${weeklyCalendarMeta.lastWeekRange.rangeLabel}`}
                    onClick={() => {
                      const next =
                        datePresetFilter === 'LAST_WEEK' ? 'ALL' : 'LAST_WEEK';
                      setDatePresetFilter(next);
                      setCustomFilterDate('');
                      if (next !== 'ALL') setSelectedWeekFilter('ALL');
                      setExpandedTargetIds({});
                    }}
                    className={`px-2.5 sm:px-3 py-1.5 rounded-lg text-[11px] font-bold transition-all whitespace-nowrap shrink-0 cursor-pointer min-h-[36px] ${
                      datePresetFilter === 'LAST_WEEK'
                        ? 'bg-[#0f5c63] text-white shadow-2xs'
                        : 'text-slate-600 hover:text-slate-900 hover:bg-white/70'
                    }`}
                  >
                    Minggu Lalu (Sen–Jum)
                  </button>
                </div>

                {/* Filter Rentang Minggu Senin–Jumat Berdasarkan Tanggal */}
                <div className="inline-flex items-center gap-1.5">
                  <input
                    type="date"
                    aria-label="Filter rentang minggu Senin sampai Jumat berdasarkan tanggal"
                    title="Pilih tanggal untuk menyaring rentang hari kerja Senin–Jumat pada minggu tersebut"
                    value={customFilterDate}
                    onChange={(e) => {
                      const val = e.target.value;
                      setCustomFilterDate(val);
                      if (isValidIsoDateString(val)) {
                        setDatePresetFilter('CUSTOM_DATE');
                        setSelectedWeekFilter('ALL');
                      } else if (datePresetFilter === 'CUSTOM_DATE') {
                        setDatePresetFilter('ALL');
                      }
                      setExpandedTargetIds({});
                    }}
                    className={`text-[11px] font-mono font-semibold px-2.5 py-1.5 rounded-xl border bg-white outline-none transition-colors min-h-[38px] ${
                      datePresetFilter === 'CUSTOM_DATE' && customFilterRange
                        ? 'border-[#0f5c63] text-[#0f5c63] ring-1 ring-teal-600/20'
                        : 'border-slate-200 text-slate-600 hover:border-slate-300 focus:border-[#0f5c63]'
                    }`}
                  />
                </div>

                {(selectedWeekFilter !== 'ALL' ||
                  datePresetFilter !== 'ALL') && (
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedWeekFilter('ALL');
                      setDatePresetFilter('ALL');
                      setCustomFilterDate('');
                      setExpandedTargetIds({});
                    }}
                    className="text-[11px] font-bold text-[#0f5c63] hover:text-[#0b474d] underline underline-offset-2 whitespace-nowrap cursor-pointer"
                  >
                    Reset Filter
                  </button>
                )}
              </div>
            </div>
          </div>

          {!readOnly && confirmClearAll && (
            <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 flex flex-wrap items-center justify-between gap-2 text-xs">
              <span className="font-semibold text-rose-900">
                Hapus seluruh data target staf di halaman ini? (Data Excel/CSV
                di Pengaturan tidak akan terpengaruh.)
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    setConfirmClearAll(false);
                    void onClearAllTargets();
                  }}
                  className="px-3 py-1.5 rounded-lg bg-rose-700 hover:bg-rose-800 text-white font-bold cursor-pointer"
                >
                  Ya, Hapus Semua
                </button>
                <button
                  type="button"
                  onClick={() => setConfirmClearAll(false)}
                  className="px-3 py-1.5 rounded-lg bg-white border border-slate-300 text-slate-700 font-bold hover:bg-slate-50 cursor-pointer"
                >
                  Batal
                </button>
              </div>
            </div>
          )}

          <TableFullscreenWrapper
            tableId="lainlain_rekap_inputan"
            defaultSheet="BULANAN"
            defaultStartCol="A"
            defaultEndCol="L"
            builtinColumns={[
              { key: 'namaStaf', defaultLabel: 'Nama Staf' },
              { key: 'am', defaultLabel: 'AM' },
              { key: 'ak', defaultLabel: 'AK' },
              { key: 'net', defaultLabel: 'Net' },
              { key: 'monitoring', defaultLabel: 'Monitoring' },
              { key: 'jmlTpk', defaultLabel: 'Jml TPK' },
              { key: 'nominalTpk', defaultLabel: 'Nominal TPK (Rp)' },
              { key: 'estimasiNaikPar', defaultLabel: 'Estimasi Naik PAR' },
              { key: 'estimasiTurunPar', defaultLabel: 'Estimasi Turun PAR' },
              { key: 'netEstimasiPar', defaultLabel: 'Net Estimasi PAR' },
              { key: 'keterangan', defaultLabel: 'Keterangan / Rencana' },
            ]}
            title="Rekap Inputan Rencana & Target Staf"
            subtitle={`${managerSentTargets.length} laporan · ${activeFilterSummaryLabel}`}
            maxHeightClass="max-h-[560px]"
          >
            <table className="w-full min-w-[1320px] text-left border-collapse text-xs">
              <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
                <tr>
                  <th
                    className="py-2.5 px-1.5 w-[38px] min-w-[38px] max-w-[38px] text-center font-bold whitespace-nowrap sticky left-0 z-30 bg-[#0f5c63] border-r border-white/10"
                    aria-label="Toggle rincian baris"
                  />
                  <th className="py-2.5 px-2.5 font-bold whitespace-nowrap sticky left-[38px] z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark">
                    {getCustomHeader('lainlain_rekap_inputan', 'namaStaf', 'Nama Staf')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'am', 'AM')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'ak', 'AK')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'net', 'Net')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'monitoring', 'Monitoring')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'jmlTpk', 'Jml TPK')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'nominalTpk', 'Nominal TPK (Rp)')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'estimasiNaikPar', 'Estimasi Naik PAR')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'estimasiTurunPar', 'Estimasi Turun PAR')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'netEstimasiPar', 'Net Estimasi PAR')}
                  </th>
                  <th className="py-2.5 px-2.5 font-bold min-w-[180px] max-w-[240px] whitespace-nowrap">
                    {getCustomHeader('lainlain_rekap_inputan', 'keterangan', 'Keterangan / Rencana')}
                  </th>
                  {!readOnly && (
                    <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                      Aksi
                    </th>
                  )}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-slate-700">
                {managerSentTargets.length === 0 ? (
                  <tr>
                    <td
                      colSpan={readOnly ? 12 : 13}
                      className="py-10 px-4 text-center text-slate-500"
                    >
                      <div className="space-y-2">
                        <div>
                          {allWeeklySentTargets.length === 0
                            ? 'Belum ada data target yang masuk dari staf.'
                            : selectedWeekFilter !== 'ALL'
                            ? `Belum ada data target staf pada ${formatWeekSlotLabel(selectedWeekFilter)}.`
                            : datePresetFilter === 'THIS_WEEK'
                            ? `Belum ada data target staf pada Minggu Ini (${weeklyCalendarMeta.thisWeekRange.rangeLabel}).`
                            : datePresetFilter === 'LAST_WEEK'
                            ? `Belum ada data target staf pada Minggu Lalu (${weeklyCalendarMeta.lastWeekRange.rangeLabel}).`
                            : datePresetFilter === 'CUSTOM_DATE' &&
                              customFilterRange
                            ? `Belum ada data target staf pada rentang Senin–Jumat (${customFilterRange.rangeLabel}).`
                            : 'Tidak ada data target staf yang cocok dengan pencarian.'}
                        </div>
                        {allWeeklySentTargets.length > 0 &&
                          (selectedWeekFilter !== 'ALL' ||
                            datePresetFilter !== 'ALL' ||
                            managerSearch.trim() !== '') && (
                            <button
                              type="button"
                              onClick={() => {
                                setSelectedWeekFilter('ALL');
                                setDatePresetFilter('ALL');
                                setCustomFilterDate('');
                                setManagerSearch('');
                                setExpandedTargetIds({});
                              }}
                              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-teal-50 hover:bg-teal-100 border border-teal-200 text-[#0f5c63] text-xs font-bold cursor-pointer transition-colors"
                            >
                              Tampilkan Semua Minggu ({allWeeklySentTargets.length})
                            </button>
                          )}
                      </div>
                    </td>
                  </tr>
                ) : (
                  managerSentTargets.map((item) => {
                    const amVal = parseTargetNumber(item.am);
                    const akVal = parseTargetNumber(item.ak);
                    const netVal = amVal - akVal;
                    const monVal = parseTargetNumber(item.monitoring);
                    const tpkVal = parseTargetNumber(item.tpk);
                    const tpkOsVal = parseTargetNumber(item.tpkOs);
                    const naikSummary = getParSideSummary(
                      item.parNaikItems,
                      item.parNaikAgt,
                      item.parNaikOs
                    );
                    const turunSummary = getParSideSummary(
                      item.parTurunItems,
                      item.parTurunAgt,
                      item.parTurunOs
                    );
                    const parSigned = computeSignedParMetrics(
                      naikSummary,
                      turunSummary
                    );
                    const netParAgt = parSigned.netParAgt;
                    const netParOs = parSigned.netParOs;
                    const isConfirmingMgr =
                      confirmDeleteId === `mgr_${item.id}`;

                    const q = managerSearch.trim().toLowerCase();
                    const hasMemberOrCenterSearchMatch =
                      Boolean(q) &&
                      ((item.parNaikItems || []).some(
                        (e) =>
                          (e.namaAnggota || '').toLowerCase().includes(q) ||
                          (e.center || '').toLowerCase().includes(q) ||
                          formatCtrLabel(e.center).toLowerCase().includes(q) ||
                          (e.keterangan || '').toLowerCase().includes(q)
                      ) ||
                        (item.parTurunItems || []).some(
                          (e) =>
                            (e.namaAnggota || '').toLowerCase().includes(q) ||
                            (e.center || '').toLowerCase().includes(q) ||
                            formatCtrLabel(e.center).toLowerCase().includes(q) ||
                            (e.keterangan || '').toLowerCase().includes(q)
                        ));

                    const isExpanded =
                      expandedTargetIds[item.id] !== undefined
                        ? expandedTargetIds[item.id]
                        : hasMemberOrCenterSearchMatch;

                    const toggleRowExpand = () => {
                      setExpandedTargetIds((prev) => ({
                        ...prev,
                        [item.id]: !isExpanded,
                      }));
                    };

                    return (
                      <Fragment key={`mgr_${item.id}`}>
                        <tr
                          onClick={toggleRowExpand}
                          className={`group transition-colors align-middle cursor-pointer ${
                            isExpanded
                              ? 'bg-teal-50/50 hover:bg-teal-50/70'
                              : 'hover:bg-slate-50/80'
                          }`}
                        >
                          <td
                            className={`py-2 px-1.5 text-center whitespace-nowrap w-[38px] min-w-[38px] max-w-[38px] sticky left-0 z-10 border-r border-slate-100 ${
                              isExpanded
                                ? 'bg-teal-50'
                                : 'bg-white group-hover:bg-slate-50'
                            }`}
                          >
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                toggleRowExpand();
                              }}
                              aria-expanded={isExpanded}
                              aria-label={
                                isExpanded
                                  ? `Tutup rincian ${item.staffName}`
                                  : `Buka rincian ${item.staffName}`
                              }
                              className={`w-6 h-6 rounded border inline-flex items-center justify-center transition-colors cursor-pointer ${
                                isExpanded
                                  ? 'bg-[#0f5c63] border-[#0f5c63] text-white'
                                  : 'bg-white border-slate-300 text-slate-700 hover:border-[#0f5c63] hover:text-[#0f5c63]'
                              }`}
                            >
                              {isExpanded ? (
                                <Minus className="w-3.5 h-3.5" />
                              ) : (
                                <Plus className="w-3.5 h-3.5" />
                              )}
                            </button>
                          </td>
                          <td
                            className={`py-2 px-2.5 whitespace-nowrap sticky left-[38px] z-10 border-r border-slate-200/80 sticky-col-shadow ${
                              isExpanded
                                ? 'bg-teal-50'
                                : 'bg-white group-hover:bg-slate-50'
                            }`}
                          >
                            <div className="flex flex-col leading-tight">
                              <span className="font-extrabold text-slate-900">
                                {item.staffName}
                              </span>
                              <span className="text-[10px] font-bold text-[#0f5c63] mt-0.5">
                                {formatWeekSlotLabel(getEffectiveWeekSlot(item))}
                              </span>
                              <TwoLineDateCell
                                value={
                                  item.targetDate ||
                                  item.sentAtLabel ||
                                  item.createdAtMs
                                }
                                align="left"
                                className="mt-0.5"
                                dayClassName="text-[10px] font-semibold text-slate-500"
                                dateClassName="text-[10px] text-slate-400"
                              />
                            </div>
                          </td>
                          <td className="py-2 px-2.5 text-right whitespace-nowrap font-mono tabular-nums font-bold text-slate-900">
                            {formatNumberID(amVal)}
                          </td>
                          <td className="py-2 px-2.5 text-right whitespace-nowrap font-mono tabular-nums font-bold text-slate-900">
                            {formatNumberID(akVal)}
                          </td>
                          <td
                            className={`py-2 px-2.5 text-right whitespace-nowrap font-mono tabular-nums font-extrabold ${
                              netVal > 0
                                ? 'text-teal-700'
                                : netVal < 0
                                ? 'text-rose-600'
                                : 'text-slate-700'
                            }`}
                          >
                            {netVal > 0
                              ? `+${formatNumberID(netVal)}`
                              : formatNumberID(netVal)}
                          </td>
                          <td className="py-2 px-2.5 text-right whitespace-nowrap font-mono tabular-nums font-bold text-slate-900">
                            {formatNumberID(monVal)}
                          </td>
                          <td className="py-2 px-2.5 text-right whitespace-nowrap font-mono tabular-nums font-bold text-[#0f5c63]">
                            {formatNumberID(tpkVal)}
                          </td>
                          <td className="py-2 px-2.5 text-right whitespace-nowrap font-mono tabular-nums font-bold text-[#0f5c63]">
                            {formatRupiah(tpkOsVal)}
                          </td>
                          <td className="py-2 px-2.5 whitespace-nowrap font-mono tabular-nums font-bold">
                            <span
                              className={getParColorClass(parSigned.naikAgt)}
                            >
                              {formatSignedCount(parSigned.naikAgt)} Agt
                            </span>
                            <span className="text-slate-400 font-normal">
                              {' '}
                              &amp;{' '}
                            </span>
                            <span
                              className={getParColorClass(parSigned.naikOs)}
                            >
                              {formatSignedRupiah(parSigned.naikOs)}
                            </span>
                          </td>
                          <td className="py-2 px-2.5 whitespace-nowrap font-mono tabular-nums font-bold">
                            <span
                              className={getParColorClass(parSigned.turunAgt)}
                            >
                              {formatSignedCount(parSigned.turunAgt)} Agt
                            </span>
                            <span className="text-slate-400 font-normal">
                              {' '}
                              &amp;{' '}
                            </span>
                            <span
                              className={getParColorClass(parSigned.turunOs)}
                            >
                              {formatSignedRupiah(parSigned.turunOs)}
                            </span>
                          </td>
                          <td className="py-2 px-2.5 text-right whitespace-nowrap font-mono tabular-nums font-extrabold">
                            <span className={getParColorClass(netParAgt)}>
                              {formatSignedCount(netParAgt)} Agt
                            </span>
                            <span className="text-slate-400 font-normal">
                              {' '}
                              &amp;{' '}
                            </span>
                            <span className={getParColorClass(netParOs)}>
                              {formatSignedRupiah(netParOs)}
                            </span>
                          </td>
                          <td className="py-2 px-2.5 text-slate-600 max-w-[240px]">
                            <div
                              className="truncate"
                              title={item.rencanaTarget || '-'}
                            >
                              {item.rencanaTarget || '-'}
                            </div>
                          </td>
                          {!readOnly && (
                            <td
                              className="py-2 px-2.5 text-center whitespace-nowrap"
                              onClick={(e) => e.stopPropagation()}
                            >
                              {!isConfirmingMgr ? (
                                <button
                                  type="button"
                                  onClick={() =>
                                    setConfirmDeleteId(`mgr_${item.id}`)
                                  }
                                  className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 font-bold text-[11px] transition-colors cursor-pointer"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                  <span>Hapus</span>
                                </button>
                              ) : (
                                <div className="inline-flex items-center gap-1">
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setConfirmDeleteId(null);
                                      void onDeleteTarget(item.id, 'manager');
                                    }}
                                    className="px-2 py-1 rounded bg-rose-700 text-white font-bold text-[11px] hover:bg-rose-800 cursor-pointer"
                                  >
                                    Ya
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => setConfirmDeleteId(null)}
                                    className="px-2 py-1 rounded bg-slate-100 text-slate-700 font-bold text-[11px] hover:bg-slate-200 cursor-pointer"
                                  >
                                    Batal
                                  </button>
                                </div>
                              )}
                            </td>
                          )}
                        </tr>

                        {isExpanded && (
                          <tr className="bg-slate-50/90">
                            <td
                              colSpan={readOnly ? 12 : 13}
                              className="p-3 sm:p-4 border-t border-teal-200/70"
                            >
                              <div className="grid grid-cols-1 lg:grid-cols-3 gap-3">
                                {/* Sub-daftar Estimasi Naik PAR */}
                                <div className="rounded-xl bg-white border border-slate-200 p-3 space-y-2">
                                  <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-slate-100">
                                    <span className="text-xs font-extrabold text-slate-900">
                                      Rincian Estimasi Naik PAR
                                    </span>
                                    <span className="text-[11px] font-mono font-bold tabular-nums text-rose-600">
                                      {formatSignedCount(parSigned.naikAgt)} Agt
                                      · {formatSignedRupiah(parSigned.naikOs)}
                                    </span>
                                  </div>

                                  {naikSummary.entries.length > 0 ? (
                                    <div className="space-y-1.5">
                                      {naikSummary.entries.map(
                                        (entry, eIdx) => {
                                          const entrySignedOs = Math.abs(
                                            parseTargetNumber(entry.outstanding)
                                          );
                                          return (
                                            <div
                                              key={`mgr_naik_sub_${item.id}_${eIdx}`}
                                              className="rounded-lg bg-slate-50/80 border border-slate-200/80 px-2.5 py-2 text-[11px] space-y-0.5"
                                            >
                                              <div className="flex items-center justify-between gap-2">
                                                <span className="font-bold text-slate-900">
                                                  {entry.namaAnggota || '-'}
                                                </span>
                                                <span className="font-mono font-bold tabular-nums text-rose-600 whitespace-nowrap">
                                                  {formatSignedRupiah(
                                                    entrySignedOs
                                                  )}
                                                </span>
                                              </div>
                                              <div className="text-[11px] font-mono font-medium text-slate-500">
                                                {formatCtrLabel(entry.center)}
                                              </div>
                                              {entry.keterangan && (
                                                <div className="text-slate-600 leading-snug pt-0.5">
                                                  Alasan: {entry.keterangan}
                                                </div>
                                              )}
                                            </div>
                                          );
                                        }
                                      )}
                                    </div>
                                  ) : (
                                    <div className="text-[11px] text-slate-500 py-1">
                                      {parSigned.naikAgt > 0 ||
                                      parSigned.naikOs > 0
                                        ? `Ringkasan Naik PAR: ${formatSignedCount(
                                            parSigned.naikAgt
                                          )} Agt · ${formatSignedRupiah(
                                            parSigned.naikOs
                                          )}`
                                        : 'Tidak ada rincian estimasi kenaikan PAR.'}
                                    </div>
                                  )}

                                  <div className="pt-1.5 border-t border-slate-100 flex items-center justify-between text-[11px] font-bold">
                                    <span className="text-slate-600">
                                      Total Naik PAR
                                    </span>
                                    <span className="font-mono tabular-nums text-rose-600">
                                      {formatSignedCount(parSigned.naikAgt)} Agt
                                      · {formatSignedRupiah(parSigned.naikOs)}
                                    </span>
                                  </div>
                                </div>

                                {/* Sub-daftar Estimasi Turun PAR */}
                                <div className="rounded-xl bg-white border border-slate-200 p-3 space-y-2">
                                  <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-slate-100">
                                    <span className="text-xs font-extrabold text-slate-900">
                                      Rincian Estimasi Turun PAR
                                    </span>
                                    <span className="text-[11px] font-mono font-bold tabular-nums text-emerald-700">
                                      {formatSignedCount(parSigned.turunAgt)}{' '}
                                      Agt ·{' '}
                                      {formatSignedRupiah(parSigned.turunOs)}
                                    </span>
                                  </div>

                                  {turunSummary.entries.length > 0 ? (
                                    <div className="space-y-1.5">
                                      {turunSummary.entries.map(
                                        (entry, eIdx) => {
                                          const entrySignedOs = -Math.abs(
                                            parseTargetNumber(entry.outstanding)
                                          );
                                          return (
                                            <div
                                              key={`mgr_turun_sub_${item.id}_${eIdx}`}
                                              className="rounded-lg bg-slate-50/80 border border-slate-200/80 px-2.5 py-2 text-[11px] space-y-0.5"
                                            >
                                              <div className="flex items-center justify-between gap-2">
                                                <span className="font-bold text-slate-900">
                                                  {entry.namaAnggota || '-'}
                                                </span>
                                                <span className="font-mono font-bold tabular-nums text-emerald-700 whitespace-nowrap">
                                                  {formatSignedRupiah(
                                                    entrySignedOs
                                                  )}
                                                </span>
                                              </div>
                                              <div className="text-[11px] font-mono font-medium text-slate-500">
                                                {formatCtrLabel(entry.center)}
                                              </div>
                                              {entry.keterangan && (
                                                <div className="text-slate-600 leading-snug pt-0.5">
                                                  Rencana: {entry.keterangan}
                                                </div>
                                              )}
                                            </div>
                                          );
                                        }
                                      )}
                                    </div>
                                  ) : (
                                    <div className="text-[11px] text-slate-500 py-1">
                                      {parSigned.turunAgt < 0 ||
                                      parSigned.turunOs < 0
                                        ? `Ringkasan Turun PAR: ${formatSignedCount(
                                            parSigned.turunAgt
                                          )} Agt · ${formatSignedRupiah(
                                            parSigned.turunOs
                                          )}`
                                        : 'Tidak ada rincian estimasi penurunan PAR.'}
                                    </div>
                                  )}

                                  <div className="pt-1.5 border-t border-slate-100 flex items-center justify-between text-[11px] font-bold">
                                    <span className="text-slate-600">
                                      Total Turun PAR
                                    </span>
                                    <span className="font-mono tabular-nums text-emerald-700">
                                      {formatSignedCount(parSigned.turunAgt)}{' '}
                                      Agt ·{' '}
                                      {formatSignedRupiah(parSigned.turunOs)}
                                    </span>
                                  </div>
                                </div>

                                {/* Keterangan / Rencana Lengkap Staf */}
                                <div className="rounded-xl bg-white border border-slate-200 p-3 flex flex-col justify-between gap-2">
                                  <div className="space-y-1.5">
                                    <div className="text-xs font-extrabold text-slate-900 pb-1.5 border-b border-slate-100">
                                      Keterangan / Rencana Lengkap Staf
                                    </div>
                                    <div className="text-xs text-slate-800 whitespace-pre-line leading-relaxed break-words">
                                      {item.rencanaTarget || '-'}
                                    </div>
                                  </div>
                                  <div className="pt-2 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
                                    <span>
                                      <strong className="text-[#0f5c63]">
                                        {formatWeekSlotLabel(
                                          getEffectiveWeekSlot(item)
                                        )}
                                      </strong>{' '}
                                      · Tanggal:{' '}
                                      <strong className="text-slate-700 font-semibold">
                                        {getEffectiveTargetDateDisplay(item)}
                                      </strong>
                                    </span>
                                    <span
                                      className={`font-mono font-extrabold ${getParColorClass(
                                        netParOs
                                      )}`}
                                    >
                                      Net PAR: {formatSignedCount(netParAgt)}{' '}
                                      Agt · {formatSignedRupiah(netParOs)}
                                    </span>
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
              {managerSentTargets.length > 0 && (
                <tfoot className="bg-[#08383d] text-white font-extrabold border-t-2 border-cyan-700 sticky bottom-0 z-20">
                  <tr>
                    <td
                      colSpan={2}
                      className="py-2.5 px-2.5 text-left whitespace-nowrap sticky left-0 z-30 bg-[#08383d] border-r border-cyan-800/70 sticky-col-shadow-dark"
                    >
                      {selectedWeekFilter !== 'ALL'
                        ? `TOTAL Mgg ${selectedWeekFilter} (${managerSentTargets.length})`
                        : datePresetFilter === 'THIS_WEEK'
                        ? `TOTAL Minggu Ini (${managerSentTargets.length})`
                        : datePresetFilter === 'LAST_WEEK'
                        ? `TOTAL Minggu Lalu (${managerSentTargets.length})`
                        : datePresetFilter === 'CUSTOM_DATE' &&
                          customFilterRange
                        ? `TOTAL Sen–Jum (${managerSentTargets.length})`
                        : `TOTAL (${managerSentTargets.length})`}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap font-mono tabular-nums">
                      {formatNumberID(managerTotals.am)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap font-mono tabular-nums">
                      {formatNumberID(managerTotals.ak)}
                    </td>
                    <td
                      className={`py-2.5 px-2.5 text-right whitespace-nowrap font-mono tabular-nums ${
                        managerTotals.net > 0
                          ? 'text-teal-300'
                          : managerTotals.net < 0
                          ? 'text-rose-300'
                          : 'text-white'
                      }`}
                    >
                      {managerTotals.net > 0
                        ? `+${formatNumberID(managerTotals.net)}`
                        : formatNumberID(managerTotals.net)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap font-mono tabular-nums">
                      {formatNumberID(managerTotals.monitoring)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap font-mono tabular-nums text-teal-300">
                      {formatNumberID(managerTotals.tpk)}
                    </td>
                    <td className="py-2.5 px-2.5 text-right whitespace-nowrap font-mono tabular-nums text-teal-300">
                      {formatRupiah(managerTotals.tpkOs)}
                    </td>
                    <td className="py-2.5 px-2.5 font-mono tabular-nums whitespace-nowrap">
                      <span
                        className={getParColorClass(
                          managerTotals.parNaikAgt,
                          true
                        )}
                      >
                        {formatSignedCount(managerTotals.parNaikAgt)} Agt
                      </span>
                      <span className="text-cyan-300/70 font-normal">
                        {' '}
                        &amp;{' '}
                      </span>
                      <span
                        className={getParColorClass(
                          managerTotals.parNaikOs,
                          true
                        )}
                      >
                        {formatSignedRupiah(managerTotals.parNaikOs)}
                      </span>
                    </td>
                    <td className="py-2.5 px-2.5 font-mono tabular-nums whitespace-nowrap">
                      <span
                        className={getParColorClass(
                          managerTotals.parTurunAgt,
                          true
                        )}
                      >
                        {formatSignedCount(managerTotals.parTurunAgt)} Agt
                      </span>
                      <span className="text-cyan-300/70 font-normal">
                        {' '}
                        &amp;{' '}
                      </span>
                      <span
                        className={getParColorClass(
                          managerTotals.parTurunOs,
                          true
                        )}
                      >
                        {formatSignedRupiah(managerTotals.parTurunOs)}
                      </span>
                    </td>
                    <td className="py-2.5 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                      <span
                        className={getParColorClass(
                          managerTotals.netParAgt,
                          true
                        )}
                      >
                        {formatSignedCount(managerTotals.netParAgt)} Agt
                      </span>
                      <span className="text-cyan-300/70 font-normal">
                        {' '}
                        &amp;{' '}
                      </span>
                      <span
                        className={getParColorClass(
                          managerTotals.netParOs,
                          true
                        )}
                      >
                        {formatSignedRupiah(managerTotals.netParOs)}
                      </span>
                    </td>
                    <td className="py-2.5 px-2.5 text-cyan-200">—</td>
                    {!readOnly && (
                      <td className="py-2.5 px-2.5 text-center text-cyan-200">
                        —
                      </td>
                    )}
                  </tr>
                </tfoot>
              )}
            </table>
          </TableFullscreenWrapper>

          {/* Ringkasan Total Keseluruhan Khusus Manajer (Akumulasi Utuh Minggu ke-1 s.d. Minggu ke-5) */}
          <div className="rounded-xl border border-teal-200 bg-[#eaf6f7] p-4 space-y-3">
            <div className="flex flex-col sm:flex-row sm:items-baseline justify-between gap-1">
              <div className="text-xs sm:text-sm font-extrabold text-[#0f5c63]">
                Jumlah &amp; Total Hasil Keseluruhan Cabang
              </div>
              <div className="text-[11px] text-slate-600 font-medium tabular-nums">
                Akumulasi Minggu ke-1 s.d. Minggu ke-5 ·{' '}
                {allWeeklySentTargets.length} laporan ·{' '}
                {uniqueOverallStaffCount} staf
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 text-[11px] text-slate-600 tabular-nums border-b border-teal-200/70 pb-2.5">
              {TARGET_WEEK_SLOTS.map((slot, idx) => (
                <Fragment key={`overall_w_${slot}`}>
                  {idx > 0 && (
                    <span className="text-teal-300" aria-hidden="true">
                      ·
                    </span>
                  )}
                  <span>
                    Mgg {slot}:{' '}
                    <strong className="font-mono text-[#0f5c63]">
                      {weekSlotCounts[slot] || 0}
                    </strong>
                  </span>
                </Fragment>
              ))}
            </div>

            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5 text-xs">
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Anggota Masuk
                </div>
                <div className="text-base font-extrabold font-mono tabular-nums text-slate-900 mt-0.5">
                  {formatNumberID(branchOverallTotals.am)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Anggota Keluar
                </div>
                <div className="text-base font-extrabold font-mono tabular-nums text-slate-900 mt-0.5">
                  {formatNumberID(branchOverallTotals.ak)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Net Anggota
                </div>
                <div
                  className={`text-base font-extrabold font-mono tabular-nums mt-0.5 ${
                    branchOverallTotals.net > 0
                      ? 'text-teal-700'
                      : branchOverallTotals.net < 0
                      ? 'text-rose-600'
                      : 'text-slate-900'
                  }`}
                >
                  {branchOverallTotals.net > 0
                    ? `+${formatNumberID(branchOverallTotals.net)}`
                    : formatNumberID(branchOverallTotals.net)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Monitoring
                </div>
                <div className="text-base font-extrabold font-mono tabular-nums text-slate-900 mt-0.5">
                  {formatNumberID(branchOverallTotals.monitoring)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Jumlah TPK
                </div>
                <div className="text-base font-extrabold font-mono tabular-nums text-[#0f5c63] mt-0.5">
                  {formatNumberID(branchOverallTotals.tpk)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Nominal TPK
                </div>
                <div className="text-base font-extrabold font-mono tabular-nums text-[#0f5c63] mt-0.5">
                  {formatRupiah(branchOverallTotals.tpkOs)}
                </div>
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 text-xs">
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Estimasi Naik PAR
                </div>
                <div className="text-sm font-extrabold font-mono tabular-nums mt-0.5">
                  <span
                    className={getParColorClass(branchOverallTotals.parNaikAgt)}
                  >
                    {formatSignedCount(branchOverallTotals.parNaikAgt)} Agt
                  </span>
                  <span className="text-slate-400"> · </span>
                  <span
                    className={getParColorClass(branchOverallTotals.parNaikOs)}
                  >
                    {formatSignedRupiah(branchOverallTotals.parNaikOs)}
                  </span>
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Estimasi Turun PAR
                </div>
                <div className="text-sm font-extrabold font-mono tabular-nums mt-0.5">
                  <span
                    className={getParColorClass(branchOverallTotals.parTurunAgt)}
                  >
                    {formatSignedCount(branchOverallTotals.parTurunAgt)} Agt
                  </span>
                  <span className="text-slate-400"> · </span>
                  <span
                    className={getParColorClass(branchOverallTotals.parTurunOs)}
                  >
                    {formatSignedRupiah(branchOverallTotals.parTurunOs)}
                  </span>
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Net Anggota PAR
                </div>
                <div
                  className={`text-base font-extrabold font-mono tabular-nums mt-0.5 ${getParColorClass(
                    branchOverallTotals.netParAgt
                  )}`}
                >
                  {formatSignedCount(branchOverallTotals.netParAgt)}
                </div>
              </div>
              <div className="bg-white rounded-lg p-3 border border-teal-200/70">
                <div className="text-[11px] font-semibold text-slate-500">
                  Total Net Outstanding PAR
                </div>
                <div
                  className={`text-base font-extrabold font-mono tabular-nums mt-0.5 ${getParColorClass(
                    branchOverallTotals.netParOs
                  )}`}
                >
                  {formatSignedRupiah(branchOverallTotals.netParOs)}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}

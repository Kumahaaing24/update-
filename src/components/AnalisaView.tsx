import { useEffect, useMemo, useState } from 'react';
import {
  AlertOctagon,
  AlertTriangle,
  Award,
  CalendarClock,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  ClipboardCheck,
  Copy,
  FileSearch2,
  Layers,
  Lock,
  Quote,
  ShieldAlert,
  ShieldCheck,
  Target,
  TrendingDown,
  TrendingUp,
  UserCheck,
  Users,
  Zap,
} from 'lucide-react';
import type {
  AdmChecklistMap,
  ExcelSheetsMap,
  ManagerAssignedTarget,
  MonitoringColumnsConfig,
  ParColumnsConfig,
  ParThresholdsConfig,
  RekapSheetConfig,
  StaffTargetReport,
  UserProfile,
  ViewId,
} from '../types/branch';
import {
  computeBranchAnalysis,
  type PortfolioHealthStatus,
} from '../utils/branchAnalyticsEngine';
import { createGlobalStaffSessionFilter } from '../utils/excelParser';
import { formatNumberID, formatRupiah } from '../utils/formatters';
import { WeeklyParTrafficChart } from './WeeklyParTrafficChart';

interface AnalisaViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  admChecklist: AdmChecklistMap;
  bulananConfig?: Partial<RekapSheetConfig> | null;
  parColumns?: Partial<ParColumnsConfig> | null;
  monitoringColumns?: Partial<MonitoringColumnsConfig> | null;
  parThresholds?: Partial<ParThresholdsConfig> | null;
  staffTargets: StaffTargetReport[];
  managerAssignedTargets?: ManagerAssignedTarget[];
  isReadOnlyGuest?: boolean;
  onNavigate?: (view: ViewId) => void;
  onShowToast?: (
    title: string,
    message: string,
    type?: 'success' | 'warning' | 'error' | 'info'
  ) => void;
}

function formatPct(val: number): string {
  const safe = Number.isFinite(val) ? val : 0;
  return `${safe.toFixed(2).replace('.', ',')}%`;
}

function formatSignedCount(val: number): string {
  const safe = Math.round(Number.isFinite(val) ? val : 0);
  if (safe > 0) return `+${formatNumberID(safe)}`;
  if (safe < 0) return `-${formatNumberID(Math.abs(safe))}`;
  return '0';
}

function formatSignedRupiah(val: number): string {
  const safe = Math.round(Number.isFinite(val) ? val : 0);
  if (safe > 0) return `+${formatRupiah(safe)}`;
  if (safe < 0) return `-${formatRupiah(Math.abs(safe))}`;
  return 'Rp 0';
}

async function copyTextToClipboard(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // Fallback below
  }

  try {
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.setAttribute('readonly', '');
    textarea.style.position = 'fixed';
    textarea.style.top = '-9999px';
    document.body.appendChild(textarea);
    textarea.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(textarea);
    return ok;
  } catch {
    return false;
  }
}

const HEALTH_STYLE: Record<
  PortfolioHealthStatus,
  {
    badgeClass: string;
    cardBorderClass: string;
    iconBgClass: string;
    valueClass: string;
  }
> = {
  SEHAT: {
    badgeClass: 'bg-emerald-500/20 text-emerald-100 border border-emerald-300/40',
    cardBorderClass: 'border-l-emerald-600',
    iconBgClass: 'bg-emerald-50 text-emerald-700',
    valueClass: 'text-emerald-700',
  },
  WASPADA: {
    badgeClass: 'bg-amber-500/25 text-amber-100 border border-amber-300/50',
    cardBorderClass: 'border-l-amber-500',
    iconBgClass: 'bg-amber-50 text-amber-700',
    valueClass: 'text-amber-700',
  },
  KRITIS: {
    badgeClass: 'bg-rose-500/25 text-rose-100 border border-rose-300/50',
    cardBorderClass: 'border-l-rose-600',
    iconBgClass: 'bg-rose-50 text-rose-700',
    valueClass: 'text-rose-700',
  },
};

const TONE_STYLE: Record<
  'emerald' | 'amber' | 'rose' | 'slate',
  {
    badge: string;
    bar: string;
    border: string;
  }
> = {
  emerald: {
    badge: 'bg-emerald-50 text-emerald-700 border border-emerald-200',
    bar: 'bg-emerald-600',
    border: 'border-l-emerald-600',
  },
  amber: {
    badge: 'bg-amber-50 text-amber-700 border border-amber-200',
    bar: 'bg-amber-500',
    border: 'border-l-amber-500',
  },
  rose: {
    badge: 'bg-rose-50 text-rose-700 border border-rose-200',
    bar: 'bg-rose-600',
    border: 'border-l-rose-600',
  },
  slate: {
    badge: 'bg-slate-100 text-slate-600 border border-slate-200',
    bar: 'bg-slate-400',
    border: 'border-l-slate-400',
  },
};

export function AnalisaView({
  sheets,
  profile,
  admChecklist,
  bulananConfig,
  parColumns,
  monitoringColumns,
  parThresholds,
  staffTargets,
  managerAssignedTargets = [],
  isReadOnlyGuest = false,
  onNavigate,
  onShowToast,
}: AnalisaViewProps) {
  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const isLockedFieldStaff = sessionFilter.isStaffRestricted;
  const lockedStaffName =
    sessionFilter.displayName || profile.assignedStaff || profile.name || '';
  const effectiveReadOnly = isReadOnlyGuest || sessionFilter.isReadOnlyGuest;

  const [selectedStaff, setSelectedStaff] = useState<string>(
    isLockedFieldStaff ? lockedStaffName : 'ALL'
  );
  const [copiedBriefing, setCopiedBriefing] = useState(false);
  const [showAllReasons, setShowAllReasons] = useState(false);

  // Synchronize scope immediately if user role / profile switches
  useEffect(() => {
    if (isLockedFieldStaff) {
      setSelectedStaff(lockedStaffName);
    } else {
      setSelectedStaff((prev) => (prev ? prev : 'ALL'));
    }
    setShowAllReasons(false);
  }, [isLockedFieldStaff, lockedStaffName]);

  const effectiveSelectedStaff = isLockedFieldStaff
    ? lockedStaffName
    : selectedStaff;

  const report = useMemo(
    () =>
      computeBranchAnalysis({
        sheets,
        bulananConfig,
        parColumns,
        monitoringColumns,
        parThresholds,
        admChecklist,
        staffTargets,
        managerAssignedTargets,
        selectedStaff: effectiveSelectedStaff,
        lockedStaffNik: isLockedFieldStaff ? profile.nik : null,
        branchDisplayName: profile.idTitle || 'Cabang mY Branch.',
      }),
    [
      sheets,
      bulananConfig,
      parColumns,
      monitoringColumns,
      parThresholds,
      admChecklist,
      staffTargets,
      managerAssignedTargets,
      effectiveSelectedStaff,
      isLockedFieldStaff,
      profile.nik,
      profile.idTitle,
    ]
  );

  // Reset dropdown back to ALL if previously selected staff is no longer in uploaded workbook
  useEffect(() => {
    if (
      !isLockedFieldStaff &&
      selectedStaff !== 'ALL' &&
      report.availableStaffOptions.length > 0 &&
      !report.availableStaffOptions.includes(selectedStaff)
    ) {
      setSelectedStaff('ALL');
    }
  }, [isLockedFieldStaff, selectedStaff, report.availableStaffOptions]);

  const handleCopyBriefing = async () => {
    const ok = await copyTextToClipboard(report.whatsappBriefing);
    if (ok) {
      setCopiedBriefing(true);
      onShowToast?.(
        'Berhasil Disalin',
        'Teks briefing berhasil disalin!',
        'success'
      );
      window.setTimeout(() => setCopiedBriefing(false), 2400);
    } else {
      onShowToast?.(
        'Gagal Menyalin',
        'Perangkat tidak mengizinkan akses clipboard otomatis.',
        'warning'
      );
    }
  };

  const healthMeta = HEALTH_STYLE[report.health.status];
  const HealthStatusIcon =
    report.health.status === 'SEHAT'
      ? ShieldCheck
      : report.health.status === 'WASPADA'
      ? AlertTriangle
      : AlertOctagon;

  const maxWeekdayOs = Math.max(
    1,
    ...report.ctapRisk.weekdays.map((w) => w.os)
  );
  const maxProductOs = Math.max(
    1,
    ...report.ctapRisk.products.map((p) => p.os)
  );
  const maxReasonCases = Math.max(
    1,
    ...report.parRootCause.items.map((r) => r.cases)
  );
  const visibleReasons = showAllReasons
    ? report.parRootCause.items
    : report.parRootCause.items.slice(0, 5);

  return (
    <section className="animate-view space-y-6">
      {/* Header & Role-Synchronized Scope Selector */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div>
          <h1 className="text-xl sm:text-2xl font-extrabold tracking-tight text-slate-900 font-display">
            Analisa Kesehatan Portofolio & Evaluasi Target
          </h1>
        </div>

        <div className="flex items-center gap-2.5 shrink-0">
          {isLockedFieldStaff ? (
            <div className="inline-flex items-center gap-2 px-3.5 py-2 rounded-xl bg-teal-50 border border-teal-200 text-[#0f5c63] text-xs font-bold">
              <Lock className="w-3.5 h-3.5 shrink-0" />
              <span>Analisa Pribadi: {lockedStaffName || profile.name}</span>
            </div>
          ) : (
            <div className="flex items-center gap-2 w-full sm:w-auto">
              <label
                htmlFor="analisa-staff-select"
                className="text-xs font-bold text-slate-600 whitespace-nowrap"
              >
                Pilih Staf:
              </label>
              <select
                id="analisa-staff-select"
                value={effectiveSelectedStaff}
                onChange={(e) => setSelectedStaff(e.target.value)}
                className="flex-1 sm:w-56 px-3.5 py-2 rounded-xl bg-white border border-slate-300 text-xs sm:text-sm font-semibold text-slate-800 shadow-xs focus:outline-none focus:ring-2 focus:ring-[#0f5c63] cursor-pointer"
              >
                <option value="ALL">Semua Cabang (Akumulasi)</option>
                {report.availableStaffOptions.map((staff) => (
                  <option key={staff} value={staff}>
                    {staff}
                  </option>
                ))}
              </select>
            </div>
          )}
        </div>
      </div>

      {/* Ringkasan Portofolio */}
      <div className="space-y-4">
        <div className="rounded-2xl bg-[#0f5c63] text-white p-5 sm:p-6 shadow-sm space-y-4">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <h2 className="text-lg sm:text-xl font-extrabold tracking-tight font-display">
              Ringkasan Portofolio
            </h2>

            <div
              className={`inline-flex items-center gap-2 px-3.5 py-1.5 rounded-xl text-xs font-extrabold tracking-wide self-start sm:self-auto ${healthMeta.badgeClass}`}
            >
              <HealthStatusIcon className="w-4 h-4 shrink-0" />
              <span>
                STATUS: {report.health.status} ({report.health.rangeLabel})
              </span>
            </div>
          </div>

          <p className="text-xs sm:text-sm text-cyan-50/95 leading-relaxed border-l-4 border-[#22d3ee] pl-3.5">
            {report.health.executiveNarrative}
          </p>
        </div>

        {/* 4 Modern Fintech KPI Cards */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
          {/* Card 1: PAR % & OS Bermasalah */}
          <div
            className={`bg-white rounded-xl border border-slate-200 border-l-4 ${healthMeta.cardBorderClass} p-3.5 sm:p-4 shadow-xs flex flex-col justify-between gap-2`}
          >
            <div className="flex items-start justify-between gap-2">
              <span className="text-[11px] font-bold uppercase tracking-wide text-slate-500 leading-tight">
                PAR & OS Bermasalah
              </span>
              <div
                className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 ${healthMeta.iconBgClass}`}
              >
                <HealthStatusIcon className="w-4 h-4" />
              </div>
            </div>
            <div>
              <div
                className={`text-lg sm:text-2xl font-extrabold tabular-nums leading-tight ${healthMeta.valueClass}`}
              >
                {formatPct(report.health.parPct)}
              </div>
              <div className="text-[11px] sm:text-xs font-bold text-slate-700 tabular-nums mt-0.5 truncate">
                {formatRupiah(report.health.totalParAmount)}
              </div>
              <div className="text-[10px] sm:text-[11px] text-slate-400 tabular-nums mt-0.5 truncate">
                Dari Total OS {formatRupiah(report.health.totalOs)}
              </div>
            </div>
          </div>

          {/* Card 2: OS Perubahan */}
          <div
            className={`bg-white rounded-xl border border-slate-200 border-l-4 ${
              report.health.osPerubahan < 0
                ? 'border-l-emerald-600'
                : report.health.osPerubahan > 0
                ? 'border-l-rose-600'
                : 'border-l-slate-400'
            } p-3.5 sm:p-4 shadow-xs flex flex-col justify-between gap-2`}
          >
            <div className="flex items-start justify-between gap-2">
              <span className="text-[11px] font-bold uppercase tracking-wide text-slate-500 leading-tight">
                OS Perubahan
              </span>
              <div
                className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 ${
                  report.health.osPerubahan < 0
                    ? 'bg-emerald-50 text-emerald-700'
                    : report.health.osPerubahan > 0
                    ? 'bg-rose-50 text-rose-700'
                    : 'bg-slate-100 text-slate-600'
                }`}
              >
                {report.health.osPerubahan <= 0 ? (
                  <TrendingDown className="w-4 h-4" />
                ) : (
                  <TrendingUp className="w-4 h-4" />
                )}
              </div>
            </div>
            <div>
              <div
                className={`text-base sm:text-xl font-extrabold tabular-nums leading-tight truncate ${
                  report.health.osPerubahan < 0
                    ? 'text-emerald-700'
                    : report.health.osPerubahan > 0
                    ? 'text-rose-700'
                    : 'text-slate-800'
                }`}
              >
                {formatSignedRupiah(report.health.osPerubahan)}
              </div>
              <div className="text-[11px] text-slate-500 mt-1">
                {report.health.osPerubahan < 0
                  ? 'Tren membaik (PAR turun)'
                  : report.health.osPerubahan > 0
                  ? 'Tren naik (butuh penagihan)'
                  : 'Posisi stagnan'}
              </div>
              <div className="text-[10px] sm:text-[11px] text-slate-400 tabular-nums mt-0.5">
                PAR Selesai: {formatNumberID(report.health.parSelesai)} kasus
              </div>
            </div>
          </div>

          {/* Card 3: Net Anggota */}
          <div
            className={`bg-white rounded-xl border border-slate-200 border-l-4 ${
              report.health.netAnggota > 0
                ? 'border-l-emerald-600'
                : report.health.netAnggota < 0
                ? 'border-l-rose-600'
                : 'border-l-slate-400'
            } p-3.5 sm:p-4 shadow-xs flex flex-col justify-between gap-2`}
          >
            <div className="flex items-start justify-between gap-2">
              <span className="text-[11px] font-bold uppercase tracking-wide text-slate-500 leading-tight">
                Net Anggota
              </span>
              <div
                className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 ${
                  report.health.netAnggota > 0
                    ? 'bg-emerald-50 text-emerald-700'
                    : report.health.netAnggota < 0
                    ? 'bg-rose-50 text-rose-700'
                    : 'bg-slate-100 text-slate-600'
                }`}
              >
                <Users className="w-4 h-4" />
              </div>
            </div>
            <div>
              <div
                className={`text-lg sm:text-2xl font-extrabold tabular-nums leading-tight ${
                  report.health.netAnggota > 0
                    ? 'text-emerald-700'
                    : report.health.netAnggota < 0
                    ? 'text-rose-700'
                    : 'text-slate-800'
                }`}
              >
                {formatSignedCount(report.health.netAnggota)}
              </div>
              <div className="text-[11px] text-slate-500 mt-1">
                {report.health.netAnggota > 0
                  ? 'Pertumbuhan anggota positif'
                  : report.health.netAnggota < 0
                  ? 'Anggota mengalami penurunan'
                  : 'Pertumbuhan stagnan'}
              </div>
            </div>
          </div>

          {/* Card 4: Total Poin & Kepatuhan */}
          <div className="bg-white rounded-xl border border-slate-200 border-l-4 border-l-[#0f5c63] p-3.5 sm:p-4 shadow-xs flex flex-col justify-between gap-2">
            <div className="flex items-start justify-between gap-2">
              <span className="text-[11px] font-bold uppercase tracking-wide text-slate-500 leading-tight">
                Total Poin
              </span>
              <div className="w-8 h-8 rounded-lg bg-teal-50 text-[#0f5c63] flex items-center justify-center shrink-0">
                <Award className="w-4 h-4" />
              </div>
            </div>
            <div>
              <div className="text-lg sm:text-2xl font-extrabold text-[#0f5c63] tabular-nums leading-tight">
                {formatNumberID(Math.round(report.health.totalPoin))}
              </div>
              <div className="text-[11px] text-slate-500 mt-1 tabular-nums">
                Mon. Pending: {formatNumberID(report.health.monPending)} · ADM:{' '}
                {formatNumberID(report.health.admPending)}
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Evaluasi Rencana vs Realisasi */}
      <div className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-6 shadow-xs space-y-5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-teal-50 text-[#0f5c63] flex items-center justify-center shrink-0">
              <Target className="w-5 h-5" />
            </div>
            <h2 className="text-base sm:text-lg font-extrabold text-slate-900 font-display">
              Evaluasi Rencana vs Realisasi
            </h2>
          </div>

          {report.scopeMode === 'BRANCH' ? (
            <div
              className={`inline-flex items-center gap-2 px-3 py-1.5 rounded-xl text-xs font-bold self-start sm:self-auto ${
                report.planComparison.submittedCount >=
                  report.planComparison.totalExpectedStaff &&
                report.planComparison.totalExpectedStaff > 0
                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                  : 'bg-amber-50 text-amber-800 border border-amber-200'
              }`}
            >
              <UserCheck className="w-4 h-4 shrink-0" />
              <span>
                Kepatuhan Input Lain-Lain:{' '}
                {formatNumberID(report.planComparison.submittedCount)}/
                {formatNumberID(report.planComparison.totalExpectedStaff)} Staf
              </span>
            </div>
          ) : report.planComparison.singleStaffPlan ? (
            <div className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-50 text-emerald-700 border border-emerald-200 text-xs font-bold self-start sm:self-auto">
              <CheckCircle2 className="w-4 h-4 shrink-0" />
              <span>
                Rencana {report.planComparison.singleStaffPlan.status === 'SENT' ? 'Terkirim' : 'Draft'}
                {report.planComparison.singleStaffPlan.sentAtLabel
                  ? ` · ${report.planComparison.singleStaffPlan.sentAtLabel}`
                  : ''}
              </span>
            </div>
          ) : (
            <div className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-amber-50 text-amber-800 border border-amber-200 text-xs font-bold self-start sm:self-auto">
              <AlertTriangle className="w-4 h-4 shrink-0" />
              <span>Belum Mengisi Rencana di Lain-Lain</span>
            </div>
          )}
        </div>

        {/* 3 Comparison Progress Cards */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3.5">
          {/* Net Anggota Plan vs Actual */}
          <div
            className={`rounded-xl border border-slate-200 border-l-4 ${
              TONE_STYLE[report.planComparison.netTone].border
            } bg-slate-50/50 p-4 space-y-3`}
          >
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-extrabold text-slate-800">
                Net Anggota
              </span>
              <span
                className={`px-2 py-0.5 rounded-md text-[11px] font-bold ${
                  TONE_STYLE[report.planComparison.netTone].badge
                }`}
              >
                {report.planComparison.netStatusLabel}
              </span>
            </div>

            <div className="flex items-end justify-between gap-2">
              <div>
                <div className="text-[11px] text-slate-500">Realisasi</div>
                <div className="text-xl font-extrabold text-slate-900 tabular-nums">
                  {formatSignedCount(report.planComparison.actualNetAnggota)}
                </div>
              </div>
              <div className="text-right">
                <div className="text-[11px] text-slate-500">
                  Rencana (AM {formatNumberID(report.planComparison.plannedAm)} - AK{' '}
                  {formatNumberID(report.planComparison.plannedAk)})
                </div>
                <div className="text-base font-bold text-slate-700 tabular-nums">
                  {formatSignedCount(report.planComparison.plannedNetAnggota)}
                </div>
              </div>
            </div>

            <div className="space-y-1">
              <div className="h-2 rounded-full bg-slate-200 overflow-hidden">
                <div
                  className={`h-full rounded-full transition-all duration-300 ${
                    TONE_STYLE[report.planComparison.netTone].bar
                  }`}
                  style={{
                    width: `${
                      report.planComparison.hasAnyPlan
                        ? report.planComparison.netProgressPct
                        : 0
                    }%`,
                  }}
                />
              </div>
              <div className="flex items-center justify-between text-[11px] text-slate-500 tabular-nums">
                <span>Capaian vs Rencana</span>
                <span className="font-bold text-slate-700">
                  {report.planComparison.hasAnyPlan
                    ? `${report.planComparison.netProgressPct}%`
                    : '—'}
                </span>
              </div>
            </div>
          </div>

          {/* Perubahan PAR Plan vs Actual */}
          <div
            className={`rounded-xl border border-slate-200 border-l-4 ${
              TONE_STYLE[report.planComparison.parTone].border
            } bg-slate-50/50 p-4 space-y-3`}
          >
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-extrabold text-slate-800">
                Perubahan PAR
              </span>
              <span
                className={`px-2 py-0.5 rounded-md text-[11px] font-bold ${
                  TONE_STYLE[report.planComparison.parTone].badge
                }`}
              >
                {report.planComparison.parStatusLabel}
              </span>
            </div>

            <div className="space-y-1.5">
              <div className="flex items-baseline justify-between gap-2">
                <span className="text-[11px] text-slate-500">
                  Aktual OS Perubahan
                </span>
                <span
                  className={`text-sm sm:text-base font-extrabold tabular-nums ${
                    report.planComparison.actualOsPerubahan < 0
                      ? 'text-emerald-700'
                      : report.planComparison.actualOsPerubahan > 0
                      ? 'text-rose-700'
                      : 'text-slate-900'
                  }`}
                >
                  {formatSignedRupiah(report.planComparison.actualOsPerubahan)}
                </span>
              </div>
              <div className="flex items-baseline justify-between gap-2">
                <span className="text-[11px] text-slate-500">
                  Estimasi Net PAR (Target)
                </span>
                <span className="text-xs sm:text-sm font-bold text-slate-700 tabular-nums">
                  {formatSignedRupiah(report.planComparison.plannedNetParOs)} (
                  {formatSignedCount(report.planComparison.plannedNetParAgt)} Agt)
                </span>
              </div>
            </div>

            <div className="pt-1.5 border-t border-slate-200/80 flex items-center justify-between text-[11px] text-slate-500 tabular-nums">
              <span>PAR Selesai</span>
              <span className="font-bold text-slate-800">
                {formatNumberID(report.planComparison.actualParSelesai)} kasus
              </span>
            </div>
          </div>

          {/* Monitoring Plan vs Actual */}
          <div
            className={`rounded-xl border border-slate-200 border-l-4 ${
              TONE_STYLE[report.planComparison.monTone].border
            } bg-slate-50/50 p-4 space-y-3`}
          >
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-extrabold text-slate-800">
                Monitoring
              </span>
              <span
                className={`px-2 py-0.5 rounded-md text-[11px] font-bold ${
                  TONE_STYLE[report.planComparison.monTone].badge
                }`}
              >
                {report.planComparison.monStatusLabel}
              </span>
            </div>

            <div className="flex items-end justify-between gap-2">
              <div>
                <div className="text-[11px] text-slate-500">
                  Terselesaikan
                </div>
                <div className="text-xl font-extrabold text-slate-900 tabular-nums">
                  {formatNumberID(report.planComparison.actualMonCompleted)}
                  <span className="text-xs font-semibold text-slate-400">
                    {' '}
                    / {formatNumberID(report.planComparison.actualMonTotal)}
                  </span>
                </div>
              </div>
              <div className="text-right">
                <div className="text-[11px] text-slate-500">
                  Rencana Staf
                </div>
                <div className="text-base font-bold text-slate-700 tabular-nums">
                  {formatNumberID(report.planComparison.plannedMonitoring)}
                </div>
              </div>
            </div>

            <div className="space-y-1">
              <div className="h-2 rounded-full bg-slate-200 overflow-hidden">
                <div
                  className={`h-full rounded-full transition-all duration-300 ${
                    TONE_STYLE[report.planComparison.monTone].bar
                  }`}
                  style={{ width: `${report.planComparison.monProgressPct}%` }}
                />
              </div>
              <div className="flex items-center justify-between text-[11px] text-slate-500 tabular-nums">
                <span>
                  Belum selesai:{' '}
                  {formatNumberID(report.planComparison.actualMonPending)}
                </span>
                <span className="font-bold text-slate-700">
                  {report.planComparison.monProgressPct}%
                </span>
              </div>
            </div>
          </div>
        </div>

        {/* Optional Manager Assigned Target Benchmark */}
        {report.planComparison.managerTargetRef.hasTarget && (
          <div className="rounded-xl bg-indigo-50/60 border border-indigo-200/80 px-4 py-3 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="font-bold text-indigo-900">
              Acuan Target Resmi Penetapan Manajer/Asmen:
            </div>
            <div className="flex flex-wrap items-center gap-3 text-indigo-800 tabular-nums font-semibold">
              <span>
                Net Agt:{' '}
                <strong>
                  {formatSignedCount(
                    report.planComparison.managerTargetRef.netAnggota
                  )}
                </strong>
              </span>
              <span>
                Monitoring:{' '}
                <strong>
                  {formatNumberID(
                    report.planComparison.managerTargetRef.monitoring
                  )}
                </strong>
              </span>
              <span>
                Target OS PAR:{' '}
                <strong>
                  {formatRupiah(
                    report.planComparison.managerTargetRef.outstandingPar
                  )}
                </strong>
              </span>
            </div>
          </div>
        )}

        {/* Branch Compliance Unsubmitted Staff Note OR Single Staff Strategy Note */}
        {report.scopeMode === 'BRANCH' ? (
          report.planComparison.unsubmittedStaffNames.length > 0 ? (
            <div className="rounded-xl bg-amber-50/70 border border-amber-200 px-4 py-3 text-xs text-amber-900 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <div>
                <span className="font-extrabold">
                  Staf belum mengisi rencana di menu Lain-Lain (
                  {formatNumberID(
                    report.planComparison.unsubmittedStaffNames.length
                  )}
                  ):
                </span>{' '}
                <span>
                  {report.planComparison.unsubmittedStaffNames.join(', ')}
                </span>
              </div>
              {!effectiveReadOnly && onNavigate && (
                <button
                  type="button"
                  onClick={() => onNavigate('lainlain')}
                  className="text-xs font-bold text-[#0f5c63] hover:underline whitespace-nowrap self-start sm:self-auto cursor-pointer"
                >
                  Buka Menu Lain-Lain →
                </button>
              )}
            </div>
          ) : (
            report.planComparison.totalExpectedStaff > 0 && (
              <div className="rounded-xl bg-emerald-50/70 border border-emerald-200 px-4 py-2.5 text-xs font-semibold text-emerald-800 flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 shrink-0" />
                <span>
                  Seluruh staf aktif cabang telah menginput rencana target pada menu Lain-Lain.
                </span>
              </div>
            )
          )
        ) : report.planComparison.singleStaffPlan ? (
          <div className="rounded-xl bg-teal-50/70 border border-teal-200 border-l-4 border-l-[#0f5c63] p-4 space-y-1.5">
            <div className="flex items-center gap-2 text-xs font-extrabold text-[#0f5c63]">
              <Quote className="w-4 h-4 shrink-0" />
              <span>Catatan Rencana Mencapai Target ({report.scopeLabel})</span>
            </div>
            <p className="text-xs sm:text-sm text-slate-700 leading-relaxed whitespace-pre-line">
              {report.planComparison.singleStaffPlan.rencanaTarget ||
                'Belum ada catatan strategi tertulis yang dicantumkan pada inputan menu Lain-Lain.'}
            </p>
          </div>
        ) : (
          <div className="rounded-xl bg-amber-50/70 border border-amber-200 border-l-4 border-l-amber-500 p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="space-y-0.5">
              <div className="text-xs font-extrabold text-amber-900">
                Belum Ada Rencana Target di Menu Lain-Lain
              </div>
              <p className="text-xs text-amber-800/90 leading-relaxed">
                {isLockedFieldStaff
                  ? 'Isi estimasi AM, AK, PAR, Monitoring, dan catatan strategi Anda di menu Lain-Lain agar analisa gap realisasi tampil lengkap.'
                  : `Staf ${report.scopeLabel} belum mengirimkan inputan rencana di menu Lain-Lain.`}
              </p>
            </div>
            {!effectiveReadOnly && onNavigate && (
              <button
                type="button"
                onClick={() => onNavigate('lainlain')}
                className="px-3.5 py-2 rounded-xl bg-[#0f5c63] hover:bg-[#0c4a50] text-white text-xs font-bold whitespace-nowrap self-start sm:self-auto cursor-pointer transition-colors"
              >
                Isi Rencana di Lain-Lain
              </button>
            )}
          </div>
        )}
      </div>

      {/* Pola Risiko PAR & Fokus Penagihan */}
      <div className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-6 shadow-xs space-y-5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
              <ShieldAlert className="w-5 h-5" />
            </div>
            <h2 className="text-base sm:text-lg font-extrabold text-slate-900 font-display">
              Pola Risiko PAR & Fokus Penagihan
            </h2>
          </div>

          {report.ctapRisk.hasData && report.ctapRisk.dominantCondition && (
            <div className="px-3 py-1.5 rounded-xl bg-slate-100 border border-slate-200 text-xs font-bold text-slate-700 self-start sm:self-auto">
              Kondisi Dominan:{' '}
              <span className="text-rose-700">
                {report.ctapRisk.dominantCondition.label}
              </span>{' '}
              ({formatNumberID(report.ctapRisk.dominantCondition.client)} klien ·{' '}
              {formatRupiah(report.ctapRisk.dominantCondition.os)})
            </div>
          )}
        </div>

        {!report.ctapRisk.hasData ? (
          <div className="rounded-xl bg-slate-50 border border-slate-200 p-5 text-center text-xs sm:text-sm text-slate-500">
            Data pola risiko PAR belum tersedia untuk cakupan{' '}
            <strong>{report.scopeLabel}</strong>.
          </div>
        ) : (
          <div className="space-y-4">
            {/* Quick Win vs Risiko Berat */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
              {/* Target Quick Win */}
              <div className="rounded-xl border border-slate-200 border-l-4 border-l-emerald-600 bg-emerald-50/35 p-4 space-y-3">
                <div className="flex items-start justify-between gap-2">
                  <div>
                    <div className="text-xs font-extrabold text-emerald-800 uppercase tracking-wide">
                      Target Quick Win (Peluang Bayar Tinggi)
                    </div>
                    <div className="text-[11px] text-slate-600 mt-0.5">
                      Gabungan Belum Bayar + Tidak Full + Belum Ketutup
                    </div>
                  </div>
                  <div className="w-8 h-8 rounded-lg bg-emerald-100 text-emerald-700 flex items-center justify-center shrink-0">
                    <Zap className="w-4 h-4" />
                  </div>
                </div>

                <div className="flex items-baseline justify-between gap-2">
                  <div className="text-lg sm:text-xl font-extrabold text-emerald-800 tabular-nums">
                    {formatRupiah(report.ctapRisk.quickWin.os)}
                  </div>
                  <div className="text-xs font-bold text-emerald-700 tabular-nums">
                    {formatNumberID(report.ctapRisk.quickWin.client)} klien (
                    {formatPct(report.ctapRisk.quickWin.sharePct)})
                  </div>
                </div>

                <div className="grid grid-cols-3 gap-2 pt-2 border-t border-emerald-200/70 text-[11px]">
                  <div className="bg-white/80 rounded-lg p-2 border border-emerald-100">
                    <div className="text-slate-500 truncate">Belum Bayar</div>
                    <div className="font-extrabold text-slate-800 tabular-nums">
                      {formatNumberID(report.ctapRisk.quickWin.belumBayarClient)} klien
                    </div>
                    <div className="text-[10px] text-slate-500 tabular-nums truncate">
                      {formatRupiah(report.ctapRisk.quickWin.belumBayarOs)}
                    </div>
                  </div>
                  <div className="bg-white/80 rounded-lg p-2 border border-emerald-100">
                    <div className="text-slate-500 truncate">Tidak Full</div>
                    <div className="font-extrabold text-slate-800 tabular-nums">
                      {formatNumberID(report.ctapRisk.quickWin.tidakFullClient)} klien
                    </div>
                    <div className="text-[10px] text-slate-500 tabular-nums truncate">
                      {formatRupiah(report.ctapRisk.quickWin.tidakFullOs)}
                    </div>
                  </div>
                  <div className="bg-white/80 rounded-lg p-2 border border-emerald-100">
                    <div className="text-slate-500 truncate">Belum Ketutup</div>
                    <div className="font-extrabold text-slate-800 tabular-nums">
                      {formatNumberID(
                        report.ctapRisk.quickWin.belumKetutupClient
                      )}{' '}
                      klien
                    </div>
                    <div className="text-[10px] text-slate-500 tabular-nums truncate">
                      {formatRupiah(report.ctapRisk.quickWin.belumKetutupOs)}
                    </div>
                  </div>
                </div>
              </div>

              {/* Risiko Berat */}
              <div className="rounded-xl border border-slate-200 border-l-4 border-l-rose-600 bg-rose-50/35 p-4 space-y-3">
                <div className="flex items-start justify-between gap-2">
                  <div>
                    <div className="text-xs font-extrabold text-rose-800 uppercase tracking-wide">
                      Risiko Berat (Kunjungan Khusus)
                    </div>
                    <div className="text-[11px] text-slate-600 mt-0.5">
                      Gabungan Tidak Bergerak + Kabur / Pindah
                    </div>
                  </div>
                  <div className="w-8 h-8 rounded-lg bg-rose-100 text-rose-700 flex items-center justify-center shrink-0">
                    <AlertOctagon className="w-4 h-4" />
                  </div>
                </div>

                <div className="flex items-baseline justify-between gap-2">
                  <div className="text-lg sm:text-xl font-extrabold text-rose-800 tabular-nums">
                    {formatRupiah(report.ctapRisk.risikoBerat.os)}
                  </div>
                  <div className="text-xs font-bold text-rose-700 tabular-nums">
                    {formatNumberID(report.ctapRisk.risikoBerat.client)} klien (
                    {formatPct(report.ctapRisk.risikoBerat.sharePct)})
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-2 pt-2 border-t border-rose-200/70 text-[11px]">
                  <div className="bg-white/80 rounded-lg p-2 border border-rose-100">
                    <div className="text-slate-500">Tidak Bergerak</div>
                    <div className="font-extrabold text-slate-800 tabular-nums">
                      {formatNumberID(
                        report.ctapRisk.risikoBerat.tidakBergerakClient
                      )}{' '}
                      klien
                    </div>
                    <div className="text-[10px] text-slate-500 tabular-nums truncate">
                      {formatRupiah(report.ctapRisk.risikoBerat.tidakBergerakOs)}
                    </div>
                  </div>
                  <div className="bg-white/80 rounded-lg p-2 border border-rose-100">
                    <div className="text-slate-500">Kabur / Pindah</div>
                    <div className="font-extrabold text-slate-800 tabular-nums">
                      {formatNumberID(
                        report.ctapRisk.risikoBerat.kaburPindahClient
                      )}{' '}
                      klien
                    </div>
                    <div className="text-[10px] text-slate-500 tabular-nums truncate">
                      {formatRupiah(report.ctapRisk.risikoBerat.kaburPindahOs)}
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* Hari Paling Rawan PAR & Kategori/Produk Paling Berisiko */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              {/* Hari Rawan PAR */}
              <div className="rounded-xl border border-slate-200 p-4 space-y-3">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <CalendarClock className="w-4 h-4 text-amber-600 shrink-0" />
                    <h3 className="text-xs sm:text-sm font-extrabold text-slate-800">
                      Hari Paling Rawan PAR (Senin–Jumat)
                    </h3>
                  </div>
                  {report.ctapRisk.peakWeekday && (
                    <span className="px-2.5 py-0.5 rounded-md bg-amber-50 border border-amber-200 text-amber-800 text-[11px] font-extrabold">
                      Puncak: {report.ctapRisk.peakWeekday.label}
                    </span>
                  )}
                </div>

                <div className="space-y-2">
                  {report.ctapRisk.weekdays.map((day) => {
                    const isPeak =
                      report.ctapRisk.peakWeekday?.key === day.key &&
                      (day.os > 0 || day.client > 0);
                    const widthPct = Math.round((day.os / maxWeekdayOs) * 100);
                    return (
                      <div key={day.key} className="space-y-1">
                        <div className="flex items-center justify-between text-xs">
                          <span
                            className={`font-bold ${
                              isPeak ? 'text-amber-800' : 'text-slate-700'
                            }`}
                          >
                            {day.label}
                            {isPeak ? ' (Tertinggi)' : ''}
                          </span>
                          <span className="tabular-nums text-slate-600 font-semibold">
                            {formatNumberID(day.client)} klien ·{' '}
                            {formatRupiah(day.os)}
                          </span>
                        </div>
                        <div className="h-2 rounded-full bg-slate-100 overflow-hidden">
                          <div
                            className={`h-full rounded-full ${
                              isPeak ? 'bg-amber-500' : 'bg-[#0f5c63]/65'
                            }`}
                            style={{ width: `${day.os > 0 ? Math.max(4, widthPct) : 0}%` }}
                          />
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>

              {/* Kategori & Produk Paling Berisiko */}
              <div className="rounded-xl border border-slate-200 p-4 space-y-3.5">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <Layers className="w-4 h-4 text-indigo-600 shrink-0" />
                    <h3 className="text-xs sm:text-sm font-extrabold text-slate-800">
                      Kategori & Produk Paling Berisiko
                    </h3>
                  </div>
                </div>

                {/* Top Highlights */}
                <div className="grid grid-cols-2 gap-2.5">
                  <div className="rounded-lg bg-indigo-50/70 border border-indigo-200/80 p-2.5">
                    <div className="text-[10px] font-bold uppercase tracking-wide text-indigo-700">
                      Kategori Tertinggi
                    </div>
                    <div className="text-sm font-extrabold text-indigo-950 mt-0.5 truncate">
                      {report.ctapRisk.peakCategory?.label || '-'}
                    </div>
                    <div className="text-[11px] text-indigo-800 tabular-nums truncate">
                      {report.ctapRisk.peakCategory
                        ? `${formatNumberID(
                            report.ctapRisk.peakCategory.client
                          )} klien · ${formatRupiah(
                            report.ctapRisk.peakCategory.os
                          )}`
                        : 'Rp 0'}
                    </div>
                  </div>
                  <div className="rounded-lg bg-rose-50/70 border border-rose-200/80 p-2.5">
                    <div className="text-[10px] font-bold uppercase tracking-wide text-rose-700">
                      Produk Tertinggi
                    </div>
                    <div className="text-sm font-extrabold text-rose-950 mt-0.5 truncate">
                      {report.ctapRisk.peakProduct?.label || '-'}
                    </div>
                    <div className="text-[11px] text-rose-800 tabular-nums truncate">
                      {report.ctapRisk.peakProduct
                        ? `${formatNumberID(
                            report.ctapRisk.peakProduct.client
                          )} klien · ${formatRupiah(
                            report.ctapRisk.peakProduct.os
                          )}`
                        : 'Rp 0'}
                    </div>
                  </div>
                </div>

                {/* Compact Product Bars */}
                <div className="space-y-1.5">
                  {report.ctapRisk.products.map((prod) => {
                    const isPeak =
                      report.ctapRisk.peakProduct?.key === prod.key &&
                      (prod.os > 0 || prod.client > 0);
                    const widthPct = Math.round((prod.os / maxProductOs) * 100);
                    return (
                      <div key={prod.key} className="space-y-0.5">
                        <div className="flex items-center justify-between text-[11px]">
                          <span
                            className={`font-bold ${
                              isPeak ? 'text-rose-700' : 'text-slate-700'
                            }`}
                          >
                            {prod.label}
                          </span>
                          <span className="tabular-nums text-slate-600 font-semibold">
                            {formatNumberID(prod.client)} klien ·{' '}
                            {formatRupiah(prod.os)}
                          </span>
                        </div>
                        <div className="h-1.5 rounded-full bg-slate-100 overflow-hidden">
                          <div
                            className={`h-full rounded-full ${
                              isPeak ? 'bg-rose-600' : 'bg-slate-400'
                            }`}
                            style={{ width: `${prod.os > 0 ? Math.max(3, widthPct) : 0}%` }}
                          />
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Ringkasan Traffic PAR Mingguan & Analisa Penyebab PAR */}
      <div className="space-y-4">
        <WeeklyParTrafficChart
          traffic={report.weeklyParTraffic}
          title="Ringkasan Traffic PAR Mingguan"
          compact
        />

        {/* Analisa Penyebab & Alasan PAR Dominan */}
        <div className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-6 shadow-xs space-y-4">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
            <div className="flex items-center gap-3">
              <div className="w-10 h-10 rounded-xl bg-amber-50 text-amber-700 flex items-center justify-center shrink-0">
                <FileSearch2 className="w-5 h-5" />
              </div>
              <h2 className="text-base sm:text-xl font-extrabold text-slate-900 font-display">
                Analisa Penyebab & Alasan PAR Dominan
              </h2>
            </div>

            {report.parRootCause.hasData && (
              <div className="px-3 py-1.5 rounded-xl bg-amber-50 border border-amber-200 text-xs font-bold text-amber-900 self-start sm:self-auto tabular-nums">
                {formatNumberID(report.parRootCause.totalCategorizedCases)} Kasus
                Tercatat · {formatNumberID(report.parRootCause.items.length)}{' '}
                Penyebab
              </div>
            )}
          </div>

          {!report.parRootCause.hasData ? (
            <div className="rounded-xl bg-slate-50 border border-slate-200 p-5 text-center text-xs sm:text-sm text-slate-500">
              {report.parRootCause.conclusionText}
            </div>
          ) : (
            <div className="space-y-4">
              {/* Kesimpulan Evaluasi Otomatis */}
              <div className="rounded-xl bg-amber-50/75 border border-amber-200 border-l-4 border-l-amber-500 p-3.5 sm:p-4 text-xs sm:text-sm text-amber-950 leading-relaxed font-medium">
                {report.parRootCause.conclusionText}
              </div>

              {/* Daftar Horizontal Bar Top 5 Penyebab Utama (+ Opsi Lihat Lainnya) */}
              <div className="space-y-2.5">
                {visibleReasons.map((reason, idx) => {
                  const widthPct = Math.round(
                    (reason.cases / maxReasonCases) * 100
                  );
                  const isTop1 = idx === 0;
                  return (
                    <div
                      key={reason.key}
                      className={`rounded-xl border p-3 sm:p-3.5 space-y-2 ${
                        isTop1
                          ? 'border-rose-200 bg-rose-50/35 border-l-4 border-l-rose-600'
                          : 'border-slate-200 bg-slate-50/45 border-l-4 border-l-[#0f5c63]'
                      }`}
                    >
                      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-1.5">
                        <div className="flex items-center gap-2 min-w-0">
                          <span
                            className={`w-5 h-5 rounded-md text-[11px] font-extrabold inline-flex items-center justify-center shrink-0 ${
                              isTop1
                                ? 'bg-rose-600 text-white'
                                : 'bg-[#0f5c63] text-white'
                            }`}
                          >
                            {idx + 1}
                          </span>
                          <span className="text-xs sm:text-sm font-extrabold text-slate-900 truncate">
                            {reason.label}
                          </span>
                        </div>
                        <div className="flex flex-wrap items-center gap-2 text-xs tabular-nums shrink-0">
                          <span
                            className={`px-2 py-0.5 rounded-md font-extrabold ${
                              isTop1
                                ? 'bg-rose-100 text-rose-700'
                                : 'bg-teal-50 text-[#0f5c63]'
                            }`}
                          >
                            {formatNumberID(reason.cases)} kasus (
                            {reason.sharePct.toFixed(1).replace('.', ',')}%)
                          </span>
                          <span className="font-mono font-bold text-slate-700">
                            {formatRupiah(reason.totalOs)}
                          </span>
                        </div>
                      </div>

                      <div className="h-2 rounded-full bg-slate-200/80 overflow-hidden">
                        <div
                          className={`h-full rounded-full transition-all duration-300 ${
                            isTop1 ? 'bg-rose-600' : 'bg-[#0f5c63]'
                          }`}
                          style={{ width: `${Math.max(4, widthPct)}%` }}
                        />
                      </div>
                    </div>
                  );
                })}
              </div>

              {report.parRootCause.items.length > 5 && (
                <div className="flex justify-center pt-1">
                  <button
                    type="button"
                    onClick={() => setShowAllReasons((prev) => !prev)}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-xs font-bold text-[#0f5c63] cursor-pointer transition-colors"
                  >
                    {showAllReasons ? (
                      <>
                        <ChevronUp className="w-4 h-4" />
                        <span>Tampilkan Top 5 Saja</span>
                      </>
                    ) : (
                      <>
                        <ChevronDown className="w-4 h-4" />
                        <span>
                          Lihat {formatNumberID(report.parRootCause.items.length - 5)}{' '}
                          Penyebab Lainnya
                        </span>
                      </>
                    )}
                  </button>
                </div>
              )}
            </div>
          )}
        </div>
      </div>

      {/* Pemetaan & Radar Evaluasi Staf (Hanya Mode Cabang / Bukan Staf Lapang) */}
      {!isLockedFieldStaff && (
        <div className="space-y-3">
          <div className="flex items-center justify-between gap-2">
            <h2 className="text-base sm:text-lg font-extrabold text-slate-900 font-display">
              Pemetaan & Radar Evaluasi Staf
            </h2>
            {effectiveSelectedStaff !== 'ALL' && (
              <button
                type="button"
                onClick={() => setSelectedStaff('ALL')}
                className="px-3 py-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold cursor-pointer transition-colors"
              >
                Kembali ke Akumulasi Cabang
              </button>
            )}
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            {/* Apresiasi Kinerja Terbaik */}
            <div className="bg-white rounded-2xl border border-slate-200 border-l-4 border-l-emerald-600 p-4 sm:p-5 shadow-xs space-y-3.5">
              <div className="flex items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm sm:text-base font-extrabold text-slate-900">
                    Apresiasi Kinerja Terbaik
                  </h3>
                  <p className="text-xs text-slate-500">
                    Staf dengan poin tertinggi & penurunan OS Perubahan terbaik
                  </p>
                </div>
                <div className="w-9 h-9 rounded-xl bg-emerald-50 text-emerald-700 flex items-center justify-center shrink-0">
                  <Award className="w-5 h-5" />
                </div>
              </div>

              {!report.staffRadar.topPointStaff &&
              !report.staffRadar.bestOsReductionStaff ? (
                <div className="text-xs text-slate-500 py-3">
                  Belum ada data kinerja staf yang tercatat.
                </div>
              ) : (
                <div className="space-y-2.5">
                  {report.staffRadar.topPointStaff && (
                    <button
                      type="button"
                      onClick={() =>
                        setSelectedStaff(report.staffRadar.topPointStaff!.nama)
                      }
                      className="w-full text-left rounded-xl bg-emerald-50/60 hover:bg-emerald-50 border border-emerald-200/80 p-3.5 transition-colors cursor-pointer flex items-center justify-between gap-3"
                    >
                      <div className="min-w-0">
                        <div className="text-[10px] font-extrabold uppercase tracking-wider text-emerald-700">
                          Total Poin Tertinggi
                        </div>
                        <div className="text-sm font-extrabold text-slate-900 truncate mt-0.5">
                          {report.staffRadar.topPointStaff.nama}
                        </div>
                        <div className="text-xs text-slate-600 tabular-nums mt-0.5">
                          Net Agt:{' '}
                          {formatSignedCount(
                            report.staffRadar.topPointStaff.netAnggota
                          )}{' '}
                          · PAR: {formatPct(report.staffRadar.topPointStaff.parPct)}
                        </div>
                      </div>
                      <div className="text-right shrink-0">
                        <div className="text-lg font-extrabold text-emerald-700 tabular-nums">
                          {formatNumberID(
                            Math.round(report.staffRadar.topPointStaff.totalPoin)
                          )}
                        </div>
                        <div className="text-[10px] font-bold text-emerald-700">
                          POIN
                        </div>
                      </div>
                    </button>
                  )}

                  {report.staffRadar.bestOsReductionStaff && (
                    <button
                      type="button"
                      onClick={() =>
                        setSelectedStaff(
                          report.staffRadar.bestOsReductionStaff!.nama
                        )
                      }
                      className="w-full text-left rounded-xl bg-teal-50/60 hover:bg-teal-50 border border-teal-200/80 p-3.5 transition-colors cursor-pointer flex items-center justify-between gap-3"
                    >
                      <div className="min-w-0">
                        <div className="text-[10px] font-extrabold uppercase tracking-wider text-[#0f5c63]">
                          Penurunan OS Perubahan Terbaik
                        </div>
                        <div className="text-sm font-extrabold text-slate-900 truncate mt-0.5">
                          {report.staffRadar.bestOsReductionStaff.nama}
                        </div>
                        <div className="text-xs text-slate-600 tabular-nums mt-0.5">
                          PAR Selesai:{' '}
                          {formatNumberID(
                            report.staffRadar.bestOsReductionStaff.parSelesai
                          )}{' '}
                          kasus · Poin:{' '}
                          {formatNumberID(
                            Math.round(
                              report.staffRadar.bestOsReductionStaff.totalPoin
                            )
                          )}
                        </div>
                      </div>
                      <div className="text-right shrink-0">
                        <div
                          className={`text-sm sm:text-base font-extrabold tabular-nums ${
                            report.staffRadar.bestOsReductionStaff.osPerubahan < 0
                              ? 'text-emerald-700'
                              : 'text-slate-700'
                          }`}
                        >
                          {formatSignedRupiah(
                            report.staffRadar.bestOsReductionStaff.osPerubahan
                          )}
                        </div>
                        <div className="text-[10px] font-bold text-[#0f5c63]">
                          OS PERUBAHAN
                        </div>
                      </div>
                    </button>
                  )}
                </div>
              )}
            </div>

            {/* Prioritas Pendampingan / Supervisi */}
            <div className="bg-white rounded-2xl border border-slate-200 border-l-4 border-l-rose-600 p-4 sm:p-5 shadow-xs space-y-3.5">
              <div className="flex items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm sm:text-base font-extrabold text-slate-900">
                    Prioritas Pendampingan / Supervisi
                  </h3>
                  <p className="text-xs text-slate-500">
                    2 staf prioritas berdasarkan PAR %, Net Anggota minus, atau sisa Monitoring
                  </p>
                </div>
                <div className="w-9 h-9 rounded-xl bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
                  <AlertTriangle className="w-5 h-5" />
                </div>
              </div>

              {report.staffRadar.prioritySupervision.length === 0 ? (
                <div className="rounded-xl bg-emerald-50/70 border border-emerald-200 p-4 text-xs text-emerald-800 font-semibold">
                  Tidak ada staf dengan sinyal risiko tinggi saat ini. Seluruh indikator berada pada rentang terkendali.
                </div>
              ) : (
                <div className="space-y-2.5">
                  {report.staffRadar.prioritySupervision.map((staf, idx) => (
                    <div
                      key={staf.nama}
                      className="rounded-xl bg-rose-50/45 border border-rose-200/80 p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5"
                    >
                      <div className="min-w-0 space-y-1">
                        <div className="flex items-center gap-2">
                          <span className="w-5 h-5 rounded-md bg-rose-600 text-white text-[11px] font-extrabold inline-flex items-center justify-center shrink-0">
                            {idx + 1}
                          </span>
                          <span className="text-sm font-extrabold text-slate-900 truncate">
                            {staf.nama}
                          </span>
                        </div>
                        <div className="flex flex-wrap gap-1.5">
                          {staf.supervisionReasons.slice(0, 3).map((reason) => (
                            <span
                              key={reason}
                              className="px-2 py-0.5 rounded-md bg-white border border-rose-200 text-[11px] font-bold text-rose-700"
                            >
                              {reason}
                            </span>
                          ))}
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => setSelectedStaff(staf.nama)}
                        className="px-3 py-1.5 rounded-lg bg-white hover:bg-rose-600 hover:text-white border border-rose-300 text-rose-700 text-xs font-bold whitespace-nowrap self-start sm:self-auto cursor-pointer transition-colors"
                      >
                        Analisa Detail
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Rekomendasi Aksi Konkret & Salin Briefing WA */}
      <div className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-6 shadow-xs space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-teal-50 text-[#0f5c63] flex items-center justify-center shrink-0">
              <ClipboardCheck className="w-5 h-5" />
            </div>
            <h2 className="text-base sm:text-lg font-extrabold text-slate-900 font-display">
              Rekomendasi Aksi Konkret (Action Plan)
            </h2>
          </div>

          <button
            type="button"
            onClick={() => void handleCopyBriefing()}
            className="inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-[#0f5c63] hover:bg-[#0c4a50] text-white text-xs sm:text-sm font-bold shadow-xs transition-colors cursor-pointer whitespace-nowrap self-start sm:self-auto"
          >
            {copiedBriefing ? (
              <>
                <Check className="w-4 h-4 text-emerald-300" />
                <span>Briefing WA Tersalin</span>
              </>
            ) : (
              <>
                <Copy className="w-4 h-4" />
                <span>Salin Briefing WA</span>
              </>
            )}
          </button>
        </div>

        <div className="space-y-2.5">
          {report.actionPlan.map((item, idx) => {
            const borderCls =
              item.priority === 'TINGGI'
                ? 'border-l-rose-600'
                : item.priority === 'SEDANG'
                ? 'border-l-amber-500'
                : 'border-l-emerald-600';
            const badgeCls =
              item.priority === 'TINGGI'
                ? 'bg-rose-50 text-rose-700 border-rose-200'
                : item.priority === 'SEDANG'
                ? 'bg-amber-50 text-amber-800 border-amber-200'
                : 'bg-emerald-50 text-emerald-700 border-emerald-200';
            return (
              <div
                key={item.id}
                className={`rounded-xl border border-slate-200 border-l-4 ${borderCls} bg-slate-50/45 p-3.5 sm:p-4 flex items-start gap-3`}
              >
                <div className="w-6 h-6 rounded-lg bg-[#0f5c63] text-white text-xs font-extrabold flex items-center justify-center shrink-0 mt-0.5">
                  {idx + 1}
                </div>
                <div className="min-w-0 flex-1 space-y-1">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="text-xs sm:text-sm font-extrabold text-slate-900">
                      {item.title}
                    </span>
                    <span
                      className={`px-2 py-0.5 rounded-md border text-[10px] font-extrabold uppercase tracking-wide ${badgeCls}`}
                    >
                      {item.category}
                    </span>
                  </div>
                  <p className="text-xs text-slate-600 leading-relaxed">
                    {item.detail}
                  </p>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </section>
  );
}

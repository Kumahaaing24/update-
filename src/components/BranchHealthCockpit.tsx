import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertOctagon,
  AlertTriangle,
  ArrowDown,
  ArrowUpRight,
  Award,
  CheckCircle2,
  Compass,
  Minus,
  Quote,
  RefreshCw,
  ShieldCheck,
  Sparkles,
  Target,
  TrendingDown,
  TrendingUp,
  UserCheck,
  Users,
  X,
  Zap,
} from 'lucide-react';
import type { ViewId } from '../types/branch';
import type {
  ActionPlanItem,
  BranchAnalysisReport,
} from '../utils/branchAnalyticsEngine';
import { formatNumberID, formatRupiah } from '../utils/formatters';

interface BranchHealthCockpitProps {
  report: BranchAnalysisReport;
  effectiveReadOnly: boolean;
  isLockedFieldStaff: boolean;
  onNavigate?: (view: ViewId) => void;
  onJumpToSection?: (sectionId: 'analisa-peta-par' | 'analisa-langkah-nyata') => void;
}

type CockpitActionId =
  | 'tpk'
  | 'tanggung_renteng'
  | 'recovery_center'
  | 'misi_hari_ini'
  | 'tips_par';

type MobileTargetTab = 'net' | 'par' | 'mon';

function formatPct(val: number): string {
  const safe = Number.isFinite(val) ? val : 0;
  return `${safe.toFixed(2).replace('.', ',')}%`;
}

function formatCompactRupiah(val: number, signed = false): string {
  const safe = Number.isFinite(val) ? val : 0;
  const abs = Math.abs(safe);
  const sign = safe < 0 ? '-' : signed && safe > 0 ? '+' : '';

  if (abs >= 1_000_000_000) {
    const num = abs / 1_000_000_000;
    const formatted = (num >= 10 ? num.toFixed(1) : num.toFixed(2))
      .replace(/\.?0+$/, '')
      .replace('.', ',');
    return `${sign}Rp ${formatted} M`;
  }
  if (abs >= 1_000_000) {
    const num = abs / 1_000_000;
    const decimals = num >= 100 ? 1 : num >= 10 ? 1 : 2;
    const formatted = num
      .toFixed(decimals)
      .replace(/\.?0+$/, '')
      .replace('.', ',');
    return `${sign}Rp ${formatted} Jt`;
  }
  if (abs >= 1_000) {
    const num = abs / 1_000;
    const formatted = (
      num >= 100
        ? Math.round(num).toString()
        : num.toFixed(1).replace(/\.0$/, '')
    ).replace('.', ',');
    return `${sign}Rp ${formatted} Rb`;
  }
  if (abs === 0) return 'Rp 0';
  return `${sign}${formatRupiah(abs)}`;
}

function formatSignedCount(val: number): string {
  const safe = Math.round(Number.isFinite(val) ? val : 0);
  if (safe > 0) return `+${formatNumberID(safe)}`;
  if (safe < 0) return `-${formatNumberID(Math.abs(safe))}`;
  return '0';
}

function formatSignedRupiahFull(val: number): string {
  const safe = Math.round(Number.isFinite(val) ? val : 0);
  if (safe > 0) return `+${formatRupiah(safe)}`;
  if (safe < 0) return `-${formatRupiah(Math.abs(safe))}`;
  return 'Rp 0';
}

const TONE_PILL_STYLE: Record<
  'emerald' | 'amber' | 'rose' | 'slate',
  {
    pill: string;
    bar: string;
    ring: string;
    activeRingCard: string;
    text: string;
  }
> = {
  emerald: {
    pill: 'bg-emerald-50 text-emerald-700 border border-emerald-200',
    bar: 'bg-emerald-500',
    ring: '#10b981',
    activeRingCard: 'bg-emerald-50/75 border-emerald-300 ring-1 ring-emerald-400/50',
    text: 'text-emerald-700',
  },
  amber: {
    pill: 'bg-amber-50 text-amber-800 border border-amber-200',
    bar: 'bg-amber-500',
    ring: '#f59e0b',
    activeRingCard: 'bg-amber-50/75 border-amber-300 ring-1 ring-amber-400/50',
    text: 'text-amber-700',
  },
  rose: {
    pill: 'bg-rose-50 text-rose-700 border border-rose-200',
    bar: 'bg-rose-500',
    ring: '#f43f5e',
    activeRingCard: 'bg-rose-50/75 border-rose-300 ring-1 ring-rose-400/50',
    text: 'text-rose-700',
  },
  slate: {
    pill: 'bg-slate-100 text-slate-600 border border-slate-200',
    bar: 'bg-slate-400',
    ring: '#64748b',
    activeRingCard: 'bg-slate-100/80 border-slate-300 ring-1 ring-slate-400/40',
    text: 'text-slate-700',
  },
};

interface CompactValueTooltipProps {
  id: string;
  compactText: string;
  fullText: string;
  activeTooltipId: string | null;
  onToggleTooltip: (id: string | null) => void;
  className?: string;
  align?: 'left' | 'center' | 'right';
}

function CompactValueTooltip({
  id,
  compactText,
  fullText,
  activeTooltipId,
  onToggleTooltip,
  className = '',
  align = 'left',
}: CompactValueTooltipProps) {
  const isOpen = activeTooltipId === id;
  const alignClass =
    align === 'right'
      ? 'right-0'
      : align === 'center'
      ? 'left-1/2 -translate-x-1/2'
      : 'left-0';

  return (
    <span className="relative inline-flex items-center group/tip max-w-full">
      <button
        type="button"
        title={fullText}
        onClick={(e) => {
          e.stopPropagation();
          onToggleTooltip(isOpen ? null : id);
        }}
        className={`cursor-pointer text-left decoration-dotted underline-offset-2 hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#0D5553]/40 rounded-sm whitespace-nowrap ${className}`}
      >
        {compactText}
      </button>
      <span
        role="tooltip"
        className={`pointer-events-none absolute bottom-full mb-1.5 z-30 whitespace-nowrap rounded-lg bg-slate-900 px-2.5 py-1 text-[11px] font-mono font-bold text-white shadow-lg transition-all duration-150 ${alignClass} ${
          isOpen
            ? 'opacity-100 translate-y-0 scale-100'
            : 'opacity-0 translate-y-1 scale-95 group-hover/tip:opacity-100 group-hover/tip:translate-y-0 group-hover/tip:scale-100'
        }`}
      >
        {fullText}
      </span>
    </span>
  );
}

interface ProgressRingSvgProps {
  pct: number;
  size: number;
  strokeWidth: number;
  color: string;
  trackColor?: string;
  mounted: boolean;
  centerLabel: string;
  centerLabelClassName?: string;
}

function ProgressRingSvg({
  pct,
  size,
  strokeWidth,
  color,
  trackColor = '#e2e8f0',
  mounted,
  centerLabel,
  centerLabelClassName = 'text-xs font-extrabold font-mono text-slate-900',
}: ProgressRingSvgProps) {
  const clamped = Math.max(0, Math.min(100, pct));
  const center = size / 2;
  const radius = center - strokeWidth / 2 - 2;
  const circumference = 2 * Math.PI * radius;
  const targetOffset = circumference - (clamped / 100) * circumference;

  return (
    <div
      className="relative flex items-center justify-center shrink-0 select-none"
      style={{ width: size, height: size }}
    >
      <svg
        width={size}
        height={size}
        viewBox={`0 0 ${size} ${size}`}
        className="-rotate-90"
        aria-hidden="true"
      >
        <circle
          cx={center}
          cy={center}
          r={radius}
          fill="none"
          stroke={trackColor}
          strokeWidth={strokeWidth}
        />
        <circle
          cx={center}
          cy={center}
          r={radius}
          fill="none"
          stroke={color}
          strokeWidth={strokeWidth}
          strokeLinecap="round"
          strokeDasharray={circumference}
          strokeDashoffset={mounted ? targetOffset : circumference}
          className="transition-[stroke-dashoffset] duration-700 ease-out motion-reduce:transition-none"
        />
      </svg>
      <span
        className={`absolute inset-0 flex items-center justify-center tabular-nums leading-none ${centerLabelClassName}`}
      >
        {centerLabel}
      </span>
    </div>
  );
}

export function BranchHealthCockpit({
  report,
  effectiveReadOnly,
  isLockedFieldStaff,
  onNavigate,
  onJumpToSection,
}: BranchHealthCockpitProps) {
  const [mounted, setMounted] = useState(false);
  const [activeActionModal, setActiveActionModal] =
    useState<CockpitActionId | null>(null);
  const [mobileTargetTab, setMobileTargetTab] =
    useState<MobileTargetTab>('net');
  const [activeTooltipId, setActiveTooltipId] = useState<string | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);

  const { health, planComparison, ctapRisk, weeklyParTraffic, actionPlan } =
    report;

  // Trigger smooth entrance animations on mount or scope change
  useEffect(() => {
    setMounted(false);
    let raf2 = 0;
    const raf1 = requestAnimationFrame(() => {
      raf2 = requestAnimationFrame(() => {
        setMounted(true);
      });
    });
    return () => {
      cancelAnimationFrame(raf1);
      cancelAnimationFrame(raf2);
    };
  }, [report.scopeLabel, health.parPct, health.totalParAmount]);

  // Close open tooltips on outside click
  useEffect(() => {
    if (!activeTooltipId) return;
    const onDocClick = (e: MouseEvent) => {
      if (rootRef.current && !rootRef.current.contains(e.target as Node)) {
        setActiveTooltipId(null);
      }
    };
    document.addEventListener('click', onDocClick);
    return () => document.removeEventListener('click', onDocClick);
  }, [activeTooltipId]);

  // Close modal/bottom-sheet on Escape
  useEffect(() => {
    if (!activeActionModal) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setActiveActionModal(null);
    };
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, [activeActionModal]);

  // Semi-circle speedometer math
  const gaugeGeometry = useMemo(() => {
    const r = 84;
    const arcLength = Math.PI * r;
    const sehatMax = Math.max(1, health.thresholds.sehatMax || 5);
    const waspadaMax = Math.max(
      sehatMax + 1,
      health.thresholds.waspadaMax || 10
    );
    const scaleMax = Math.max(waspadaMax * 1.5, health.parPct * 1.18, 15);
    const r1 = Math.min(0.65, sehatMax / scaleMax);
    const r2 = Math.min(0.85, Math.max(r1 + 0.12, waspadaMax / scaleMax));
    const needleRatio = Math.max(0, Math.min(1, health.parPct / scaleMax));
    const targetAngle = -90 + needleRatio * 180;

    return {
      r,
      arcLength,
      sehatMax,
      waspadaMax,
      scaleMax,
      r1,
      r2,
      targetAngle,
    };
  }, [health.parPct, health.thresholds]);

  // Concise 1–2 line executive summary for Cockpit
  const cockpitSummaryLine = useMemo(() => {
    const quickClients = ctapRisk.quickWin.client;
    const beratClients = ctapRisk.risikoBerat.client;
    if (health.status === 'KRITIS') {
      if (ctapRisk.hasData) {
        return `PAR berada di zona kritis (${formatPct(
          health.parPct
        )}) — kejar Gas Tagih ${formatNumberID(
          quickClients
        )} klien & tangani ${formatNumberID(
          beratClients
        )} klien PAR Berat dengan TPK/kunjungan khusus.`;
      }
      return `PAR berada di zona kritis (${formatPct(
        health.parPct
      )}) — fokuskan penagihan harian, TPK, dan recovery center agar OS bermasalah segera turun.`;
    }
    if (health.status === 'WASPADA') {
      if (ctapRisk.hasData) {
        return `PAR di zona waspada (${formatPct(
          health.parPct
        )}) — amankan ${formatNumberID(
          quickClients
        )} klien Gas Tagih lebih dulu agar tidak bergeser ke PAR Berat.`;
      }
      return `PAR di zona waspada (${formatPct(
        health.parPct
      )}) — jaga kedisiplinan tanggung renteng & monitoring agar kembali ke zona aman.`;
    }
    return `Kondisi portofolio aman (${formatPct(
      health.parPct
    )}) — pertahankan kualitas angsuran, percepat pertumbuhan Net Anggota, dan tuntaskan monitoring.`;
  }, [health.status, health.parPct, ctapRisk]);

  // Mini sparkline points for Card 1 (PAR & OS Bermasalah)
  const parSparklinePath = useMemo(() => {
    const weeks = weeklyParTraffic.weeks || [];
    let values: number[] = [];
    if (weeks.length >= 2) {
      let running = Math.max(
        0,
        health.totalParAmount -
          weeks.reduce((acc, w) => acc + (w.netOs || 0), 0)
      );
      values = weeks.map((w) => {
        running = Math.max(0, running + (w.netOs || 0));
        return running;
      });
    } else {
      const end = Math.max(1, health.totalParAmount);
      const start = Math.max(0, end - health.osPerubahan);
      values = [
        start,
        start + (end - start) * 0.22,
        start + (end - start) * 0.52,
        start + (end - start) * 0.78,
        end,
      ];
    }

    const minV = Math.min(...values);
    const maxV = Math.max(...values);
    const span = Math.max(1, maxV - minV);
    const w = 104;
    const h = 30;
    const padY = 4;

    const coords = values.map((v, i) => {
      const x = values.length === 1 ? w : (i / (values.length - 1)) * w;
      const y = h - padY - ((v - minV) / span) * (h - padY * 2);
      return { x, y };
    });

    const line = coords
      .map((pt, i) => `${i === 0 ? 'M' : 'L'} ${pt.x.toFixed(1)} ${pt.y.toFixed(1)}`)
      .join(' ');
    const area = `${line} L ${w} ${h} L 0 ${h} Z`;
    const last = coords[coords.length - 1] || { x: w, y: h / 2 };

    return { line, area, last };
  }, [weeklyParTraffic.weeks, health.totalParAmount, health.osPerubahan]);

  // Mini bar values for Card 2 (OS Perubahan)
  const osChangeMiniBars = useMemo(() => {
    const weeks = weeklyParTraffic.weeks || [];
    if (weeks.length >= 2) {
      const slice = weeks.slice(-5);
      const maxAbs = Math.max(1, ...slice.map((w) => Math.abs(w.netOs || w.naikOs || 0)));
      return slice.map((w) => {
        const val = w.netOs || 0;
        return {
          key: w.weekKey,
          pct: Math.max(22, Math.round((Math.abs(val) / maxAbs) * 100)),
          isUp: val > 0,
          isDown: val < 0,
        };
      });
    }
    const isUp = health.osPerubahan > 0;
    const isDown = health.osPerubahan < 0;
    const heights = isUp
      ? [34, 48, 42, 68, 92]
      : isDown
      ? [88, 72, 64, 45, 32]
      : [42, 42, 42, 42, 42];
    return heights.map((pct, i) => ({
      key: `b_${i}`,
      pct,
      isUp,
      isDown,
    }));
  }, [weeklyParTraffic.weeks, health.osPerubahan]);

  // Monitoring completion pct for Card 4 thin progress bar
  const monCompletionPct =
    health.monTotal > 0
      ? Math.min(100, Math.round((health.monCompleted / health.monTotal) * 100))
      : 100;

  // Perubahan PAR comparison bar math (Nyata vs Target)
  const parComparisonBars = useMemo(() => {
    const actualAbs = Math.abs(planComparison.actualOsPerubahan);
    const plannedAbs = Math.abs(planComparison.plannedNetParOs);
    const maxAbs = Math.max(1, actualAbs, plannedAbs);
    const actualBarPct =
      actualAbs > 0 ? Math.max(10, Math.round((actualAbs / maxAbs) * 100)) : 4;
    const targetBarPct =
      plannedAbs > 0 ? Math.max(10, Math.round((plannedAbs / maxAbs) * 100)) : 4;

    // Progress percentage for mobile ring
    let ringPct = 0;
    if (!planComparison.hasAnyPlan) {
      ringPct = planComparison.actualOsPerubahan <= 0 ? 100 : 0;
    } else if (planComparison.parOsGap <= 0) {
      ringPct = 100;
    } else if (plannedAbs > 0 && planComparison.actualOsPerubahan < 0) {
      ringPct = Math.min(
        99,
        Math.max(10, Math.round((actualAbs / plannedAbs) * 100))
      );
    } else {
      ringPct = Math.max(
        8,
        Math.min(
          65,
          Math.round(
            (plannedAbs / Math.max(1, plannedAbs + actualAbs)) * 100
          )
        )
      );
    }

    return { actualBarPct, targetBarPct, ringPct };
  }, [planComparison]);

  // Modal / Bottom-Sheet content for each interactive cockpit action
  const activeModalData = useMemo(() => {
    if (!activeActionModal) return null;

    const findPlan = (key: ActionPlanItem['strategyKey']) =>
      actionPlan.find((item) => item.strategyKey === key) || null;

    if (activeActionModal === 'tpk') {
      const plan = findPlan('TPK');
      return {
        badge: 'Strategi Penanganan PAR Berat',
        title: 'Fokus TPK (Top Up Khusus)',
        accent: 'rose' as const,
        summary:
          plan?.detail ||
          'Gunakan skema TPK untuk menyelamatkan anggota PAR Berat yang masih memiliki itikad bayar agar angsuran kembali lancar.',
        stats: [
          {
            label: 'Target PAR Berat',
            value: `${formatNumberID(ctapRisk.risikoBerat.client)} klien`,
            sub: formatRupiah(ctapRisk.risikoBerat.os),
          },
          {
            label: 'Tidak Bergerak',
            value: `${formatNumberID(
              ctapRisk.risikoBerat.tidakBergerakClient
            )} klien`,
            sub: formatRupiah(ctapRisk.risikoBerat.tidakBergerakOs),
          },
          {
            label: 'OS Pokok TPK Tercatat',
            value: formatCompactRupiah(health.osPokokTpk),
            sub: formatRupiah(health.osPokokTpk),
          },
        ],
        steps: [
          'Kunjungi langsung anggota Tidak Bergerak yang usahanya masih berjalan untuk asesmen TPK.',
          'Pastikan anggota menunjukkan komitmen setoran awal sebelum pengajuan TPK diproses.',
          'Jadwalkan pendampingan Manajer/Asmen untuk kasus Kabur/Pindah atau saldo PAR besar.',
        ],
        jumpTarget: 'analisa-peta-par' as const,
        jumpLabel: 'Lihat Peta PAR',
        navView: 'par' as ViewId,
        navLabel: 'Buka Menu PAR',
      };
    }

    if (activeActionModal === 'tanggung_renteng') {
      const plan = findPlan('TANGGUNG_RENTENG');
      return {
        badge: 'Strategi Quick-Win Tagihan',
        title: 'Gas Tagih & Tanggung Renteng',
        accent: 'emerald' as const,
        summary:
          plan?.detail ||
          'Prioritaskan penagihan anggota Belum Bayar, Tidak Full, dan Belum Ketutup karena peluang cairnya paling cepat hari ini.',
        stats: [
          {
            label: 'Potensi Gas Tagih',
            value: `${formatNumberID(ctapRisk.quickWin.client)} klien`,
            sub: formatRupiah(ctapRisk.quickWin.os),
          },
          {
            label: 'Belum Bayar',
            value: `${formatNumberID(ctapRisk.quickWin.belumBayarClient)} klien`,
            sub: formatRupiah(ctapRisk.quickWin.belumBayarOs),
          },
          {
            label: 'Tidak Full / Ketutup',
            value: `${formatNumberID(
              ctapRisk.quickWin.tidakFullClient +
                ctapRisk.quickWin.belumKetutupClient
            )} klien`,
            sub: formatRupiah(
              ctapRisk.quickWin.tidakFullOs + ctapRisk.quickWin.belumKetutupOs
            ),
          },
        ],
        steps: [
          'Aktifkan ketua center dan grup saat kumpulan untuk menutup kekurangan angsuran (Tidak Full).',
          'Kunci komitmen pembayaran di hari yang sama sebelum meninggalkan lokasi center.',
          'Catat perkembangan setiap kunjungan agar esok hari tidak menumpuk kembali.',
        ],
        jumpTarget: 'analisa-peta-par' as const,
        jumpLabel: 'Lihat Peta PAR',
        navView: 'par' as ViewId,
        navLabel: 'Buka Menu PAR',
      };
    }

    if (activeActionModal === 'recovery_center') {
      const plan = findPlan('RECOVERY_CENTER');
      return {
        badge: 'Strategi 2-in-1 Cabang',
        title: 'Recovery Center (PAR + Net Anggota)',
        accent: 'teal' as const,
        summary:
          plan?.detail ||
          'Gabungkan kunjungan penagihan di center bermasalah dengan rekrutmen anggota baru berkualitas agar PAR turun dan Net Anggota naik bersamaan.',
        stats: [
          {
            label: 'Net Anggota Saat Ini',
            value: `${formatSignedCount(health.netAnggota)} Agt`,
            sub: `Target: ${formatSignedCount(
              planComparison.plannedNetAnggota
            )} Agt`,
          },
          {
            label: 'Hari Paling Rawan',
            value: ctapRisk.peakWeekday?.label || '-',
            sub: ctapRisk.peakWeekday
              ? `${formatNumberID(ctapRisk.peakWeekday.client)} klien PAR`
              : 'Pantau jadwal center',
          },
          {
            label: 'Monitoring Pending',
            value: `${formatNumberID(health.monPending)} Item`,
            sub: `ADM Pending: ${formatNumberID(health.admPending)} berkas`,
          },
        ],
        steps: [
          'Bidik center yang sehat dan solid di sekitar wilayah kunjungan tagihan untuk tambahan AM.',
          'Manfaatkan jadwal hari rawan untuk pembinaan ulang kedisiplinan kehadiran center.',
          'Tuntaskan berkas Monitoring & ADM saat kunjungan lapangan berlangsung.',
        ],
        jumpTarget: 'analisa-langkah-nyata' as const,
        jumpLabel: 'Lihat Rencana Aksi',
        navView: 'lainlain' as ViewId,
        navLabel: 'Buka Menu Target',
      };
    }

    if (activeActionModal === 'misi_hari_ini') {
      return {
        badge: `Prioritas ${report.scopeLabel}`,
        title: 'Misi Lapangan Hari Ini',
        accent: 'teal' as const,
        summary:
          'Fokuskan tenaga pada 3 prioritas tertinggi di bawah ini agar progres PAR, Net Anggota, dan Monitoring bergerak cepat hari ini.',
        stats: [
          {
            label: 'Gas Tagih Cepat',
            value: `${formatNumberID(ctapRisk.quickWin.client)} klien`,
            sub: formatCompactRupiah(ctapRisk.quickWin.os),
          },
          {
            label: 'Monitoring Sisa',
            value: `${formatNumberID(health.monPending)} item`,
            sub: `ADM: ${formatNumberID(health.admPending)} berkas`,
          },
          {
            label: 'Target Net Agt',
            value: formatSignedCount(planComparison.actualNetAnggota),
            sub: `Target ${formatSignedCount(
              planComparison.plannedNetAnggota
            )}`,
          },
        ],
        steps:
          actionPlan.length > 0
            ? actionPlan.slice(0, 3).map((item) => item.title)
            : [
                'Kejar penagihan anggota Gas Tagih (Belum Bayar & Tidak Full).',
                'Selesaikan jadwal Monitoring dan kekurangan ADM hari ini.',
                'Tambah anggota baru di center produktif untuk mendongkrak Net Anggota.',
              ],
        jumpTarget: 'analisa-langkah-nyata' as const,
        jumpLabel: 'Lihat Rencana Aksi',
        navView: 'adm' as ViewId,
        navLabel: 'Buka Administrasi',
      };
    }

    // tips_par
    return {
      badge: 'Panduan Cepat Penurunan PAR',
      title: 'Tips Turunkan PAR Lebih Cepat',
      accent: 'amber' as const,
      summary:
        ctapRisk.dominantCondition
          ? `Kondisi terbanyak saat ini adalah "${ctapRisk.dominantCondition.label}" (${formatNumberID(
              ctapRisk.dominantCondition.client
            )} klien · ${formatCompactRupiah(
              ctapRisk.dominantCondition.os
            )}). Mulailah dari kelompok yang paling cepat cair.`
          : 'Urutkan kunjungan mulai dari potensi tagih paling cepat cair hingga penanganan khusus untuk saldo PAR besar.',
      stats: [
        {
          label: 'PAR Saat Ini',
          value: formatPct(health.parPct),
          sub: formatRupiah(health.totalParAmount),
        },
        {
          label: 'OS Perubahan',
          value: formatCompactRupiah(health.osPerubahan, true),
          sub: `${formatNumberID(health.parSelesai)} kasus selesai`,
        },
        {
          label: 'Hari Puncak PAR',
          value: ctapRisk.peakWeekday?.label || '-',
          sub: ctapRisk.peakWeekday
            ? formatCompactRupiah(ctapRisk.peakWeekday.os)
            : 'Pantau harian',
        },
      ],
      steps: [
        'Selesaikan Gas Tagih (Belum Bayar & Tidak Full) lebih awal agar tidak menunggak ke minggu depan.',
        'Aktifkan tanggung renteng grup saat kumpulan center berjalan.',
        'Lakukan kunjungan sore/khusus dan tawarkan TPK bagi anggota PAR Berat yang masih produktif.',
      ],
      jumpTarget: 'analisa-peta-par' as const,
      jumpLabel: 'Buka Peta PAR',
      navView: 'par' as ViewId,
      navLabel: 'Buka Menu PAR',
    };
  }, [activeActionModal, actionPlan, ctapRisk, health, planComparison, report.scopeLabel]);

  const statusBadgeMeta =
    health.status === 'KRITIS'
      ? {
          label: `ZONA KRITIS (${health.rangeLabel})`,
          badgeClass: 'bg-rose-500/20 text-rose-100 border border-rose-300/40',
          icon: AlertOctagon,
          parValueColor: 'text-rose-600',
          sparkStroke: '#e11d48',
          sparkFill: 'rgba(225, 29, 72, 0.12)',
          iconBg: 'bg-rose-50 text-rose-600',
        }
      : health.status === 'WASPADA'
      ? {
          label: `WASPADA (${health.rangeLabel})`,
          badgeClass:
            'bg-amber-400/20 text-amber-100 border border-amber-300/40',
          icon: AlertTriangle,
          parValueColor: 'text-amber-600',
          sparkStroke: '#d97706',
          sparkFill: 'rgba(217, 119, 6, 0.14)',
          iconBg: 'bg-amber-50 text-amber-600',
        }
      : {
          label: `AMAN (${health.rangeLabel})`,
          badgeClass:
            'bg-emerald-400/20 text-emerald-100 border border-emerald-300/40',
          icon: ShieldCheck,
          parValueColor: 'text-emerald-600',
          sparkStroke: '#059669',
          sparkFill: 'rgba(5, 150, 105, 0.14)',
          iconBg: 'bg-emerald-50 text-emerald-600',
        };

  const StatusIcon = statusBadgeMeta.icon;

  return (
    <div
      ref={rootRef}
      onClick={() => {
        if (activeTooltipId) setActiveTooltipId(null);
      }}
      className="space-y-4 sm:space-y-5"
    >
      {/* =================================================================
          1. KARTU UTAMA HEALTH COCKPIT (#0D5553) — Speedometer PAR & Aksi
      ================================================================= */}
      <div className="relative overflow-hidden rounded-2xl bg-[#0D5553] text-white p-4 sm:p-6 shadow-md border border-teal-800/60">
        {/* Subtle depth illumination layers */}
        <div
          aria-hidden="true"
          className="pointer-events-none absolute -top-24 -right-24 w-72 h-72 rounded-full bg-teal-400/10 blur-3xl"
        />
        <div
          aria-hidden="true"
          className="pointer-events-none absolute -bottom-24 -left-20 w-64 h-64 rounded-full bg-emerald-300/10 blur-3xl"
        />

        <div className="relative z-10 flex flex-col md:flex-row md:items-center gap-4 md:gap-7">
          {/* Speedometer Semi-Circle Gauge SVG */}
          <div className="flex flex-col items-center justify-center shrink-0 md:w-[236px]">
            <div className="relative w-[220px] h-[126px] select-none">
              <svg
                viewBox="0 0 220 128"
                className="w-full h-full overflow-visible"
                role="img"
                aria-label={`Speedometer PAR ${formatPct(health.parPct)}, status ${health.status}`}
              >
                {/* Background subtle arc track */}
                <path
                  d="M 26 108 A 84 84 0 0 1 194 108"
                  fill="none"
                  stroke="rgba(255,255,255,0.12)"
                  strokeWidth="14"
                  strokeLinecap="round"
                />

                {/* Zone 1: Aman (Hijau) */}
                <path
                  d="M 26 108 A 84 84 0 0 1 194 108"
                  fill="none"
                  stroke="#10b981"
                  strokeWidth="14"
                  strokeDasharray={`${Math.max(
                    0,
                    gaugeGeometry.r1 * gaugeGeometry.arcLength - 2.5
                  )} ${gaugeGeometry.arcLength}`}
                  strokeDashoffset="0"
                />

                {/* Zone 2: Waspada (Kuning/Amber) */}
                <path
                  d="M 26 108 A 84 84 0 0 1 194 108"
                  fill="none"
                  stroke="#f59e0b"
                  strokeWidth="14"
                  strokeDasharray={`${Math.max(
                    0,
                    (gaugeGeometry.r2 - gaugeGeometry.r1) *
                      gaugeGeometry.arcLength -
                      2.5
                  )} ${gaugeGeometry.arcLength}`}
                  strokeDashoffset={-(gaugeGeometry.r1 * gaugeGeometry.arcLength)}
                />

                {/* Zone 3: Kritis (Merah/Rose) */}
                <path
                  d="M 26 108 A 84 84 0 0 1 194 108"
                  fill="none"
                  stroke="#f43f5e"
                  strokeWidth="14"
                  strokeDasharray={`${Math.max(
                    0,
                    (1 - gaugeGeometry.r2) * gaugeGeometry.arcLength
                  )} ${gaugeGeometry.arcLength}`}
                  strokeDashoffset={-(gaugeGeometry.r2 * gaugeGeometry.arcLength)}
                />

                {/* Animated Speedometer Pointer sweeping along the rim */}
                <g
                  style={{
                    transformOrigin: '110px 108px',
                    transform: `rotate(${
                      mounted ? gaugeGeometry.targetAngle : -90
                    }deg)`,
                    transition:
                      'transform 900ms cubic-bezier(0.16, 1, 0.3, 1)',
                  }}
                  className="motion-reduce:transition-none"
                >
                  {/* Precision needle shaft pointing toward outer rim */}
                  <line
                    x1="110"
                    y1="42"
                    x2="110"
                    y2="14"
                    stroke="#ffffff"
                    strokeWidth="3"
                    strokeLinecap="round"
                  />
                  {/* Glowing pointer ring right on the gauge arc */}
                  <circle
                    cx="110"
                    cy="24"
                    r="6.5"
                    fill="#0D5553"
                    stroke="#ffffff"
                    strokeWidth="3"
                  />
                </g>

                {/* Subtle scale edge labels */}
                <text
                  x="22"
                  y="124"
                  textAnchor="middle"
                  fill="rgba(207,250,254,0.65)"
                  fontSize="9"
                  fontWeight="700"
                  className="font-mono"
                >
                  0%
                </text>
                <text
                  x="198"
                  y="124"
                  textAnchor="middle"
                  fill="rgba(254,205,211,0.75)"
                  fontSize="9"
                  fontWeight="700"
                  className="font-mono"
                >
                  &gt;{gaugeGeometry.waspadaMax}%
                </text>
              </svg>

              {/* Center Big PAR % & Dynamic Status Pill */}
              <div className="absolute inset-x-0 bottom-1 flex flex-col items-center justify-end text-center pointer-events-none">
                <div className="text-2xl sm:text-[28px] font-extrabold font-mono text-white tabular-nums leading-none tracking-tight">
                  {formatPct(health.parPct)}
                </div>
                <div
                  className={`mt-1.5 inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[10px] font-extrabold tracking-wide whitespace-nowrap ${statusBadgeMeta.badgeClass}`}
                >
                  <StatusIcon className="w-3 h-3 shrink-0" />
                  <span>{statusBadgeMeta.label}</span>
                </div>
              </div>
            </div>
          </div>

          {/* Right Content: Title, Concise 1–2 Line Summary & Interactive Action Pills */}
          <div className="flex-1 min-w-0 space-y-3 text-center md:text-left">
            <div className="flex flex-wrap items-center justify-center md:justify-between gap-2">
              <div className="inline-flex items-center gap-2">
                <Compass className="w-4 h-4 text-teal-200 shrink-0" />
                <h2 className="text-base sm:text-lg font-extrabold tracking-tight font-display text-white">
                  Cek Kondisi Cabang
                </h2>
              </div>
              <span className="text-[11px] font-semibold text-teal-100/80 tabular-nums">
                {report.scopeLabel}
              </span>
            </div>

            <p className="text-xs sm:text-sm text-teal-50/90 leading-relaxed max-w-2xl mx-auto md:mx-0">
              {cockpitSummaryLine}
            </p>

            {/* PC / Tablet Interactive Action Pills */}
            <div className="hidden md:flex flex-wrap items-center gap-2 pt-0.5">
              <button
                type="button"
                onClick={() => setActiveActionModal('tpk')}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full bg-white/12 hover:bg-white/22 active:scale-[0.98] border border-white/20 text-xs font-bold text-white transition-all duration-150 cursor-pointer whitespace-nowrap"
              >
                <span>Fokus TPK</span>
                <ArrowUpRight className="w-3.5 h-3.5 text-teal-200" />
              </button>
              <button
                type="button"
                onClick={() => setActiveActionModal('tanggung_renteng')}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full bg-white/12 hover:bg-white/22 active:scale-[0.98] border border-white/20 text-xs font-bold text-white transition-all duration-150 cursor-pointer whitespace-nowrap"
              >
                <span>Tanggung Renteng</span>
                <ArrowUpRight className="w-3.5 h-3.5 text-emerald-200" />
              </button>
              <button
                type="button"
                onClick={() => setActiveActionModal('recovery_center')}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full bg-white/12 hover:bg-white/22 active:scale-[0.98] border border-white/20 text-xs font-bold text-white transition-all duration-150 cursor-pointer whitespace-nowrap"
              >
                <span>Recovery Center</span>
                <ArrowUpRight className="w-3.5 h-3.5 text-cyan-200" />
              </button>
            </div>

            {/* Mobile / HP Interactive Action Pills */}
            <div className="grid grid-cols-2 gap-2 md:hidden pt-0.5">
              <button
                type="button"
                onClick={() => setActiveActionModal('misi_hari_ini')}
                className="inline-flex items-center justify-center gap-1 px-3 py-2 rounded-full bg-white text-[#0D5553] hover:bg-teal-50 active:scale-[0.98] text-xs font-extrabold shadow-xs transition-all duration-150 cursor-pointer whitespace-nowrap min-h-[40px]"
              >
                <span>Lihat Misi Hari Ini</span>
                <ArrowUpRight className="w-3.5 h-3.5 shrink-0" />
              </button>
              <button
                type="button"
                onClick={() => setActiveActionModal('tips_par')}
                className="inline-flex items-center justify-center gap-1 px-3 py-2 rounded-full bg-white/14 hover:bg-white/22 active:scale-[0.98] border border-white/25 text-xs font-bold text-white transition-all duration-150 cursor-pointer whitespace-nowrap min-h-[40px]"
              >
                <span>Tips Turunkan PAR</span>
                <ArrowUpRight className="w-3.5 h-3.5 shrink-0 text-amber-200" />
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* =================================================================
          2. 4 KARTU KPI INTERAKTIF DENGAN GRAFIK MINI (4 Kolom PC / 2x2 HP)
      ================================================================= */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-2.5 sm:gap-3.5">
        {/* KPI 1: PAR & OS BERMASALAH + Mini Sparkline */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-3.5 sm:p-4 shadow-xs hover:border-slate-300 hover:shadow-sm transition-all flex flex-col justify-between gap-2.5 min-w-0">
          <div className="flex items-start justify-between gap-1.5">
            <span className="text-[10px] sm:text-[11px] font-bold uppercase tracking-wide text-slate-500 leading-tight">
              PAR &amp; OS Bermasalah
            </span>
            <div
              className={`w-7 h-7 sm:w-8 sm:h-8 rounded-xl flex items-center justify-center shrink-0 ${statusBadgeMeta.iconBg}`}
            >
              <StatusIcon className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
            </div>
          </div>

          <div className="space-y-1">
            <div
              className={`text-xl sm:text-2xl font-extrabold font-mono tabular-nums leading-none ${statusBadgeMeta.parValueColor}`}
            >
              {formatPct(health.parPct)}
            </div>
            <div className="flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-xs font-bold text-slate-800 tabular-nums">
              <CompactValueTooltip
                id="kpi_par_os"
                compactText={formatCompactRupiah(health.totalParAmount)}
                fullText={`OS Bermasalah: ${formatRupiah(
                  health.totalParAmount
                )} · Total OS: ${formatRupiah(health.totalOs)}`}
                activeTooltipId={activeTooltipId}
                onToggleTooltip={setActiveTooltipId}
                className="font-mono font-extrabold text-slate-800"
              />
              <span className="text-[10px] font-semibold text-slate-400 hidden sm:inline">
                / {formatCompactRupiah(health.totalOs)}
              </span>
            </div>
          </div>

          {/* Mini Sparkline SVG */}
          <div className="pt-1">
            <svg
              viewBox="0 0 104 30"
              className="w-full h-7 overflow-visible"
              aria-hidden="true"
            >
              <path
                d={parSparklinePath.area}
                fill={statusBadgeMeta.sparkFill}
                className="transition-opacity duration-700"
                style={{ opacity: mounted ? 1 : 0 }}
              />
              <path
                d={parSparklinePath.line}
                fill="none"
                stroke={statusBadgeMeta.sparkStroke}
                strokeWidth="2.2"
                strokeLinecap="round"
                strokeLinejoin="round"
                pathLength={100}
                strokeDasharray={100}
                strokeDashoffset={mounted ? 0 : 100}
                className="transition-[stroke-dashoffset] duration-700 ease-out motion-reduce:transition-none"
              />
              <circle
                cx={parSparklinePath.last.x}
                cy={parSparklinePath.last.y}
                r="3"
                fill={statusBadgeMeta.sparkStroke}
                stroke="#ffffff"
                strokeWidth="1.5"
                style={{
                  opacity: mounted ? 1 : 0,
                  transition: 'opacity 300ms ease 500ms',
                }}
              />
            </svg>
          </div>
        </div>

        {/* KPI 2: OS PERUBAHAN + Badge Kasus Selesai + Mini Bar Chart */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-3.5 sm:p-4 shadow-xs hover:border-slate-300 hover:shadow-sm transition-all flex flex-col justify-between gap-2.5 min-w-0">
          <div className="flex items-start justify-between gap-1.5">
            <span className="text-[10px] sm:text-[11px] font-bold uppercase tracking-wide text-slate-500 leading-tight">
              OS Perubahan
            </span>
            <div
              className={`w-7 h-7 sm:w-8 sm:h-8 rounded-xl flex items-center justify-center shrink-0 ${
                health.osPerubahan < 0
                  ? 'bg-emerald-50 text-emerald-700'
                  : health.osPerubahan > 0
                  ? 'bg-rose-50 text-rose-700'
                  : 'bg-slate-100 text-slate-600'
              }`}
            >
              {health.osPerubahan <= 0 ? (
                <TrendingDown className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
              ) : (
                <TrendingUp className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
              )}
            </div>
          </div>

          <div className="space-y-1.5">
            <CompactValueTooltip
              id="kpi_os_change"
              compactText={formatCompactRupiah(health.osPerubahan, true)}
              fullText={`OS Perubahan: ${formatSignedRupiahFull(
                health.osPerubahan
              )}`}
              activeTooltipId={activeTooltipId}
              onToggleTooltip={setActiveTooltipId}
              align="right"
              className={`text-lg sm:text-2xl font-extrabold font-mono tabular-nums leading-none ${
                health.osPerubahan < 0
                  ? 'text-emerald-700'
                  : health.osPerubahan > 0
                  ? 'text-rose-600'
                  : 'text-slate-800'
              }`}
            />
            <div>
              <span className="inline-flex items-center px-2 py-0.5 rounded-full bg-teal-50 border border-teal-200/80 text-[10px] sm:text-[11px] font-bold text-[#0D5553] tabular-nums whitespace-nowrap">
                {formatNumberID(health.parSelesai)} kasus selesai
              </span>
            </div>
          </div>

          {/* Mini Bar Trend Chart */}
          <div
            className="flex items-end gap-1.5 h-7 pt-1"
            aria-hidden="true"
          >
            {osChangeMiniBars.map((bar, idx) => (
              <div
                key={bar.key}
                className="flex-1 h-full flex items-end bg-slate-100/80 rounded-t-md overflow-hidden"
              >
                <div
                  className={`w-full rounded-t-md origin-bottom transition-transform duration-500 ease-out motion-reduce:transition-none ${
                    bar.isDown
                      ? 'bg-emerald-500/85'
                      : bar.isUp
                      ? 'bg-rose-500/85'
                      : 'bg-slate-400/75'
                  }`}
                  style={{
                    height: `${bar.pct}%`,
                    transform: mounted ? 'scaleY(1)' : 'scaleY(0)',
                    transitionDelay: `${idx * 55}ms`,
                  }}
                />
              </div>
            ))}
          </div>
        </div>

        {/* KPI 3: NET ANGGOTA */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-3.5 sm:p-4 shadow-xs hover:border-slate-300 hover:shadow-sm transition-all flex flex-col justify-between gap-2.5 min-w-0">
          <div className="flex items-start justify-between gap-1.5">
            <span className="text-[10px] sm:text-[11px] font-bold uppercase tracking-wide text-slate-500 leading-tight">
              Net Anggota
            </span>
            <div
              className={`w-7 h-7 sm:w-8 sm:h-8 rounded-xl flex items-center justify-center shrink-0 ${
                health.netAnggota > 0
                  ? 'bg-emerald-50 text-emerald-700'
                  : health.netAnggota < 0
                  ? 'bg-rose-50 text-rose-700'
                  : 'bg-slate-100 text-slate-600'
              }`}
            >
              <Users className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
            </div>
          </div>

          <div className="space-y-1">
            <div className="flex items-center gap-1.5">
              <span
                className={`text-xl sm:text-2xl font-extrabold font-mono tabular-nums leading-none whitespace-nowrap ${
                  health.netAnggota > 0
                    ? 'text-emerald-700'
                    : health.netAnggota < 0
                    ? 'text-rose-600'
                    : 'text-slate-800'
                }`}
              >
                {formatSignedCount(health.netAnggota)} Agt
              </span>
              {health.netAnggota > 0 ? (
                <TrendingUp className="w-4 h-4 text-emerald-600 shrink-0" />
              ) : health.netAnggota < 0 ? (
                <TrendingDown className="w-4 h-4 text-rose-500 shrink-0" />
              ) : (
                <Minus className="w-4 h-4 text-slate-400 shrink-0" />
              )}
            </div>
            <div className="text-[11px] font-semibold text-slate-500 leading-snug">
              {health.netAnggota > 0
                ? 'Anggota bertambah'
                : health.netAnggota < 0
                ? 'Anggota berkurang'
                : 'Belum ada perubahan'}
            </div>
          </div>

          {/* Subtle Net vs Target micro indicator */}
          <div className="pt-1 space-y-1">
            <div className="h-1.5 rounded-full bg-slate-100 overflow-hidden">
              <div
                className={`h-full rounded-full origin-left transition-transform duration-600 ease-out motion-reduce:transition-none ${
                  health.netAnggota > 0
                    ? 'bg-emerald-500'
                    : health.netAnggota < 0
                    ? 'bg-rose-500'
                    : 'bg-slate-300'
                }`}
                style={{
                  width: `${
                    planComparison.hasAnyPlan
                      ? Math.max(8, planComparison.netProgressPct)
                      : health.netAnggota !== 0
                      ? 45
                      : 0
                  }%`,
                  transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                }}
              />
            </div>
            <div className="flex items-center justify-between text-[10px] font-semibold text-slate-400 tabular-nums">
              <span>Target</span>
              <span>{formatSignedCount(planComparison.plannedNetAnggota)} Agt</span>
            </div>
          </div>
        </div>

        {/* KPI 4: TOTAL POIN + Mon/ADM Summary + Thin Progress Accent */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-3.5 sm:p-4 shadow-xs hover:border-slate-300 hover:shadow-sm transition-all flex flex-col justify-between gap-2.5 min-w-0">
          <div className="flex items-start justify-between gap-1.5">
            <span className="text-[10px] sm:text-[11px] font-bold uppercase tracking-wide text-slate-500 leading-tight">
              Total Poin
            </span>
            <div className="w-7 h-7 sm:w-8 sm:h-8 rounded-xl bg-teal-50 text-[#0D5553] flex items-center justify-center shrink-0">
              <Award className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
            </div>
          </div>

          <div className="space-y-1">
            <div className="text-xl sm:text-2xl font-extrabold font-mono text-[#0D5553] tabular-nums leading-none">
              {formatNumberID(Math.round(health.totalPoin))}
            </div>
            <div
              className="text-[11px] font-semibold text-slate-500 tabular-nums whitespace-nowrap"
              title={`Monitoring belum selesai: ${formatNumberID(
                health.monPending
              )} dari ${formatNumberID(
                health.monTotal
              )} · Kekurangan ADM: ${formatNumberID(health.admPending)} berkas`}
            >
              Mon: <strong className="text-slate-700">{formatNumberID(health.monPending)}</strong>{' '}
              · ADM: <strong className="text-slate-700">{formatNumberID(health.admPending)}</strong>
            </div>
          </div>

          {/* Thin Animated Monitoring Completion Progress Accent */}
          <div className="pt-1 space-y-1">
            <div className="h-1.5 rounded-full bg-slate-100 overflow-hidden">
              <div
                className="h-full rounded-full bg-gradient-to-r from-[#0D5553] to-teal-400 origin-left transition-transform duration-700 ease-out motion-reduce:transition-none"
                style={{
                  width: `${monCompletionPct}%`,
                  transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                }}
              />
            </div>
            <div className="flex items-center justify-between text-[10px] font-semibold text-slate-400 tabular-nums">
              <span>Progres Mon</span>
              <span className="text-[#0D5553] font-bold">{monCompletionPct}%</span>
            </div>
          </div>
        </div>
      </div>

      {/* =================================================================
          3. MODUL TARGET VS HASIL NYATA (Responsif PC vs Mobile Interaktif)
      ================================================================= */}
      <div className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-6 shadow-xs space-y-4">
        {/* Header Modul */}
        <div className="flex items-center justify-between gap-2 flex-nowrap">
          <div className="flex items-center gap-2.5 sm:gap-3 min-w-0">
            <div className="w-9 h-9 sm:w-10 sm:h-10 rounded-xl bg-teal-50 text-[#0D5553] flex items-center justify-center shrink-0">
              <Target className="w-4 h-4 sm:w-5 sm:h-5" />
            </div>
            <h2 className="text-sm sm:text-lg font-extrabold text-slate-900 font-display leading-tight truncate">
              Target vs Hasil Nyata
            </h2>
          </div>

          {report.scopeMode === 'BRANCH' ? (
            <div
              className={`inline-flex items-center gap-1.5 px-2.5 sm:px-3.5 py-1 sm:py-1.5 rounded-full text-[11px] sm:text-xs font-bold shrink-0 whitespace-nowrap ${
                planComparison.submittedCount >=
                  planComparison.totalExpectedStaff &&
                planComparison.totalExpectedStaff > 0
                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                  : 'bg-amber-50 text-amber-800 border border-amber-200'
              }`}
            >
              <UserCheck className="w-3.5 h-3.5 shrink-0" />
              <span className="hidden sm:inline tabular-nums">
                Kepatuhan Input: {formatNumberID(planComparison.submittedCount)}/
                {formatNumberID(planComparison.totalExpectedStaff)} Orang
              </span>
              <span className="sm:hidden tabular-nums">
                {formatNumberID(planComparison.submittedCount)}/
                {formatNumberID(planComparison.totalExpectedStaff)} Input
              </span>
            </div>
          ) : planComparison.singleStaffPlan ? (
            <div className="inline-flex items-center gap-1.5 px-2.5 sm:px-3 py-1 sm:py-1.5 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200 text-[11px] sm:text-xs font-bold shrink-0 whitespace-nowrap">
              <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
              <span>
                Target{' '}
                {planComparison.singleStaffPlan.status === 'SENT'
                  ? 'Terkirim'
                  : 'Draft'}
              </span>
            </div>
          ) : (
            <div className="inline-flex items-center gap-1.5 px-2.5 sm:px-3 py-1 sm:py-1.5 rounded-full bg-amber-50 text-amber-800 border border-amber-200 text-[11px] sm:text-xs font-bold shrink-0 whitespace-nowrap">
              <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
              <span className="hidden sm:inline">Target Bulan Ini Belum Diisi</span>
              <span className="sm:hidden">Belum Diisi</span>
            </div>
          )}
        </div>

        {/* ---------------------------------------------------------------
            TAMPILAN PC / TABLET (md: / lg:) — 3 Panel Visual Sejajar
        --------------------------------------------------------------- */}
        <div className="hidden md:grid md:grid-cols-3 gap-3.5 items-stretch">
          {/* Panel 1: Net Anggota */}
          <div className="rounded-2xl border border-slate-200/90 bg-slate-50/55 p-4 flex flex-col justify-between gap-3">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-extrabold text-slate-800">
                Net Anggota
              </span>
              <span
                className={`px-2.5 py-0.5 rounded-full text-[11px] font-bold whitespace-nowrap ${
                  TONE_PILL_STYLE[planComparison.netTone].pill
                }`}
              >
                {planComparison.netStatusLabel}
              </span>
            </div>

            <div className="flex items-end justify-between gap-2">
              <div>
                <div className="text-[11px] font-semibold text-slate-500">
                  Hasil Nyata
                </div>
                <div className="text-2xl font-extrabold font-mono text-slate-900 tabular-nums leading-tight mt-0.5">
                  {formatSignedCount(planComparison.actualNetAnggota)}
                </div>
              </div>
              <div className="text-right">
                <div className="text-[10px] font-semibold text-slate-500 tabular-nums">
                  Target (AM {formatNumberID(planComparison.plannedAm)} − AK{' '}
                  {formatNumberID(planComparison.plannedAk)})
                </div>
                <div className="text-base font-extrabold font-mono text-slate-700 tabular-nums leading-tight mt-0.5">
                  {formatSignedCount(planComparison.plannedNetAnggota)}
                </div>
              </div>
            </div>

            {/* Horizontal Progress Bar Comparison */}
            <div className="space-y-1.5 pt-1">
              <div className="h-2.5 rounded-full bg-slate-200/80 overflow-hidden">
                <div
                  className={`h-full rounded-full origin-left transition-transform duration-700 ease-out motion-reduce:transition-none ${
                    TONE_PILL_STYLE[planComparison.netTone].bar
                  }`}
                  style={{
                    width: `${
                      planComparison.hasAnyPlan
                        ? Math.max(4, planComparison.netProgressPct)
                        : 0
                    }%`,
                    transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                  }}
                />
              </div>
              <div className="flex items-center justify-between text-[11px] font-semibold text-slate-500 tabular-nums">
                <span>Capaian dari Target</span>
                <span className="font-extrabold text-slate-800">
                  {planComparison.hasAnyPlan
                    ? `${planComparison.netProgressPct}%`
                    : '—'}
                </span>
              </div>
            </div>
          </div>

          {/* Panel 2: Perubahan PAR (Grafik Batang Perbandingan Nyata vs Target) */}
          <div className="rounded-2xl border border-slate-200/90 bg-slate-50/55 p-4 flex flex-col justify-between gap-3">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-extrabold text-slate-800">
                Perubahan PAR
              </span>
              <span
                className={`px-2.5 py-0.5 rounded-full text-[11px] font-bold whitespace-nowrap truncate max-w-[160px] ${
                  TONE_PILL_STYLE[planComparison.parTone].pill
                }`}
                title={planComparison.parStatusLabel}
              >
                {planComparison.parStatusLabel}
              </span>
            </div>

            {/* Comparison Horizontal Bars: Nyata (Rose/Emerald) vs Target (Teal) */}
            <div className="space-y-2.5">
              <div className="space-y-1">
                <div className="flex items-center justify-between gap-2 text-[11px]">
                  <span className="font-bold text-slate-600">Nyata</span>
                  <CompactValueTooltip
                    id="desk_target_par_actual"
                    compactText={formatCompactRupiah(
                      planComparison.actualOsPerubahan,
                      true
                    )}
                    fullText={formatSignedRupiahFull(
                      planComparison.actualOsPerubahan
                    )}
                    activeTooltipId={activeTooltipId}
                    onToggleTooltip={setActiveTooltipId}
                    align="right"
                    className={`font-mono font-extrabold tabular-nums ${
                      planComparison.actualOsPerubahan < 0
                        ? 'text-emerald-700'
                        : planComparison.actualOsPerubahan > 0
                        ? 'text-rose-600'
                        : 'text-slate-800'
                    }`}
                  />
                </div>
                <div className="h-2.5 rounded-full bg-slate-200/80 overflow-hidden">
                  <div
                    className={`h-full rounded-full origin-left transition-transform duration-700 ease-out motion-reduce:transition-none ${
                      planComparison.actualOsPerubahan > 0
                        ? 'bg-rose-500'
                        : planComparison.actualOsPerubahan < 0
                        ? 'bg-emerald-500'
                        : 'bg-slate-400'
                    }`}
                    style={{
                      width: `${parComparisonBars.actualBarPct}%`,
                      transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                    }}
                  />
                </div>
              </div>

              <div className="space-y-1">
                <div className="flex items-center justify-between gap-2 text-[11px]">
                  <span className="font-bold text-slate-600">Target</span>
                  <span className="inline-flex items-center gap-1 tabular-nums">
                    <CompactValueTooltip
                      id="desk_target_par_plan"
                      compactText={formatCompactRupiah(
                        planComparison.plannedNetParOs,
                        true
                      )}
                      fullText={`${formatSignedRupiahFull(
                        planComparison.plannedNetParOs
                      )} (${formatSignedCount(
                        planComparison.plannedNetParAgt
                      )} Agt)`}
                      activeTooltipId={activeTooltipId}
                      onToggleTooltip={setActiveTooltipId}
                      align="right"
                      className="font-mono font-extrabold text-[#0D5553]"
                    />
                    <span className="text-[10px] font-semibold text-slate-400">
                      ({formatSignedCount(planComparison.plannedNetParAgt)} Agt)
                    </span>
                  </span>
                </div>
                <div className="h-2.5 rounded-full bg-slate-200/80 overflow-hidden">
                  <div
                    className="h-full rounded-full bg-[#0D5553] origin-left transition-transform duration-700 ease-out motion-reduce:transition-none"
                    style={{
                      width: `${parComparisonBars.targetBarPct}%`,
                      transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                      transitionDelay: '90ms',
                    }}
                  />
                </div>
              </div>
            </div>

            <div className="pt-2 border-t border-slate-200/80 flex items-center justify-between text-[11px] font-semibold text-slate-500 tabular-nums">
              <span>PAR Selesai</span>
              <span className="font-extrabold text-slate-800">
                {formatNumberID(planComparison.actualParSelesai)} kasus
              </span>
            </div>
          </div>

          {/* Panel 3: Monitoring (Lingkaran Progres Animasi + Angka) */}
          <div className="rounded-2xl border border-slate-200/90 bg-slate-50/55 p-4 flex flex-col justify-between gap-3">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-extrabold text-slate-800">
                Monitoring
              </span>
              <span
                className={`px-2.5 py-0.5 rounded-full text-[11px] font-bold whitespace-nowrap ${
                  TONE_PILL_STYLE[planComparison.monTone].pill
                }`}
              >
                {planComparison.monStatusLabel}
              </span>
            </div>

            <div className="flex items-center gap-4">
              <ProgressRingSvg
                pct={planComparison.monProgressPct}
                size={76}
                strokeWidth={7}
                color={TONE_PILL_STYLE[planComparison.monTone].ring}
                mounted={mounted}
                centerLabel={`${planComparison.monProgressPct}%`}
                centerLabelClassName="text-sm font-extrabold font-mono text-slate-900"
              />

              <div className="flex-1 min-w-0 space-y-2">
                <div>
                  <div className="text-[11px] font-semibold text-slate-500">
                    Sudah Beres / Total
                  </div>
                  <div className="text-lg font-extrabold font-mono text-slate-900 tabular-nums leading-tight">
                    {formatNumberID(planComparison.actualMonCompleted)}
                    <span className="text-xs font-semibold text-slate-400">
                      {' '}
                      / {formatNumberID(planComparison.actualMonTotal)}
                    </span>
                  </div>
                </div>
                <div className="flex items-center justify-between text-[11px] font-semibold text-slate-500 tabular-nums">
                  <span>Target Staf</span>
                  <span className="font-extrabold text-slate-800">
                    {formatNumberID(planComparison.plannedMonitoring)}
                  </span>
                </div>
              </div>
            </div>

            <div className="pt-2 border-t border-slate-200/80 flex items-center justify-between text-[11px] font-semibold text-slate-500 tabular-nums">
              <span>Sisa Belum Selesai</span>
              <span className="font-extrabold text-slate-800">
                {formatNumberID(planComparison.actualMonPending)} item
              </span>
            </div>
          </div>
        </div>

        {/* ---------------------------------------------------------------
            TAMPILAN MOBILE / HP (< md) — 3 Lingkaran Interaktif
        --------------------------------------------------------------- */}
        <div className="md:hidden space-y-3">
          {/* 3 Tab Lingkaran Progres Mini Sejajar: Net | PAR | Mon */}
          <div
            role="tablist"
            aria-label="Pilih target untuk melihat perbandingan"
            className="grid grid-cols-3 gap-2"
          >
            {/* Ring Tab 1: Net */}
            <button
              type="button"
              role="tab"
              aria-selected={mobileTargetTab === 'net'}
              onClick={() => setMobileTargetTab('net')}
              className={`rounded-2xl border p-2.5 flex flex-col items-center justify-center gap-1.5 transition-all duration-150 cursor-pointer min-h-[92px] ${
                mobileTargetTab === 'net'
                  ? TONE_PILL_STYLE[planComparison.netTone].activeRingCard
                  : 'bg-slate-50/70 border-slate-200/90 hover:border-slate-300'
              }`}
            >
              <ProgressRingSvg
                pct={planComparison.hasAnyPlan ? planComparison.netProgressPct : 0}
                size={48}
                strokeWidth={5}
                color={TONE_PILL_STYLE[planComparison.netTone].ring}
                mounted={mounted}
                centerLabel={
                  planComparison.hasAnyPlan
                    ? `${planComparison.netProgressPct}%`
                    : '—'
                }
                centerLabelClassName="text-[11px] font-extrabold font-mono text-slate-900"
              />
              <span
                className={`text-xs font-extrabold leading-none ${
                  mobileTargetTab === 'net'
                    ? 'text-slate-900'
                    : 'text-slate-600'
                }`}
              >
                Net
              </span>
            </button>

            {/* Ring Tab 2: PAR */}
            <button
              type="button"
              role="tab"
              aria-selected={mobileTargetTab === 'par'}
              onClick={() => setMobileTargetTab('par')}
              className={`rounded-2xl border p-2.5 flex flex-col items-center justify-center gap-1.5 transition-all duration-150 cursor-pointer min-h-[92px] ${
                mobileTargetTab === 'par'
                  ? TONE_PILL_STYLE[planComparison.parTone].activeRingCard
                  : 'bg-slate-50/70 border-slate-200/90 hover:border-slate-300'
              }`}
            >
              <ProgressRingSvg
                pct={parComparisonBars.ringPct}
                size={48}
                strokeWidth={5}
                color={TONE_PILL_STYLE[planComparison.parTone].ring}
                mounted={mounted}
                centerLabel={`${parComparisonBars.ringPct}%`}
                centerLabelClassName="text-[11px] font-extrabold font-mono text-slate-900"
              />
              <span
                className={`text-xs font-extrabold leading-none ${
                  mobileTargetTab === 'par'
                    ? 'text-slate-900'
                    : 'text-slate-600'
                }`}
              >
                PAR
              </span>
            </button>

            {/* Ring Tab 3: Mon */}
            <button
              type="button"
              role="tab"
              aria-selected={mobileTargetTab === 'mon'}
              onClick={() => setMobileTargetTab('mon')}
              className={`rounded-2xl border p-2.5 flex flex-col items-center justify-center gap-1.5 transition-all duration-150 cursor-pointer min-h-[92px] ${
                mobileTargetTab === 'mon'
                  ? TONE_PILL_STYLE[planComparison.monTone].activeRingCard
                  : 'bg-slate-50/70 border-slate-200/90 hover:border-slate-300'
              }`}
            >
              <ProgressRingSvg
                pct={planComparison.monProgressPct}
                size={48}
                strokeWidth={5}
                color={TONE_PILL_STYLE[planComparison.monTone].ring}
                mounted={mounted}
                centerLabel={`${planComparison.monProgressPct}%`}
                centerLabelClassName="text-[11px] font-extrabold font-mono text-slate-900"
              />
              <span
                className={`text-xs font-extrabold leading-none ${
                  mobileTargetTab === 'mon'
                    ? 'text-slate-900'
                    : 'text-slate-600'
                }`}
              >
                Mon
              </span>
            </button>
          </div>

          {/* Detail Panel for Selected Mobile Ring Tab */}
          <div
            key={mobileTargetTab}
            className="animate-view rounded-2xl border border-slate-200/90 bg-slate-50/60 p-3.5 space-y-3"
          >
            {mobileTargetTab === 'net' && (
              <>
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs font-extrabold text-slate-800">
                    Perbandingan Net Anggota
                  </span>
                  <span
                    className={`px-2.5 py-0.5 rounded-full text-[11px] font-bold whitespace-nowrap ${
                      TONE_PILL_STYLE[planComparison.netTone].pill
                    }`}
                  >
                    {planComparison.netStatusLabel}
                  </span>
                </div>

                <div className="space-y-2">
                  <div className="space-y-1">
                    <div className="flex items-center justify-between text-xs">
                      <span className="font-semibold text-slate-600">Nyata</span>
                      <span className="font-mono font-extrabold text-slate-900 tabular-nums">
                        {formatSignedCount(planComparison.actualNetAnggota)} Agt
                      </span>
                    </div>
                    <div className="h-2.5 rounded-full bg-slate-200/80 overflow-hidden">
                      <div
                        className={`h-full rounded-full origin-left transition-transform duration-500 ease-out motion-reduce:transition-none ${
                          TONE_PILL_STYLE[planComparison.netTone].bar
                        }`}
                        style={{
                          width: `${
                            planComparison.hasAnyPlan
                              ? Math.max(6, planComparison.netProgressPct)
                              : 0
                          }%`,
                          transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                        }}
                      />
                    </div>
                  </div>

                  <div className="flex items-center justify-between text-xs pt-1 border-t border-slate-200/70 tabular-nums">
                    <span className="text-slate-500 font-semibold">
                      Target (AM {formatNumberID(planComparison.plannedAm)} − AK{' '}
                      {formatNumberID(planComparison.plannedAk)})
                    </span>
                    <span className="font-mono font-extrabold text-[#0D5553]">
                      {formatSignedCount(planComparison.plannedNetAnggota)} Agt
                    </span>
                  </div>
                </div>
              </>
            )}

            {mobileTargetTab === 'par' && (
              <>
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs font-extrabold text-slate-800">
                    Perubahan PAR
                  </span>
                  <span
                    className={`px-2.5 py-0.5 rounded-full text-[11px] font-bold whitespace-nowrap truncate max-w-[175px] ${
                      TONE_PILL_STYLE[planComparison.parTone].pill
                    }`}
                  >
                    {planComparison.parStatusLabel}
                  </span>
                </div>

                <div className="space-y-2.5">
                  <div className="space-y-1">
                    <div className="flex items-center justify-between text-xs">
                      <span className="font-semibold text-slate-600">Nyata</span>
                      <CompactValueTooltip
                        id="mob_target_par_actual"
                        compactText={formatCompactRupiah(
                          planComparison.actualOsPerubahan,
                          true
                        )}
                        fullText={formatSignedRupiahFull(
                          planComparison.actualOsPerubahan
                        )}
                        activeTooltipId={activeTooltipId}
                        onToggleTooltip={setActiveTooltipId}
                        align="right"
                        className={`font-mono font-extrabold tabular-nums ${
                          planComparison.actualOsPerubahan < 0
                            ? 'text-emerald-700'
                            : planComparison.actualOsPerubahan > 0
                            ? 'text-rose-600'
                            : 'text-slate-900'
                        }`}
                      />
                    </div>
                    <div className="h-2.5 rounded-full bg-slate-200/80 overflow-hidden">
                      <div
                        className={`h-full rounded-full origin-left transition-transform duration-500 ease-out motion-reduce:transition-none ${
                          planComparison.actualOsPerubahan > 0
                            ? 'bg-rose-500'
                            : planComparison.actualOsPerubahan < 0
                            ? 'bg-emerald-500'
                            : 'bg-slate-400'
                        }`}
                        style={{
                          width: `${parComparisonBars.actualBarPct}%`,
                          transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                        }}
                      />
                    </div>
                  </div>

                  <div className="space-y-1">
                    <div className="flex items-center justify-between text-xs">
                      <span className="font-semibold text-slate-600">
                        Target ({formatSignedCount(planComparison.plannedNetParAgt)}{' '}
                        Agt)
                      </span>
                      <CompactValueTooltip
                        id="mob_target_par_plan"
                        compactText={formatCompactRupiah(
                          planComparison.plannedNetParOs,
                          true
                        )}
                        fullText={formatSignedRupiahFull(
                          planComparison.plannedNetParOs
                        )}
                        activeTooltipId={activeTooltipId}
                        onToggleTooltip={setActiveTooltipId}
                        align="right"
                        className="font-mono font-extrabold text-[#0D5553] tabular-nums"
                      />
                    </div>
                    <div className="h-2.5 rounded-full bg-slate-200/80 overflow-hidden">
                      <div
                        className="h-full rounded-full bg-[#0D5553] origin-left transition-transform duration-500 ease-out motion-reduce:transition-none"
                        style={{
                          width: `${parComparisonBars.targetBarPct}%`,
                          transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                        }}
                      />
                    </div>
                  </div>

                  <div className="flex items-center justify-between text-xs pt-1 border-t border-slate-200/70 tabular-nums">
                    <span className="text-slate-500 font-semibold">
                      PAR Selesai
                    </span>
                    <span className="font-extrabold text-slate-800">
                      {formatNumberID(planComparison.actualParSelesai)} kasus
                    </span>
                  </div>
                </div>
              </>
            )}

            {mobileTargetTab === 'mon' && (
              <>
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs font-extrabold text-slate-800">
                    Progres Monitoring
                  </span>
                  <span
                    className={`px-2.5 py-0.5 rounded-full text-[11px] font-bold whitespace-nowrap ${
                      TONE_PILL_STYLE[planComparison.monTone].pill
                    }`}
                  >
                    {planComparison.monStatusLabel}
                  </span>
                </div>

                <div className="space-y-2">
                  <div className="space-y-1">
                    <div className="flex items-center justify-between text-xs tabular-nums">
                      <span className="font-semibold text-slate-600">
                        Sudah Beres / Total
                      </span>
                      <span className="font-mono font-extrabold text-slate-900">
                        {formatNumberID(planComparison.actualMonCompleted)} /{' '}
                        {formatNumberID(planComparison.actualMonTotal)}
                      </span>
                    </div>
                    <div className="h-2.5 rounded-full bg-slate-200/80 overflow-hidden">
                      <div
                        className={`h-full rounded-full origin-left transition-transform duration-500 ease-out motion-reduce:transition-none ${
                          TONE_PILL_STYLE[planComparison.monTone].bar
                        }`}
                        style={{
                          width: `${Math.max(4, planComparison.monProgressPct)}%`,
                          transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                        }}
                      />
                    </div>
                  </div>

                  <div className="flex items-center justify-between text-xs pt-1 border-t border-slate-200/70 tabular-nums">
                    <span className="text-slate-500 font-semibold">
                      Target Staf:{' '}
                      <strong className="text-slate-800">
                        {formatNumberID(planComparison.plannedMonitoring)}
                      </strong>
                    </span>
                    <span className="text-slate-500 font-semibold">
                      Sisa:{' '}
                      <strong className="text-slate-800">
                        {formatNumberID(planComparison.actualMonPending)}
                      </strong>
                    </span>
                  </div>
                </div>
              </>
            )}
          </div>

          <p className="text-[11px] font-medium text-slate-400 text-center">
            Ketuk lingkaran di atas untuk cek target lain
          </p>
        </div>

        {/* Strip Target Resmi Manajer (1 baris indigo lembut ringkas) */}
        {planComparison.managerTargetRef.hasTarget && (
          <div className="rounded-xl bg-indigo-50/75 border border-indigo-200/80 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-x-3 gap-y-1 text-[11px] sm:text-xs">
            <span className="font-extrabold text-indigo-950 whitespace-nowrap">
              Target Resmi Manajer:
            </span>
            <div className="flex flex-wrap items-center gap-x-2.5 gap-y-0.5 text-indigo-800 font-semibold tabular-nums">
              <span>
                Net Agt{' '}
                <strong className="font-mono text-indigo-950">
                  {formatSignedCount(
                    planComparison.managerTargetRef.netAnggota
                  )}
                </strong>
              </span>
              <span className="text-indigo-300" aria-hidden="true">
                ·
              </span>
              <span>
                Monitoring{' '}
                <strong className="font-mono text-indigo-950">
                  {formatNumberID(planComparison.managerTargetRef.monitoring)}
                </strong>
              </span>
              <span className="text-indigo-300" aria-hidden="true">
                ·
              </span>
              <span className="inline-flex items-center gap-1">
                <span>OS PAR</span>
                <CompactValueTooltip
                  id="mgr_target_os_par"
                  compactText={formatCompactRupiah(
                    planComparison.managerTargetRef.outstandingPar,
                    true
                  )}
                  fullText={formatSignedRupiahFull(
                    planComparison.managerTargetRef.outstandingPar
                  )}
                  activeTooltipId={activeTooltipId}
                  onToggleTooltip={setActiveTooltipId}
                  align="right"
                  className="font-mono font-extrabold text-indigo-950"
                />
              </span>
            </div>
          </div>
        )}

        {/* Compliance Note / Single Staff Strategy Note (Preserved 100%) */}
        {report.scopeMode === 'BRANCH' ? (
          planComparison.unsubmittedStaffNames.length > 0 ? (
            <div className="rounded-xl bg-amber-50/70 border border-amber-200 px-3.5 py-2.5 text-xs text-amber-900 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <div>
                <span className="font-extrabold">
                  Staf belum isi rencana pada menu Target (
                  {formatNumberID(planComparison.unsubmittedStaffNames.length)}
                  ):
                </span>{' '}
                <span>{planComparison.unsubmittedStaffNames.join(', ')}</span>
              </div>
              {!effectiveReadOnly && onNavigate && (
                <button
                  type="button"
                  onClick={() => onNavigate('lainlain')}
                  className="text-xs font-bold text-[#0D5553] hover:underline whitespace-nowrap self-start sm:self-auto cursor-pointer"
                >
                  Buka Menu Target →
                </button>
              )}
            </div>
          ) : (
            planComparison.totalExpectedStaff > 0 && (
              <div className="rounded-xl bg-emerald-50/70 border border-emerald-200 px-3.5 py-2 text-xs font-semibold text-emerald-800 flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 shrink-0" />
                <span>
                  Mantap! Semua staf aktif cabang sudah mengisi rencana pada menu
                  Target.
                </span>
              </div>
            )
          )
        ) : planComparison.singleStaffPlan ? (
          <div className="rounded-xl bg-teal-50/60 border border-teal-200/90 p-3.5 space-y-1">
            <div className="flex items-center gap-2 text-xs font-extrabold text-[#0D5553]">
              <Quote className="w-3.5 h-3.5 shrink-0" />
              <span>Catatan Target Staf ({report.scopeLabel})</span>
            </div>
            <p className="text-xs sm:text-sm text-slate-700 leading-relaxed whitespace-pre-line">
              {planComparison.singleStaffPlan.rencanaTarget ||
                'Belum ada catatan strategi tertulis dari staf.'}
            </p>
          </div>
        ) : (
          <div className="rounded-xl bg-amber-50/70 border border-amber-200 p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="space-y-0.5">
              <div className="text-xs font-extrabold text-amber-900">
                Target Bulan Ini Belum Diisi
              </div>
              <p className="text-xs text-amber-800/90 leading-relaxed">
                {isLockedFieldStaff
                  ? 'Isi target AM, AK, PAR, dan Monitoring di menu Target agar perbandingan Target vs Hasil Nyata tampil lengkap.'
                  : `Staf ${report.scopeLabel} belum mengisi rencana target bulan ini pada menu Target.`}
              </p>
            </div>
            {!effectiveReadOnly && onNavigate && (
              <button
                type="button"
                onClick={() => onNavigate('lainlain')}
                className="px-3.5 py-2 rounded-xl bg-[#0D5553] hover:bg-[#09413f] text-white text-xs font-bold whitespace-nowrap self-start sm:self-auto cursor-pointer transition-colors"
              >
                Isi Target Sekarang
              </button>
            )}
          </div>
        )}
      </div>

      {/* =================================================================
          4. INTERACTIVE MODAL (PC) / BOTTOM-SHEET (MOBILE) AKSI CEPAT
      ================================================================= */}
      {activeModalData && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="cockpit-action-title"
          onClick={() => setActiveActionModal(null)}
          className="fixed inset-0 z-50 flex items-end md:items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-0 md:p-4 animate-view"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full md:max-w-lg bg-white rounded-t-3xl md:rounded-2xl shadow-2xl border border-slate-200 overflow-hidden max-h-[88vh] flex flex-col"
          >
            {/* Mobile Drag Handle */}
            <div className="md:hidden pt-3 pb-1 flex justify-center shrink-0">
              <div className="w-10 h-1.5 rounded-full bg-slate-300" />
            </div>

            {/* Header */}
            <div className="px-5 py-3.5 sm:py-4 border-b border-slate-100 flex items-start justify-between gap-3 shrink-0">
              <div className="space-y-1 min-w-0">
                <span
                  className={`inline-flex items-center gap-1 text-[10px] font-extrabold uppercase tracking-wider px-2 py-0.5 rounded-full ${
                    activeModalData.accent === 'rose'
                      ? 'bg-rose-50 text-rose-700 border border-rose-200'
                      : activeModalData.accent === 'emerald'
                      ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                      : activeModalData.accent === 'amber'
                      ? 'bg-amber-50 text-amber-800 border border-amber-200'
                      : 'bg-teal-50 text-[#0D5553] border border-teal-200'
                  }`}
                >
                  <Sparkles className="w-3 h-3 shrink-0" />
                  <span>{activeModalData.badge}</span>
                </span>
                <h3
                  id="cockpit-action-title"
                  className="text-base sm:text-lg font-extrabold text-slate-900 font-display leading-snug"
                >
                  {activeModalData.title}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setActiveActionModal(null)}
                aria-label="Tutup panduan"
                className="w-9 h-9 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-600 flex items-center justify-center shrink-0 cursor-pointer transition-colors"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* Body */}
            <div className="p-5 space-y-4 overflow-y-auto">
              <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                {activeModalData.summary}
              </p>

              {/* 3 Live Snapshot Metrics */}
              <div className="grid grid-cols-3 gap-2">
                {activeModalData.stats.map((st) => (
                  <div
                    key={st.label}
                    className="rounded-xl bg-slate-50 border border-slate-200/80 p-2.5 min-w-0"
                  >
                    <div className="text-[10px] font-semibold text-slate-500 leading-tight truncate">
                      {st.label}
                    </div>
                    <div className="text-xs sm:text-sm font-extrabold font-mono text-slate-900 tabular-nums mt-1 truncate">
                      {st.value}
                    </div>
                    <div className="text-[10px] font-medium text-slate-500 tabular-nums truncate mt-0.5">
                      {st.sub}
                    </div>
                  </div>
                ))}
              </div>

              {/* Action Checklist */}
              <div className="space-y-2">
                <div className="text-[11px] font-extrabold uppercase tracking-wide text-slate-500">
                  Langkah Cepat di Lapangan
                </div>
                <ul className="space-y-2">
                  {activeModalData.steps.map((step, i) => (
                    <li
                      key={i}
                      className="flex items-start gap-2.5 text-xs sm:text-[13px] text-slate-700 leading-relaxed"
                    >
                      <span className="w-5 h-5 rounded-full bg-teal-50 border border-teal-200 text-[#0D5553] text-[11px] font-extrabold flex items-center justify-center shrink-0 mt-0.5 tabular-nums">
                        {i + 1}
                      </span>
                      <span>{step}</span>
                    </li>
                  ))}
                </ul>
              </div>
            </div>

            {/* Footer Action Buttons */}
            <div className="px-5 py-3.5 border-t border-slate-100 bg-slate-50/70 flex flex-wrap items-center justify-end gap-2 shrink-0">
              {onJumpToSection && (
                <button
                  type="button"
                  onClick={() => {
                    const target = activeModalData.jumpTarget;
                    setActiveActionModal(null);
                    setTimeout(() => onJumpToSection(target), 80);
                  }}
                  className="flex-1 sm:flex-initial inline-flex items-center justify-center gap-1.5 px-3.5 py-2.5 rounded-xl bg-white hover:bg-slate-100 border border-slate-200 text-xs font-bold text-slate-700 cursor-pointer transition-colors"
                >
                  <ArrowDown className="w-3.5 h-3.5" />
                  <span>{activeModalData.jumpLabel}</span>
                </button>
              )}
              {onNavigate && (
                <button
                  type="button"
                  onClick={() => {
                    const dest = activeModalData.navView;
                    setActiveActionModal(null);
                    onNavigate(dest);
                  }}
                  className="flex-1 sm:flex-initial inline-flex items-center justify-center gap-1.5 px-4 py-2.5 rounded-xl bg-[#0D5553] hover:bg-[#09413f] text-xs font-bold text-white shadow-xs cursor-pointer transition-colors"
                >
                  <Zap className="w-3.5 h-3.5" />
                  <span>{activeModalData.navLabel}</span>
                </button>
              )}
              {!onJumpToSection && !onNavigate && (
                <button
                  type="button"
                  onClick={() => setActiveActionModal(null)}
                  className="inline-flex items-center justify-center gap-1.5 px-4 py-2 rounded-xl bg-[#0D5553] text-white text-xs font-bold cursor-pointer"
                >
                  <RefreshCw className="w-3.5 h-3.5" />
                  <span>Mengerti</span>
                </button>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

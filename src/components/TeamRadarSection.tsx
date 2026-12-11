import { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowUpRight,
  CheckCircle2,
  TrendingDown,
  Trophy,
} from 'lucide-react';
import type { ParThresholdsConfig } from '../types/branch';
import type {
  StaffEvaluationRadar,
  StaffRadarMetrics,
} from '../utils/branchAnalyticsEngine';
import { formatNumberID, formatRupiah } from '../utils/formatters';

interface TeamRadarSectionProps {
  staffRadar: StaffEvaluationRadar;
  thresholds: ParThresholdsConfig;
  effectiveSelectedStaff: string;
  onSelectStaff: (staffName: string) => void;
  onResetToBranch: () => void;
}

type MobileTeamTab = 'apresiasi' | 'pendampingan';

function formatPct(val: number, decimals = 2): string {
  const safe = Number.isFinite(val) ? val : 0;
  return `${safe.toFixed(decimals).replace('.', ',')}%`;
}

function formatSignedCount(val: number): string {
  const safe = Math.round(Number.isFinite(val) ? val : 0);
  if (safe > 0) return `+${formatNumberID(safe)}`;
  if (safe < 0) return `-${formatNumberID(Math.abs(safe))}`;
  return '0';
}

function formatSignedFullRupiah(val: number): string {
  const safe = Math.round(Number.isFinite(val) ? val : 0);
  if (safe > 0) return `+${formatRupiah(safe)}`;
  if (safe < 0) return `-${formatRupiah(Math.abs(safe))}`;
  return 'Rp 0';
}

function formatCompactSignedRupiah(val: number): string {
  const safe = Number.isFinite(val) ? val : 0;
  const abs = Math.abs(safe);
  const sign = safe > 0 ? '+' : safe < 0 ? '-' : '';

  if (abs >= 1_000_000_000) {
    const num = abs / 1_000_000_000;
    const formatted = (num >= 10 ? num.toFixed(1) : num.toFixed(2))
      .replace(/\.?0+$/, '')
      .replace('.', ',');
    return `${sign}Rp ${formatted} M`;
  }
  if (abs >= 1_000_000) {
    const num = abs / 1_000_000;
    const formatted = (num >= 100 ? num.toFixed(1) : num.toFixed(2))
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
  return formatSignedFullRupiah(safe);
}

interface CompactSignedAmtProps {
  id: string;
  value: number;
  activeTooltipId: string | null;
  onToggleTooltip: (id: string | null) => void;
  className?: string;
  align?: 'left' | 'center' | 'right';
}

function CompactSignedAmount({
  id,
  value,
  activeTooltipId,
  onToggleTooltip,
  className = '',
  align = 'center',
}: CompactSignedAmtProps) {
  const fullText = formatSignedFullRupiah(value);
  const compactText = formatCompactSignedRupiah(value);
  const isOpen = activeTooltipId === id;

  const alignClass =
    align === 'left'
      ? 'left-0'
      : align === 'right'
      ? 'right-0'
      : 'left-1/2 -translate-x-1/2';

  return (
    <span className="relative inline-flex items-center group/amt">
      <span
        role="button"
        tabIndex={0}
        title={fullText}
        onClick={(e) => {
          e.stopPropagation();
          onToggleTooltip(isOpen ? null : id);
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            e.stopPropagation();
            onToggleTooltip(isOpen ? null : id);
          }
        }}
        className={`cursor-help underline decoration-dotted decoration-current/40 underline-offset-2 ${className}`}
      >
        {compactText}
      </span>
      <span
        role="tooltip"
        className={`pointer-events-none absolute bottom-full mb-1.5 z-30 whitespace-nowrap rounded-lg bg-slate-900 px-2.5 py-1 text-[11px] font-mono font-bold text-white shadow-lg transition-all duration-150 ${alignClass} ${
          isOpen
            ? 'opacity-100 translate-y-0 scale-100'
            : 'opacity-0 translate-y-1 scale-95 group-hover/amt:opacity-100 group-hover/amt:translate-y-0 group-hover/amt:scale-100'
        }`}
      >
        {fullText}
      </span>
    </span>
  );
}

interface MiniParGaugeRingProps {
  parPct: number;
  thresholds: ParThresholdsConfig;
  mounted: boolean;
  size?: number;
}

function MiniParGaugeRing({
  parPct,
  thresholds,
  mounted,
  size = 54,
}: MiniParGaugeRingProps) {
  const safePar = Math.max(0, Number.isFinite(parPct) ? parPct : 0);
  const strokeWidth = size >= 52 ? 5.5 : 5;
  const center = size / 2;
  const radius = center - strokeWidth / 2 - 2;
  const circumference = 2 * Math.PI * radius;

  // Visual ring scale: 0% to 50% maps across full ring (capped at 100%) so 15%-35% PAR reads vividly
  const visualScaleMax = Math.max(40, thresholds.waspadaMax * 4, safePar * 1.15);
  const fillFraction = Math.min(1, Math.max(safePar > 0 ? 0.08 : 0, safePar / visualScaleMax));
  const targetOffset = circumference * (1 - fillFraction);

  const isSevere = safePar >= Math.max(20, thresholds.waspadaMax * 2);
  const isCritical = safePar > thresholds.waspadaMax;
  const isWarning = safePar >= thresholds.sehatMax;

  const strokeColor = isSevere
    ? '#E11D48' // Crimson red
    : isCritical
    ? '#EA580C' // Vibrant orange-red
    : isWarning
    ? '#D97706' // Amber
    : '#059669'; // Emerald

  const glowColor = isSevere
    ? 'rgba(225, 29, 72, 0.30)'
    : isCritical
    ? 'rgba(234, 88, 12, 0.28)'
    : isWarning
    ? 'rgba(217, 119, 6, 0.25)'
    : 'rgba(5, 150, 105, 0.22)';

  const textColor = isSevere
    ? 'text-rose-700'
    : isCritical
    ? 'text-orange-700'
    : isWarning
    ? 'text-amber-700'
    : 'text-emerald-700';

  const compactPct =
    safePar >= 100
      ? `${Math.round(safePar)}%`
      : `${safePar.toFixed(1).replace('.', ',')}%`;

  return (
    <div
      className="relative inline-flex items-center justify-center shrink-0 select-none"
      style={{ width: size, height: size }}
      title={`PAR Staf: ${formatPct(safePar, 2)}`}
    >
      <svg
        width={size}
        height={size}
        viewBox={`0 0 ${size} ${size}`}
        className="-rotate-90 overflow-visible"
        aria-hidden="true"
      >
        <circle
          cx={center}
          cy={center}
          r={radius}
          fill="none"
          stroke="#F1F5F9"
          strokeWidth={strokeWidth}
        />
        <circle
          cx={center}
          cy={center}
          r={radius}
          fill="none"
          stroke={strokeColor}
          strokeWidth={strokeWidth}
          strokeLinecap="round"
          strokeDasharray={circumference}
          strokeDashoffset={mounted ? targetOffset : circumference}
          className="transition-[stroke-dashoffset] duration-700 ease-out motion-reduce:transition-none"
          style={{
            filter: `drop-shadow(0 0 4px ${glowColor})`,
          }}
        />
      </svg>
      <span
        className={`absolute inset-0 flex items-center justify-center font-extrabold tabular-nums tracking-tight ${
          size >= 52 ? 'text-[11px]' : 'text-[10px]'
        } ${textColor}`}
      >
        {compactPct}
      </span>
    </div>
  );
}

interface SupervisionIndicator {
  key: string;
  label: string;
  tone: 'rose' | 'orange' | 'amber';
  rupiahValue?: number;
}

function buildStaffIndicators(
  staf: StaffRadarMetrics,
  thresholds: ParThresholdsConfig
): SupervisionIndicator[] {
  const pills: SupervisionIndicator[] = [];

  if (staf.parPct >= thresholds.sehatMax) {
    pills.push({
      key: 'par',
      label: `PAR ${formatPct(staf.parPct, 2)}`,
      tone: staf.parPct > thresholds.waspadaMax ? 'rose' : 'amber',
    });
  }

  if (staf.monPending > 0) {
    pills.push({
      key: 'mon',
      label: `${formatNumberID(staf.monPending)} Mon`,
      tone: 'amber',
    });
  }

  if (staf.osPerubahan > 0) {
    pills.push({
      key: 'os',
      label: formatCompactSignedRupiah(staf.osPerubahan),
      tone: 'orange',
      rupiahValue: staf.osPerubahan,
    });
  }

  if (staf.netAnggota < 0) {
    pills.push({
      key: 'net',
      label: `Net ${formatSignedCount(staf.netAnggota)}`,
      tone: 'rose',
    });
  }

  // Fallback if somehow none of the 4 triggered
  if (pills.length === 0) {
    pills.push({
      key: 'par-fallback',
      label: `PAR ${formatPct(staf.parPct, 2)}`,
      tone: 'amber',
    });
  }

  return pills;
}

export function TeamRadarSection({
  staffRadar,
  thresholds,
  effectiveSelectedStaff,
  onSelectStaff,
  onResetToBranch,
}: TeamRadarSectionProps) {
  const { topPointStaff, bestOsReductionStaff, prioritySupervision } = staffRadar;

  const isSameWinner = useMemo(() => {
    if (!topPointStaff || !bestOsReductionStaff) return false;
    return (
      topPointStaff.nama.trim().toLowerCase() ===
      bestOsReductionStaff.nama.trim().toLowerCase()
    );
  }, [topPointStaff, bestOsReductionStaff]);

  const appreciationCount = useMemo(() => {
    if (topPointStaff && bestOsReductionStaff) {
      return isSameWinner ? 1 : 2;
    }
    return topPointStaff || bestOsReductionStaff ? 1 : 0;
  }, [topPointStaff, bestOsReductionStaff, isSameWinner]);

  const supervisionCount = prioritySupervision.length;

  const [mobileTab, setMobileTab] = useState<MobileTeamTab>(
    supervisionCount > 0 ? 'pendampingan' : 'apresiasi'
  );
  const [activeTooltipId, setActiveTooltipId] = useState<string | null>(null);
  const [mounted, setMounted] = useState(false);

  useEffect(() => {
    setMounted(false);
    const raf = window.requestAnimationFrame(() => {
      setMounted(true);
    });
    return () => window.cancelAnimationFrame(raf);
  }, [
    topPointStaff?.nama,
    bestOsReductionStaff?.nama,
    prioritySupervision.length,
    mobileTab,
  ]);

  const handleOpenStaffDetail = (staffName: string) => {
    onSelectStaff(staffName);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const renderAppreciationContent = (prefix: string) => {
    if (!topPointStaff && !bestOsReductionStaff) {
      return (
        <div className="rounded-xl bg-slate-50 border border-slate-200 p-4 text-xs text-slate-500 text-center">
          Belum ada data kinerja staf yang tercatat.
        </div>
      );
    }

    // Combined 1 spotlight card when the same staff wins both Top Points & Best PAR Reduction
    if (isSameWinner && topPointStaff && bestOsReductionStaff) {
      const staff = topPointStaff;
      return (
        <div
          role="button"
          tabIndex={0}
          onClick={() => handleOpenStaffDetail(staff.nama)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') {
              e.preventDefault();
              handleOpenStaffDetail(staff.nama);
            }
          }}
          className="group/win relative rounded-2xl bg-gradient-to-br from-emerald-50/90 via-white to-teal-50/40 border border-emerald-200/90 hover:border-emerald-300 p-4 shadow-2xs hover:shadow-sm transition-all duration-200 cursor-pointer space-y-3"
        >
          <div className="flex items-start justify-between gap-3">
            <div className="flex items-center gap-3 min-w-0">
              <div className="w-11 h-11 rounded-2xl bg-gradient-to-br from-amber-400 via-amber-500 to-yellow-500 text-white flex items-center justify-center shrink-0 shadow-md shadow-amber-400/35">
                <Trophy className="w-5 h-5" />
              </div>
              <div className="min-w-0">
                <div className="text-[11px] font-bold text-emerald-700">
                  Bintang Cabang · 2 Pencapaian
                </div>
                <div className="text-base font-extrabold text-slate-900 truncate">
                  {staff.nama}
                </div>
              </div>
            </div>

            <span className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-white/90 border border-emerald-200 text-emerald-700 group-hover/win:bg-emerald-600 group-hover/win:text-white group-hover/win:border-emerald-600 text-[11px] font-bold whitespace-nowrap shrink-0 transition-colors">
              <span className="hidden sm:inline">Lihat Detail</span>
              <span className="sm:hidden">Detail</span>
              <ArrowUpRight className="w-3.5 h-3.5" />
            </span>
          </div>

          {/* 2 Achievement Badges */}
          <div className="flex flex-wrap items-center gap-2">
            <span className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-600 text-white text-xs font-extrabold tabular-nums shadow-xs">
              <Trophy className="w-3.5 h-3.5 text-amber-300 shrink-0" />
              <span>
                {formatNumberID(Math.round(staff.totalPoin))} Poin · Tertinggi
              </span>
            </span>

            <span className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#0D5553] text-white text-xs font-extrabold tabular-nums shadow-xs">
              <TrendingDown className="w-3.5 h-3.5 text-emerald-300 shrink-0" />
              <CompactSignedAmount
                id={`${prefix}-both-os`}
                value={staff.osPerubahan}
                activeTooltipId={activeTooltipId}
                onToggleTooltip={setActiveTooltipId}
                className="text-white"
                align="left"
              />
              <span className="text-teal-100 font-bold">· PAR Terbaik</span>
            </span>
          </div>

          {/* Compact Sub-info */}
          <div className="flex flex-wrap items-center gap-x-2 gap-y-1 text-xs font-semibold text-slate-600 tabular-nums pt-1 border-t border-emerald-100">
            <span>
              Net{' '}
              <strong
                className={
                  staff.netAnggota >= 0 ? 'text-emerald-700' : 'text-rose-700'
                }
              >
                {formatSignedCount(staff.netAnggota)}
              </strong>
            </span>
            <span className="text-slate-300" aria-hidden="true">
              ·
            </span>
            <span>
              PAR{' '}
              <strong className="text-slate-800">
                {formatPct(staff.parPct, 2)}
              </strong>
            </span>
            <span className="text-slate-300" aria-hidden="true">
              ·
            </span>
            <span>
              <strong className="text-slate-800">
                {formatNumberID(staff.parSelesai)}
              </strong>{' '}
              kasus selesai
            </span>
          </div>
        </div>
      );
    }

    // Separate spotlight cards when Top Point Staff and Best PAR Reduction Staff are different
    return (
      <div className="space-y-2.5">
        {topPointStaff && (
          <div
            role="button"
            tabIndex={0}
            onClick={() => handleOpenStaffDetail(topPointStaff.nama)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                handleOpenStaffDetail(topPointStaff.nama);
              }
            }}
            className="group/win rounded-2xl bg-gradient-to-br from-emerald-50/85 via-white to-white border border-emerald-200/85 hover:border-emerald-300 p-3.5 transition-all duration-200 cursor-pointer space-y-2.5"
          >
            <div className="flex items-center justify-between gap-2.5">
              <div className="flex items-center gap-2.5 min-w-0">
                <div className="w-9 h-9 rounded-xl bg-gradient-to-br from-amber-400 to-amber-500 text-white flex items-center justify-center shrink-0 shadow-sm shadow-amber-400/35">
                  <Trophy className="w-4 h-4" />
                </div>
                <div className="min-w-0">
                  <div className="text-sm font-extrabold text-slate-900 truncate">
                    {topPointStaff.nama}
                  </div>
                  <div className="text-[11px] font-semibold text-slate-600 tabular-nums">
                    Net {formatSignedCount(topPointStaff.netAnggota)} · PAR{' '}
                    {formatPct(topPointStaff.parPct, 2)} ·{' '}
                    {formatNumberID(topPointStaff.parSelesai)} kasus selesai
                  </div>
                </div>
              </div>

              <span className="inline-flex items-center gap-0.5 text-[11px] font-bold text-emerald-700 group-hover/win:text-emerald-800 whitespace-nowrap shrink-0">
                <span>Detail</span>
                <ArrowUpRight className="w-3.5 h-3.5 transition-transform group-hover/win:translate-x-0.5 group-hover/win:-translate-y-0.5" />
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-emerald-600 text-white text-xs font-extrabold tabular-nums">
                <Trophy className="w-3.5 h-3.5 text-amber-300 shrink-0" />
                <span>
                  {formatNumberID(Math.round(topPointStaff.totalPoin))} Poin ·
                  Tertinggi
                </span>
              </span>
            </div>
          </div>
        )}

        {bestOsReductionStaff && (
          <div
            role="button"
            tabIndex={0}
            onClick={() => handleOpenStaffDetail(bestOsReductionStaff.nama)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                handleOpenStaffDetail(bestOsReductionStaff.nama);
              }
            }}
            className="group/win rounded-2xl bg-gradient-to-br from-teal-50/85 via-white to-white border border-teal-200/85 hover:border-teal-300 p-3.5 transition-all duration-200 cursor-pointer space-y-2.5"
          >
            <div className="flex items-center justify-between gap-2.5">
              <div className="flex items-center gap-2.5 min-w-0">
                <div className="w-9 h-9 rounded-xl bg-gradient-to-br from-teal-500 to-[#0D5553] text-white flex items-center justify-center shrink-0 shadow-sm shadow-teal-600/25">
                  <TrendingDown className="w-4 h-4" />
                </div>
                <div className="min-w-0">
                  <div className="text-sm font-extrabold text-slate-900 truncate">
                    {bestOsReductionStaff.nama}
                  </div>
                  <div className="text-[11px] font-semibold text-slate-600 tabular-nums">
                    Net {formatSignedCount(bestOsReductionStaff.netAnggota)} ·
                    PAR {formatPct(bestOsReductionStaff.parPct, 2)} ·{' '}
                    {formatNumberID(bestOsReductionStaff.parSelesai)} kasus
                    selesai
                  </div>
                </div>
              </div>

              <span className="inline-flex items-center gap-0.5 text-[11px] font-bold text-[#0f5c63] group-hover/win:text-[#0D5553] whitespace-nowrap shrink-0">
                <span>Detail</span>
                <ArrowUpRight className="w-3.5 h-3.5 transition-transform group-hover/win:translate-x-0.5 group-hover/win:-translate-y-0.5" />
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-[#0D5553] text-white text-xs font-extrabold tabular-nums">
                <CompactSignedAmount
                  id={`${prefix}-best-os`}
                  value={bestOsReductionStaff.osPerubahan}
                  activeTooltipId={activeTooltipId}
                  onToggleTooltip={setActiveTooltipId}
                  className="text-white"
                  align="left"
                />
                <span className="text-teal-100 font-bold">· PAR Terbaik</span>
              </span>
            </div>
          </div>
        )}
      </div>
    );
  };

  const renderSupervisionContent = (prefix: string, compactMobile = false) => {
    if (prioritySupervision.length === 0) {
      return (
        <div className="rounded-xl bg-emerald-50/75 border border-emerald-200 p-4 flex items-center gap-2.5 text-xs text-emerald-800 font-semibold">
          <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
          <span>
            Mantap! Semua staf lagi aman dan terkendali, belum ada yang butuh
            pendampingan khusus.
          </span>
        </div>
      );
    }

    return (
      <div className="space-y-2.5">
        {prioritySupervision.map((staf) => {
          const indicators = buildStaffIndicators(staf, thresholds);
          const isSelected =
            effectiveSelectedStaff !== 'ALL' &&
            effectiveSelectedStaff.trim().toLowerCase() ===
              staf.nama.trim().toLowerCase();

          return (
            <div
              key={staf.nama}
              className={`rounded-2xl border p-3 sm:p-3.5 transition-all duration-200 flex items-center gap-3 ${
                isSelected
                  ? 'bg-rose-50/90 border-rose-300 ring-2 ring-rose-500/15'
                  : 'bg-rose-50/35 hover:bg-rose-50/65 border-rose-200/80'
              }`}
            >
              {/* Mini Circular PAR Gauge Ring */}
              <MiniParGaugeRing
                parPct={staf.parPct}
                thresholds={thresholds}
                mounted={mounted}
                size={compactMobile ? 48 : 54}
              />

              {/* Staff Name & Compact Indicator Pills */}
              <div className="min-w-0 flex-1 space-y-1.5">
                <div className="text-sm font-extrabold text-slate-900 truncate leading-tight">
                  {staf.nama}
                </div>

                <div className="flex flex-wrap items-center gap-1.5">
                  {indicators.map((pill) => {
                    const pillToneCls =
                      pill.tone === 'rose'
                        ? 'bg-rose-100/80 border-rose-200 text-rose-700'
                        : pill.tone === 'orange'
                        ? 'bg-orange-100/80 border-orange-200 text-orange-800'
                        : 'bg-amber-100/80 border-amber-200 text-amber-800';

                    return (
                      <span
                        key={pill.key}
                        className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[10px] sm:text-[11px] font-bold tabular-nums whitespace-nowrap ${pillToneCls}`}
                      >
                        {pill.rupiahValue !== undefined ? (
                          <CompactSignedAmount
                            id={`${prefix}-${staf.nama}-${pill.key}`}
                            value={pill.rupiahValue}
                            activeTooltipId={activeTooltipId}
                            onToggleTooltip={setActiveTooltipId}
                            align="center"
                          />
                        ) : (
                          pill.label
                        )}
                      </span>
                    );
                  })}
                </div>
              </div>

              {/* Action Button -> Jumps Directly to Staff Analysis */}
              <button
                type="button"
                onClick={() => handleOpenStaffDetail(staf.nama)}
                className="inline-flex items-center gap-1 px-2.5 sm:px-3 py-2 rounded-xl bg-white hover:bg-rose-600 hover:text-white border border-rose-200 hover:border-rose-600 text-rose-700 text-[11px] sm:text-xs font-extrabold whitespace-nowrap shrink-0 cursor-pointer transition-colors shadow-2xs"
              >
                <span>{compactMobile ? 'Detail' : 'Lihat Detail'}</span>
                <ArrowUpRight className="w-3.5 h-3.5 shrink-0" />
              </button>
            </div>
          );
        })}
      </div>
    );
  };

  return (
    <div
      className="space-y-3"
      onClick={() => {
        if (activeTooltipId) setActiveTooltipId(null);
      }}
    >
      {/* Section Header */}
      <div className="flex items-center justify-between gap-2">
        <h2 className="text-base sm:text-lg font-extrabold text-slate-900 font-display">
          Rapor & Pantauan Tim
        </h2>
        {effectiveSelectedStaff !== 'ALL' && (
          <button
            type="button"
            onClick={onResetToBranch}
            className="px-3 py-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold cursor-pointer transition-colors whitespace-nowrap"
          >
            Kembali ke Semua Cabang
          </button>
        )}
      </div>

      {/* PC / TABLET LAYOUT (md: / lg: — 2 Side-by-Side Cards) */}
      <div className="hidden md:grid md:grid-cols-2 gap-4 items-stretch">
        {/* Left Card: Apresiasi Kinerja Terbaik */}
        <div className="bg-white rounded-2xl border border-emerald-200/80 p-5 shadow-xs flex flex-col justify-between space-y-4">
          <div className="space-y-4">
            <div className="flex items-center justify-between gap-3">
              <div className="min-w-0">
                <h3 className="text-base font-extrabold text-slate-900 font-display">
                  Apresiasi Kinerja Terbaik
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Poin tertinggi & penurunan PAR terbaik cabang
                </p>
              </div>
              <div className="w-10 h-10 rounded-xl bg-gradient-to-br from-amber-400 to-amber-500 text-white flex items-center justify-center shrink-0 shadow-md shadow-amber-400/30">
                <Trophy className="w-5 h-5" />
              </div>
            </div>

            {renderAppreciationContent('pc')}
          </div>
        </div>

        {/* Right Card: Butuh Pendampingan Khusus */}
        <div className="bg-white rounded-2xl border border-rose-200/85 p-5 shadow-xs flex flex-col justify-between space-y-4">
          <div className="space-y-4">
            <div className="flex items-center justify-between gap-3">
              <div className="min-w-0">
                <h3 className="text-base font-extrabold text-slate-900 font-display">
                  Butuh Pendampingan Khusus
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Prioritas pendampingan (PAR tinggi, Net minus, atau sisa Monitoring)
                </p>
              </div>
              <div className="w-10 h-10 rounded-xl bg-rose-50 border border-rose-200 text-rose-600 flex items-center justify-center shrink-0">
                <AlertTriangle className="w-5 h-5" />
              </div>
            </div>

            {renderSupervisionContent('pc', false)}
          </div>
        </div>
      </div>

      {/* MOBILE LAYOUT (< md — 1 Unified Card with 2 Interactive Pill Tabs) */}
      <div className="md:hidden bg-white rounded-2xl border border-slate-200 shadow-xs overflow-hidden">
        {/* 2-Tab Pill Switcher */}
        <div className="p-2.5 bg-slate-50/90 border-b border-slate-200/80">
          <div
            role="tablist"
            aria-label="Rapor dan Pantauan Tim"
            className="grid grid-cols-2 gap-1.5 p-1 rounded-xl bg-slate-200/60"
          >
            <button
              type="button"
              role="tab"
              aria-selected={mobileTab === 'apresiasi'}
              onClick={() => setMobileTab('apresiasi')}
              className={`min-h-[40px] flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-extrabold transition-all duration-200 cursor-pointer whitespace-nowrap ${
                mobileTab === 'apresiasi'
                  ? 'bg-emerald-50 text-emerald-800 border border-emerald-200 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900 border border-transparent'
              }`}
            >
              <Trophy
                className={`w-3.5 h-3.5 shrink-0 ${
                  mobileTab === 'apresiasi'
                    ? 'text-amber-500'
                    : 'text-slate-400'
                }`}
              />
              <span>Apresiasi ({formatNumberID(appreciationCount)})</span>
            </button>

            <button
              type="button"
              role="tab"
              aria-selected={mobileTab === 'pendampingan'}
              onClick={() => setMobileTab('pendampingan')}
              className={`min-h-[40px] flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-extrabold transition-all duration-200 cursor-pointer whitespace-nowrap ${
                mobileTab === 'pendampingan'
                  ? 'bg-rose-600 text-white shadow-sm shadow-rose-500/25 border border-rose-600'
                  : 'text-slate-600 hover:text-slate-900 border border-transparent'
              }`}
            >
              <AlertTriangle
                className={`w-3.5 h-3.5 shrink-0 ${
                  mobileTab === 'pendampingan'
                    ? 'text-rose-100'
                    : 'text-slate-400'
                }`}
              />
              <span>Pendampingan ({formatNumberID(supervisionCount)})</span>
            </button>
          </div>
        </div>

        {/* Active Tab Body */}
        <div
          key={mobileTab}
          role="tabpanel"
          className="p-3.5 animate-view"
        >
          {mobileTab === 'apresiasi'
            ? renderAppreciationContent('mob')
            : renderSupervisionContent('mob', true)}
        </div>

        {/* Dynamic Bottom Helper Caption */}
        <div className="px-3.5 py-2.5 bg-slate-50/80 border-t border-slate-100 text-center">
          <button
            type="button"
            onClick={() =>
              setMobileTab((prev) =>
                prev === 'pendampingan' ? 'apresiasi' : 'pendampingan'
              )
            }
            className="text-[11px] font-semibold text-slate-500 hover:text-[#0f5c63] transition-colors cursor-pointer"
          >
            {mobileTab === 'pendampingan'
              ? 'Ketuk tab Apresiasi untuk lihat bintang cabang'
              : supervisionCount > 0
              ? 'Ketuk tab Pendampingan untuk cek staf prioritas'
              : 'Semua staf terkendali · Ketuk tab Pendampingan untuk cek status'}
          </button>
        </div>
      </div>
    </div>
  );
}

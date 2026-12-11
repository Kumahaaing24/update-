import { useEffect, useMemo, useState } from 'react';
import {
  ChevronDown,
  ChevronUp,
  FileSearch2,
  Sparkles,
} from 'lucide-react';
import type {
  ParRootCauseAnalysis,
  ParRootCauseItem,
} from '../utils/parTrafficAnalytics';
import { formatNumberID, formatRupiah } from '../utils/formatters';

interface ParRootCauseSectionProps {
  rootCause: ParRootCauseAnalysis;
  scopeKey: string;
}

interface PaletteEntry {
  stroke: string;
  glow: string;
  dotBg: string;
  barGradient: string;
  badgeBg: string;
  badgeText: string;
  activeBorder: string;
  activeBg: string;
}

const SLICE_PALETTE: PaletteEntry[] = [
  {
    stroke: '#E11D48', // Rose #1
    glow: 'rgba(225, 29, 72, 0.34)',
    dotBg: 'bg-rose-600 text-white',
    barGradient: 'from-rose-500 to-rose-600',
    badgeBg: 'bg-rose-50',
    badgeText: 'text-rose-700',
    activeBorder: 'border-rose-300 ring-2 ring-rose-500/20',
    activeBg: 'bg-rose-50/70',
  },
  {
    stroke: '#0D9488', // Teal #2
    glow: 'rgba(13, 148, 136, 0.32)',
    dotBg: 'bg-[#0f5c63] text-white',
    barGradient: 'from-teal-500 to-[#0f5c63]',
    badgeBg: 'bg-teal-50',
    badgeText: 'text-[#0f5c63]',
    activeBorder: 'border-teal-300 ring-2 ring-teal-500/20',
    activeBg: 'bg-teal-50/70',
  },
  {
    stroke: '#4F46E5', // Indigo #3
    glow: 'rgba(79, 70, 229, 0.30)',
    dotBg: 'bg-indigo-600 text-white',
    barGradient: 'from-indigo-500 to-indigo-600',
    badgeBg: 'bg-indigo-50',
    badgeText: 'text-indigo-700',
    activeBorder: 'border-indigo-300 ring-2 ring-indigo-500/20',
    activeBg: 'bg-indigo-50/70',
  },
  {
    stroke: '#D97706', // Amber #4
    glow: 'rgba(217, 119, 6, 0.30)',
    dotBg: 'bg-amber-600 text-white',
    barGradient: 'from-amber-400 to-amber-600',
    badgeBg: 'bg-amber-50',
    badgeText: 'text-amber-800',
    activeBorder: 'border-amber-300 ring-2 ring-amber-500/20',
    activeBg: 'bg-amber-50/70',
  },
  {
    stroke: '#7C3AED', // Violet #5
    glow: 'rgba(124, 58, 237, 0.30)',
    dotBg: 'bg-violet-600 text-white',
    barGradient: 'from-violet-500 to-purple-600',
    badgeBg: 'bg-violet-50',
    badgeText: 'text-violet-700',
    activeBorder: 'border-violet-300 ring-2 ring-violet-500/20',
    activeBg: 'bg-violet-50/70',
  },
  {
    stroke: '#0284C7', // Sky #6
    glow: 'rgba(2, 132, 199, 0.28)',
    dotBg: 'bg-sky-600 text-white',
    barGradient: 'from-sky-500 to-sky-600',
    badgeBg: 'bg-sky-50',
    badgeText: 'text-sky-700',
    activeBorder: 'border-sky-300 ring-2 ring-sky-500/20',
    activeBg: 'bg-sky-50/70',
  },
  {
    stroke: '#475569', // Slate fallback / Others
    glow: 'rgba(71, 85, 105, 0.26)',
    dotBg: 'bg-slate-600 text-white',
    barGradient: 'from-slate-500 to-slate-600',
    badgeBg: 'bg-slate-100',
    badgeText: 'text-slate-700',
    activeBorder: 'border-slate-300 ring-2 ring-slate-400/20',
    activeBg: 'bg-slate-100/80',
  },
];

const OTHERS_KEY = '__PAR_ROOT_CAUSE_OTHERS__';

function getPalette(index: number): PaletteEntry {
  return SLICE_PALETTE[index % SLICE_PALETTE.length];
}

function formatCompactRupiah(val: number): string {
  const safe = Number.isFinite(val) ? val : 0;
  const abs = Math.abs(safe);
  const sign = safe < 0 ? '-' : '';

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
      num >= 100 ? Math.round(num).toString() : num.toFixed(1).replace(/\.0$/, '')
    ).replace('.', ',');
    return `${sign}Rp ${formatted} Rb`;
  }
  return formatRupiah(safe);
}

function formatPctOneDec(val: number): string {
  const safe = Number.isFinite(val) ? val : 0;
  return `${safe.toFixed(1).replace('.', ',')}%`;
}

interface EnrichedReason extends ParRootCauseItem {
  rank: number;
  osSharePct: number;
  palette: PaletteEntry;
}

interface DonutSegment {
  key: string;
  label: string;
  cases: number;
  totalOs: number;
  pct: number;
  palette: PaletteEntry;
  isOthers?: boolean;
}

interface RoundedDonutProps {
  size: number;
  strokeWidth: number;
  segments: DonutSegment[];
  totalOs: number;
  activeKey: string | null;
  mounted: boolean;
  onHoverKey: (key: string | null) => void;
  onTapKey: (key: string) => void;
  showCenterTooltip: boolean;
  compactCenter?: boolean;
}

function RoundedDonutChart({
  size,
  strokeWidth,
  segments,
  totalOs,
  activeKey,
  mounted,
  onHoverKey,
  onTapKey,
  showCenterTooltip,
  compactCenter = false,
}: RoundedDonutProps) {
  const [showTotalFull, setShowTotalFull] = useState(false);

  const center = size / 2;
  const radius = center - strokeWidth / 2 - 4;
  const circumference = 2 * Math.PI * radius;

  const positiveSegments = segments.filter((s) => s.pct > 0);
  const segCount = positiveSegments.length;
  // Gap in px along circumference so round linecaps don't collide
  const rawGapPx = segCount > 1 ? Math.min(strokeWidth * 0.92, (circumference / segCount) * 0.34) : 0;

  let cumulativeFraction = 0;
  const computedArcs = positiveSegments.map((seg) => {
    const fraction = Math.max(0, Math.min(1, seg.pct / 100));
    const startOffset = cumulativeFraction * circumference;
    cumulativeFraction += fraction;

    const rawArcLen = fraction * circumference;
    const drawLen =
      segCount === 1
        ? circumference
        : Math.max(2, rawArcLen - rawGapPx);
    const dashOffset = -(startOffset + (segCount > 1 ? rawGapPx / 2 : 0));

    return {
      ...seg,
      drawLen,
      dashOffset,
    };
  });

  const activeSeg = useMemo(
    () => segments.find((s) => s.key === activeKey) || null,
    [segments, activeKey]
  );

  return (
    <div
      className="relative inline-flex items-center justify-center select-none shrink-0"
      style={{ width: size, height: size }}
      onMouseLeave={() => onHoverKey(null)}
    >
      {/* Floating Hover/Tap Tooltip (Desktop/Tablet) */}
      {showCenterTooltip && activeSeg && (
        <div
          role="tooltip"
          className="pointer-events-none absolute -top-2 left-1/2 -translate-x-1/2 -translate-y-full z-30 w-max max-w-[240px] rounded-xl bg-slate-900/95 text-white px-3 py-2 shadow-xl border border-slate-700/80 transition-all duration-150"
        >
          <div className="flex items-center gap-1.5 text-[11px] font-extrabold leading-tight">
            <span
              className="w-2 h-2 rounded-full shrink-0"
              style={{ backgroundColor: activeSeg.palette.stroke }}
            />
            <span className="tabular-nums text-amber-300 shrink-0">
              {formatPctOneDec(activeSeg.pct)}
            </span>
            <span className="text-slate-400">·</span>
            <span className="truncate">{activeSeg.label}</span>
          </div>
          <div className="mt-0.5 flex items-center justify-between gap-3 text-[11px] font-mono text-slate-200 tabular-nums">
            <span>{formatNumberID(activeSeg.cases)} kasus</span>
            <span className="font-bold text-white">
              {formatRupiah(activeSeg.totalOs)}
            </span>
          </div>
          <span className="absolute left-1/2 -bottom-1 -translate-x-1/2 w-2 h-2 rotate-45 bg-slate-900 border-r border-b border-slate-700/80" />
        </div>
      )}

      <svg
        width={size}
        height={size}
        viewBox={`0 0 ${size} ${size}`}
        className="overflow-visible -rotate-90"
        aria-label="Grafik donat komposisi OS PAR berdasarkan alasan"
      >
        {/* Subtle Base Track */}
        <circle
          cx={center}
          cy={center}
          r={radius}
          fill="none"
          stroke="#F1F5F9"
          strokeWidth={strokeWidth}
        />

        {/* Rounded-Cap Animated Segments */}
        {computedArcs.map((arc, idx) => {
          const isActive = activeKey === arc.key;
          const isDimmed = activeKey !== null && !isActive;
          const animatedLen = mounted ? arc.drawLen : 0;

          return (
            <circle
              key={arc.key}
              cx={center}
              cy={center}
              r={radius}
              fill="none"
              stroke={arc.palette.stroke}
              strokeWidth={isActive ? strokeWidth + 3.5 : strokeWidth}
              strokeLinecap={segCount === 1 ? 'butt' : 'round'}
              strokeDasharray={`${animatedLen} ${circumference}`}
              strokeDashoffset={arc.dashOffset}
              className="cursor-pointer transition-all duration-500 ease-out motion-reduce:transition-none"
              style={{
                opacity: isDimmed ? 0.34 : 1,
                filter: isActive
                  ? `drop-shadow(0 0 8px ${arc.palette.glow})`
                  : idx === 0
                  ? `drop-shadow(0 2px 5px ${arc.palette.glow})`
                  : 'drop-shadow(0 1px 2px rgba(15, 23, 42, 0.08))',
                transitionDelay: mounted ? `${idx * 45}ms` : '0ms',
              }}
              onMouseEnter={() => onHoverKey(arc.key)}
              onClick={(e) => {
                e.stopPropagation();
                onTapKey(arc.key);
              }}
            />
          );
        })}
      </svg>

      {/* Center Label */}
      <button
        type="button"
        onClick={(e) => {
          e.stopPropagation();
          setShowTotalFull((prev) => !prev);
        }}
        title={`Total OS PAR: ${formatRupiah(totalOs)}`}
        className="group/center absolute inset-0 m-auto flex flex-col items-center justify-center rounded-full text-center px-2 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#0f5c63]/40"
        style={{
          width: Math.max(60, size - strokeWidth * 2 - 14),
          height: Math.max(60, size - strokeWidth * 2 - 14),
        }}
      >
        <span
          className={`${
            compactCenter ? 'text-[9px]' : 'text-[10px]'
          } font-bold tracking-wide text-slate-500 leading-tight`}
        >
          Total OS PAR
        </span>
        <span
          className={`${
            compactCenter
              ? 'text-xs font-extrabold mt-0.5'
              : 'text-lg sm:text-xl font-extrabold mt-0.5'
          } text-slate-900 tabular-nums leading-tight tracking-tight`}
        >
          {formatCompactRupiah(totalOs)}
        </span>

        {/* Full Rupiah Tooltip for Total OS PAR */}
        <span
          role="tooltip"
          className={`pointer-events-none absolute -bottom-7 left-1/2 -translate-x-1/2 z-30 whitespace-nowrap rounded-lg bg-slate-900 px-2 py-1 text-[10px] font-mono font-bold text-white shadow-lg transition-all duration-150 ${
            showTotalFull
              ? 'opacity-100 translate-y-0'
              : 'opacity-0 translate-y-1 group-hover/center:opacity-100 group-hover/center:translate-y-0'
          }`}
        >
          {formatRupiah(totalOs)}
        </span>
      </button>
    </div>
  );
}

export function ParRootCauseSection({
  rootCause,
  scopeKey,
}: ParRootCauseSectionProps) {
  const [showAllReasons, setShowAllReasons] = useState(false);
  const [hoveredKey, setHoveredKey] = useState<string | null>(null);
  const [pinnedKey, setPinnedKey] = useState<string | null>(null);
  const [mounted, setMounted] = useState(false);

  // Reset expansion & re-trigger smooth SVG/bar animation on scope change
  useEffect(() => {
    setShowAllReasons(false);
    setHoveredKey(null);
    setPinnedKey(null);
    setMounted(false);
    const raf = window.requestAnimationFrame(() => {
      setMounted(true);
    });
    return () => window.cancelAnimationFrame(raf);
  }, [scopeKey, rootCause.totalCategorizedCases, rootCause.totalOs]);

  const activeKey = hoveredKey ?? pinnedKey;

  const enrichedItems: EnrichedReason[] = useMemo(() => {
    const denomOs = rootCause.totalOs;
    return rootCause.items.map((item, idx) => {
      const osSharePct =
        denomOs > 0 ? (item.totalOs / denomOs) * 100 : item.sharePct;
      return {
        ...item,
        rank: idx + 1,
        osSharePct,
        palette: getPalette(idx),
      };
    });
  }, [rootCause.items, rootCause.totalOs]);

  const visibleItems = useMemo(
    () => (showAllReasons ? enrichedItems : enrichedItems.slice(0, 5)),
    [enrichedItems, showAllReasons]
  );

  // Build donut segments so the ring always sums to 100% of total OS PAR
  const donutSegments: DonutSegment[] = useMemo(() => {
    if (!showAllReasons && enrichedItems.length > 5) {
      const top5: DonutSegment[] = enrichedItems.slice(0, 5).map((item) => ({
        key: item.key,
        label: item.label,
        cases: item.cases,
        totalOs: item.totalOs,
        pct: item.osSharePct,
        palette: item.palette,
      }));
      const rest = enrichedItems.slice(5);
      const restCases = rest.reduce((acc, r) => acc + r.cases, 0);
      const restOs = rest.reduce((acc, r) => acc + r.totalOs, 0);
      const restPct = Math.max(
        0,
        100 - top5.reduce((acc, r) => acc + r.pct, 0)
      );
      if (restCases > 0) {
        top5.push({
          key: OTHERS_KEY,
          label: `${formatNumberID(rest.length)} Alasan Lainnya`,
          cases: restCases,
          totalOs: restOs,
          pct: restPct,
          palette: SLICE_PALETTE[SLICE_PALETTE.length - 1],
          isOthers: true,
        });
      }
      return top5;
    }

    return enrichedItems.map((item) => ({
      key: item.key,
      label: item.label,
      cases: item.cases,
      totalOs: item.totalOs,
      pct: item.osSharePct,
      palette: item.palette,
    }));
  }, [enrichedItems, showAllReasons]);

  const activeSegment = useMemo(
    () => donutSegments.find((s) => s.key === activeKey) || null,
    [donutSegments, activeKey]
  );

  const dominantItem = enrichedItems[0] || null;

  const handleTapKey = (key: string) => {
    if (key === OTHERS_KEY) {
      setShowAllReasons(true);
      setPinnedKey(null);
      return;
    }
    setPinnedKey((prev) => (prev === key ? null : key));
  };

  return (
    <div
      className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-6 shadow-xs space-y-4"
      onClick={() => {
        if (pinnedKey) setPinnedKey(null);
      }}
    >
      {/* Header: Icon + Title left, Soft Amber Pill right */}
      <div className="flex items-center justify-between gap-2.5">
        <div className="flex items-center gap-2.5 sm:gap-3 min-w-0">
          <div className="w-9 h-9 sm:w-10 sm:h-10 rounded-xl bg-amber-50 border border-amber-200/70 text-amber-700 flex items-center justify-center shrink-0">
            <FileSearch2 className="w-4 h-4 sm:w-5 sm:h-5" />
          </div>
          <h2 className="text-base sm:text-xl font-extrabold text-slate-900 font-display truncate">
            Kenapa PAR Naik?
          </h2>
        </div>

        {rootCause.hasData && (
          <div className="inline-flex items-center px-3 py-1 rounded-full bg-amber-50 border border-amber-200 text-[11px] sm:text-xs font-bold text-amber-900 tabular-nums whitespace-nowrap shrink-0">
            <span className="sm:hidden">
              {formatNumberID(rootCause.totalCategorizedCases)} Kasus
            </span>
            <span className="hidden sm:inline">
              {formatNumberID(rootCause.totalCategorizedCases)} Kasus ·{' '}
              {formatNumberID(rootCause.items.length)} Alasan
            </span>
          </div>
        )}
      </div>

      {!rootCause.hasData ? (
        <div className="rounded-xl bg-slate-50 border border-slate-200 p-5 text-center text-xs sm:text-sm text-slate-500">
          {rootCause.conclusionText}
        </div>
      ) : (
        <>
          {/* MOBILE LAYOUT (< md): Mini Donut side-by-side with Fokus Utama, then Gradient Bar List */}
          <div className="md:hidden space-y-3.5">
            <div className="flex items-center gap-3">
              <RoundedDonutChart
                size={114}
                strokeWidth={14}
                segments={donutSegments}
                totalOs={rootCause.totalOs}
                activeKey={activeKey}
                mounted={mounted}
                onHoverKey={setHoveredKey}
                onTapKey={handleTapKey}
                showCenterTooltip={false}
                compactCenter
              />

              {/* Kotak Sorotan Fokus Utama (Kuning Lembut 1-2 Baris) */}
              {dominantItem && (
                <div className="flex-1 min-w-0 rounded-xl bg-amber-50/90 border border-amber-200/90 p-3 space-y-1">
                  <div className="inline-flex items-center gap-1 text-[10px] font-extrabold uppercase tracking-wider text-amber-800">
                    <Sparkles className="w-3 h-3 text-amber-600 shrink-0" />
                    <span>Fokus Utama</span>
                  </div>
                  <p className="text-xs font-extrabold text-amber-950 leading-snug line-clamp-2">
                    {dominantItem.label}{' '}
                    <span
                      title={formatRupiah(dominantItem.totalOs)}
                      className="text-rose-700 tabular-nums whitespace-nowrap"
                    >
                      ({formatCompactRupiah(dominantItem.totalOs)})
                    </span>
                  </p>
                  <div className="text-[11px] font-semibold text-amber-800/90 tabular-nums">
                    {formatNumberID(dominantItem.cases)} kasus ·{' '}
                    {formatPctOneDec(dominantItem.osSharePct)} OS PAR
                  </div>
                </div>
              )}
            </div>

            {/* Active Segment Tooltip Banner on Mobile (never clips off screen!) */}
            {activeSegment && (
              <div className="rounded-xl bg-slate-900 text-white px-3 py-2 flex items-center justify-between gap-2 text-xs shadow-sm animate-view">
                <div className="flex items-center gap-2 min-w-0">
                  <span
                    className="w-2.5 h-2.5 rounded-full shrink-0"
                    style={{ backgroundColor: activeSegment.palette.stroke }}
                  />
                  <span className="font-extrabold text-amber-300 tabular-nums shrink-0">
                    {formatPctOneDec(activeSegment.pct)}
                  </span>
                  <span className="text-slate-400">·</span>
                  <span className="font-semibold truncate">
                    {activeSegment.label}
                  </span>
                </div>
                <span className="font-mono font-bold text-white tabular-nums shrink-0 text-[11px]">
                  {formatRupiah(activeSegment.totalOs)}
                </span>
              </div>
            )}

            {/* Daftar Bar Gradien Interaktif (Mobile) */}
            <div className="space-y-2">
              {visibleItems.map((reason) => {
                const isActive = activeKey === reason.key;
                const barWidth = mounted
                  ? Math.max(5, Math.min(100, reason.osSharePct))
                  : 0;

                return (
                  <div
                    key={reason.key}
                    role="button"
                    tabIndex={0}
                    onClick={(e) => {
                      e.stopPropagation();
                      handleTapKey(reason.key);
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' || e.key === ' ') {
                        e.preventDefault();
                        handleTapKey(reason.key);
                      }
                    }}
                    className={`rounded-xl border p-2.5 transition-all duration-200 cursor-pointer ${
                      isActive
                        ? `${reason.palette.activeBorder} ${reason.palette.activeBg}`
                        : 'border-slate-200/90 bg-slate-50/45 hover:bg-slate-50'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <div className="flex items-center gap-2 min-w-0">
                        <span
                          className={`w-5 h-5 rounded-md text-[10px] font-extrabold inline-flex items-center justify-center shrink-0 ${reason.palette.dotBg}`}
                        >
                          {reason.rank}
                        </span>
                        <span className="text-xs font-extrabold text-slate-900 truncate">
                          {reason.label}
                        </span>
                      </div>

                      <div className="relative flex items-center gap-1 text-[11px] font-bold text-slate-700 tabular-nums shrink-0 whitespace-nowrap">
                        <span className="text-slate-500 font-semibold">
                          {formatNumberID(reason.cases)} kasus ·
                        </span>
                        <span
                          title={formatRupiah(reason.totalOs)}
                          className="font-extrabold text-slate-900"
                        >
                          {formatCompactRupiah(reason.totalOs)}
                        </span>
                      </div>
                    </div>

                    <div className="mt-2 flex items-center gap-2">
                      <div className="h-2 flex-1 rounded-full bg-slate-200/80 overflow-hidden">
                        <div
                          className={`h-full rounded-full bg-gradient-to-r ${reason.palette.barGradient} transition-all duration-500 ease-out motion-reduce:transition-none`}
                          style={{ width: `${barWidth}%` }}
                        />
                      </div>
                      <span
                        className={`text-[10px] font-extrabold tabular-nums w-10 text-right shrink-0 ${reason.palette.badgeText}`}
                      >
                        {formatPctOneDec(reason.osSharePct)}
                      </span>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* PC / TABLET LAYOUT (md:): 2 Columns — Donut + Legend Left, Fokus Utama + Gradient Bars Right */}
          <div className="hidden md:grid md:grid-cols-12 gap-6 items-start">
            {/* Left Column: Rounded Donut + Interactive Legend */}
            <div className="md:col-span-5 flex flex-col items-center justify-center rounded-2xl bg-slate-50/70 border border-slate-200/75 p-5 space-y-4">
              <div className="pt-2">
                <RoundedDonutChart
                  size={214}
                  strokeWidth={22}
                  segments={donutSegments}
                  totalOs={rootCause.totalOs}
                  activeKey={activeKey}
                  mounted={mounted}
                  onHoverKey={setHoveredKey}
                  onTapKey={handleTapKey}
                  showCenterTooltip
                />
              </div>

              {/* Interactive Color Legend */}
              <div className="w-full space-y-1.5 pt-1 border-t border-slate-200/75">
                {donutSegments.map((seg) => {
                  const isActive = activeKey === seg.key;
                  return (
                    <button
                      key={seg.key}
                      type="button"
                      onMouseEnter={() => setHoveredKey(seg.key)}
                      onMouseLeave={() => setHoveredKey(null)}
                      onClick={(e) => {
                        e.stopPropagation();
                        handleTapKey(seg.key);
                      }}
                      className={`w-full flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg text-left transition-colors cursor-pointer ${
                        isActive
                          ? 'bg-white shadow-2xs ring-1 ring-slate-200 text-slate-900'
                          : 'hover:bg-white/70 text-slate-600'
                      }`}
                    >
                      <div className="flex items-center gap-2 min-w-0">
                        <span
                          className="w-2.5 h-2.5 rounded-full shrink-0"
                          style={{ backgroundColor: seg.palette.stroke }}
                        />
                        <span className="text-xs font-semibold truncate">
                          {seg.label}
                        </span>
                      </div>
                      <span className="text-xs font-extrabold tabular-nums text-slate-800 shrink-0">
                        {formatPctOneDec(seg.pct)}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Right Column: Fokus Utama + Gradient Ranked Bars */}
            <div className="md:col-span-7 space-y-3.5">
              {/* Kotak Sorotan Kuning Lembut 1-2 Baris */}
              {dominantItem && (
                <div className="rounded-xl bg-amber-50/90 border border-amber-200/90 px-4 py-3 flex items-start gap-2.5">
                  <Sparkles className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                  <div className="text-xs sm:text-sm text-amber-950 leading-snug">
                    <span className="font-extrabold">Fokus Utama: </span>
                    <span className="font-bold">{dominantItem.label}</span>{' '}
                    <span className="relative inline-flex items-center group/dom">
                      <span
                        title={formatRupiah(dominantItem.totalOs)}
                        className="font-extrabold text-rose-700 tabular-nums underline decoration-dotted underline-offset-2 cursor-help"
                      >
                        ({formatCompactRupiah(dominantItem.totalOs)})
                      </span>
                      <span
                        role="tooltip"
                        className="pointer-events-none absolute bottom-full left-1/2 -translate-x-1/2 mb-1.5 z-30 whitespace-nowrap rounded-lg bg-slate-900 px-2.5 py-1 text-[11px] font-mono font-bold text-white shadow-lg opacity-0 translate-y-1 group-hover/dom:opacity-100 group-hover/dom:translate-y-0 transition-all duration-150"
                      >
                        {formatRupiah(dominantItem.totalOs)}
                      </span>
                    </span>
                    <span className="text-amber-800 font-medium">
                      {' '}
                      · {formatNumberID(dominantItem.cases)} kasus (
                      {formatPctOneDec(dominantItem.osSharePct)} dari total OS
                      PAR)
                    </span>
                  </div>
                </div>
              )}

              {/* Daftar Bar Gradien Interaktif (2-Way Sync) */}
              <div className="space-y-2.5">
                {visibleItems.map((reason) => {
                  const isActive = activeKey === reason.key;
                  const barWidth = mounted
                    ? Math.max(5, Math.min(100, reason.osSharePct))
                    : 0;

                  return (
                    <div
                      key={reason.key}
                      role="button"
                      tabIndex={0}
                      onMouseEnter={() => setHoveredKey(reason.key)}
                      onMouseLeave={() => setHoveredKey(null)}
                      onClick={(e) => {
                        e.stopPropagation();
                        handleTapKey(reason.key);
                      }}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' || e.key === ' ') {
                          e.preventDefault();
                          handleTapKey(reason.key);
                        }
                      }}
                      className={`group/row rounded-xl border p-3.5 transition-all duration-200 cursor-pointer ${
                        isActive
                          ? `${reason.palette.activeBorder} ${reason.palette.activeBg} shadow-xs`
                          : 'border-slate-200/90 bg-white hover:border-slate-300 hover:bg-slate-50/70'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-3">
                        <div className="flex items-center gap-2.5 min-w-0">
                          <span
                            className={`w-6 h-6 rounded-lg text-[11px] font-extrabold inline-flex items-center justify-center shrink-0 transition-transform duration-200 ${
                              isActive ? 'scale-105' : ''
                            } ${reason.palette.dotBg}`}
                          >
                            {reason.rank}
                          </span>
                          <span className="text-sm font-extrabold text-slate-900 truncate">
                            {reason.label}
                          </span>
                        </div>

                        <div className="relative flex items-center gap-1.5 text-xs tabular-nums shrink-0 whitespace-nowrap group/amt">
                          <span className="font-semibold text-slate-500">
                            {formatNumberID(reason.cases)} kasus ·
                          </span>
                          <span
                            title={formatRupiah(reason.totalOs)}
                            className="font-extrabold text-slate-900 underline decoration-dotted decoration-slate-300 underline-offset-2"
                          >
                            {formatCompactRupiah(reason.totalOs)}
                          </span>
                          {/* Full Rupiah Hover Tooltip */}
                          <span
                            role="tooltip"
                            className="pointer-events-none absolute bottom-full right-0 mb-1.5 z-30 whitespace-nowrap rounded-lg bg-slate-900 px-2.5 py-1 text-[11px] font-mono font-bold text-white shadow-lg opacity-0 translate-y-1 group-hover/amt:opacity-100 group-hover/amt:translate-y-0 transition-all duration-150"
                          >
                            {formatRupiah(reason.totalOs)}
                          </span>
                        </div>
                      </div>

                      <div className="mt-2.5 flex items-center gap-3">
                        <div className="h-2.5 flex-1 rounded-full bg-slate-100 overflow-hidden">
                          <div
                            className={`h-full rounded-full bg-gradient-to-r ${reason.palette.barGradient} transition-all duration-500 ease-out motion-reduce:transition-none`}
                            style={{ width: `${barWidth}%` }}
                          />
                        </div>
                        <span
                          className={`px-2 py-0.5 rounded-md text-[11px] font-extrabold tabular-nums shrink-0 ${reason.palette.badgeBg} ${reason.palette.badgeText}`}
                        >
                          {formatPctOneDec(reason.osSharePct)}
                        </span>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>

          {/* Expand/Collapse Toggle when > 5 Reasons */}
          {rootCause.items.length > 5 && (
            <div className="flex justify-center pt-1">
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  setShowAllReasons((prev) => !prev);
                }}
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
                      Lihat {formatNumberID(rootCause.items.length - 5)} Alasan
                      Lainnya
                    </span>
                  </>
                )}
              </button>
            </div>
          )}
        </>
      )}
    </div>
  );
}

import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertOctagon,
  CalendarClock,
  Layers,
  ShieldAlert,
  Zap,
} from 'lucide-react';
import type { CtapRiskAnalysis } from '../utils/branchAnalyticsEngine';
import { formatNumberID, formatRupiah } from '../utils/formatters';

interface ParRiskFocusSectionProps {
  ctapRisk: CtapRiskAnalysis;
  scopeLabel: string;
}

type FocusTab = 'quickWin' | 'risikoBerat';
type MobileAnalyticsTab = 'hari' | 'produk';

const SHORT_WEEKDAY_LABELS: Record<string, string> = {
  senin: 'Sen',
  selasa: 'Sel',
  rabu: 'Rab',
  kamis: 'Kam',
  jumat: 'Jum',
};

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
    const formatted = num.toFixed(1).replace(/\.0$/, '').replace('.', ',');
    return `${sign}Rp ${formatted} Jt`;
  }
  if (abs >= 1_000) {
    const num = abs / 1_000;
    const formatted = (num >= 100 ? Math.round(num).toString() : num.toFixed(1).replace(/\.0$/, ''))
      .replace('.', ',');
    return `${sign}Rp ${formatted} Rb`;
  }
  return formatRupiah(safe);
}

function formatSharePct(val: number): string {
  const safe = Number.isFinite(val) ? val : 0;
  return `${safe.toFixed(1).replace(/\.0$/, '').replace('.', ',')}%`;
}

function getShortWeekdayLabel(label: string): string {
  const key = label.trim().toLowerCase();
  return SHORT_WEEKDAY_LABELS[key] || label.slice(0, 3);
}

interface CompactAmountProps {
  id: string;
  value: number;
  activeTooltipId: string | null;
  onToggleTooltip: (id: string | null) => void;
  className?: string;
  align?: 'left' | 'center' | 'right';
}

function CompactAmount({
  id,
  value,
  activeTooltipId,
  onToggleTooltip,
  className = '',
  align = 'center',
}: CompactAmountProps) {
  const fullText = formatRupiah(value);
  const compactText = formatCompactRupiah(value);
  const isOpen = activeTooltipId === id;

  const alignClass =
    align === 'left'
      ? 'left-0'
      : align === 'right'
      ? 'right-0'
      : 'left-1/2 -translate-x-1/2';

  return (
    <span className="relative inline-flex items-center group/amt max-w-full">
      <button
        type="button"
        title={fullText}
        onClick={(e) => {
          e.stopPropagation();
          onToggleTooltip(isOpen ? null : id);
        }}
        className={`cursor-pointer text-left decoration-dotted underline-offset-2 hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#0f5c63]/40 rounded-sm ${className}`}
      >
        {compactText}
      </button>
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

interface InteractiveParDonutProps {
  size: number;
  strokeWidth: number;
  quickWinOs: number;
  quickWinClient: number;
  quickWinPct: number;
  risikoBeratOs: number;
  risikoBeratClient: number;
  risikoBeratPct: number;
  totalParOs: number;
  totalParClient: number;
  mounted: boolean;
  highlightedSegment: FocusTab | null;
  centerFocusSegment?: FocusTab | null;
  onHoverSegment?: (seg: FocusTab | null) => void;
  onSelectSegment?: (seg: FocusTab) => void;
  activeTooltipId: string | null;
  onToggleTooltip: (id: string | null) => void;
  tooltipPrefix: string;
  compactCenter?: boolean;
}

function InteractiveParDonut({
  size,
  strokeWidth,
  quickWinOs,
  quickWinClient,
  quickWinPct,
  risikoBeratOs,
  risikoBeratClient,
  risikoBeratPct,
  totalParOs,
  totalParClient,
  mounted,
  highlightedSegment,
  centerFocusSegment = null,
  onHoverSegment,
  onSelectSegment,
  activeTooltipId,
  onToggleTooltip,
  tooltipPrefix,
  compactCenter = false,
}: InteractiveParDonutProps) {
  const center = size / 2;
  const radius = center - strokeWidth / 2 - 4;
  const circumference = 2 * Math.PI * radius;

  const combinedOs = quickWinOs + risikoBeratOs;
  const quickRatio =
    combinedOs > 0
      ? Math.max(0, Math.min(1, quickWinOs / combinedOs))
      : 0;
  const beratRatio =
    combinedOs > 0
      ? Math.max(0, Math.min(1, risikoBeratOs / combinedOs))
      : 0;

  const gapPx = quickRatio > 0 && beratRatio > 0 ? 3.5 : 0;
  const quickArc = mounted
    ? Math.max(0, quickRatio * circumference - gapPx)
    : 0;
  const beratArc = mounted
    ? Math.max(0, beratRatio * circumference - gapPx)
    : 0;

  const quickDashOffset = 0;
  const beratDashOffset = -(quickRatio * circumference);

  const centerTitle =
    centerFocusSegment === 'quickWin'
      ? 'Gas Tagih'
      : centerFocusSegment === 'risikoBerat'
      ? 'PAR Berat'
      : 'Total PAR';
  const centerValue =
    centerFocusSegment === 'quickWin'
      ? quickWinOs
      : centerFocusSegment === 'risikoBerat'
      ? risikoBeratOs
      : totalParOs;
  const centerMeta =
    centerFocusSegment === 'quickWin'
      ? `${formatNumberID(quickWinClient)} klien (${formatSharePct(quickWinPct)})`
      : centerFocusSegment === 'risikoBerat'
      ? `${formatNumberID(risikoBeratClient)} klien (${formatSharePct(risikoBeratPct)})`
      : `${formatNumberID(totalParClient)} klien`;
  const centerTitleColor =
    centerFocusSegment === 'quickWin'
      ? 'text-emerald-700'
      : centerFocusSegment === 'risikoBerat'
      ? 'text-rose-700'
      : 'text-slate-400';

  return (
    <div
      className="relative flex items-center justify-center shrink-0 select-none"
      style={{ width: size, height: size }}
    >
      <svg
        width={size}
        height={size}
        viewBox={`0 0 ${size} ${size}`}
        className="-rotate-90 overflow-visible"
        role="img"
        aria-label={`Perbandingan Gas Tagih ${formatSharePct(quickWinPct)} dan PAR Berat ${formatSharePct(risikoBeratPct)}`}
      >
        {/* Base Track */}
        <circle
          cx={center}
          cy={center}
          r={radius}
          fill="none"
          stroke="#e2e8f0"
          strokeWidth={strokeWidth}
        />

        {/* Gas Tagih Arc (Emerald) */}
        {quickRatio > 0 && (
          <circle
            cx={center}
            cy={center}
            r={radius}
            fill="none"
            stroke="#10b981"
            strokeWidth={
              highlightedSegment === 'quickWin' ? strokeWidth + 3 : strokeWidth
            }
            strokeDasharray={`${quickArc} ${circumference}`}
            strokeDashoffset={quickDashOffset}
            strokeLinecap="butt"
            className="cursor-pointer transition-all duration-700 ease-out motion-reduce:transition-none"
            style={{
              opacity: highlightedSegment === 'risikoBerat' ? 0.55 : 1,
            }}
            onMouseEnter={() => onHoverSegment?.('quickWin')}
            onMouseLeave={() => onHoverSegment?.(null)}
            onClick={() => onSelectSegment?.('quickWin')}
          />
        )}

        {/* PAR Berat Arc (Rose) */}
        {beratRatio > 0 && (
          <circle
            cx={center}
            cy={center}
            r={radius}
            fill="none"
            stroke="#f43f5e"
            strokeWidth={
              highlightedSegment === 'risikoBerat' ? strokeWidth + 3 : strokeWidth
            }
            strokeDasharray={`${beratArc} ${circumference}`}
            strokeDashoffset={beratDashOffset}
            strokeLinecap="butt"
            className="cursor-pointer transition-all duration-700 ease-out motion-reduce:transition-none"
            style={{
              opacity: highlightedSegment === 'quickWin' ? 0.55 : 1,
            }}
            onMouseEnter={() => onHoverSegment?.('risikoBerat')}
            onMouseLeave={() => onHoverSegment?.(null)}
            onClick={() => onSelectSegment?.('risikoBerat')}
          />
        )}
      </svg>

      {/* Center Value */}
      <div className="absolute inset-0 flex flex-col items-center justify-center text-center px-3 pointer-events-none">
        <span
          className={`text-[9px] sm:text-[10px] font-extrabold uppercase tracking-wider leading-none transition-colors duration-150 ${centerTitleColor}`}
        >
          {centerTitle}
        </span>
        <div className="pointer-events-auto mt-1">
          <CompactAmount
            id={`${tooltipPrefix}_donut_center`}
            value={centerValue}
            activeTooltipId={activeTooltipId}
            onToggleTooltip={onToggleTooltip}
            className={`${
              compactCenter ? 'text-xs' : 'text-sm sm:text-base'
            } font-extrabold font-mono text-slate-900 tabular-nums leading-tight`}
          />
        </div>
        <span className="text-[9px] sm:text-[10px] font-semibold text-slate-500 tabular-nums leading-tight mt-0.5 max-w-[92px] truncate">
          {centerMeta}
        </span>
      </div>
    </div>
  );
}

export function ParRiskFocusSection({
  ctapRisk,
  scopeLabel,
}: ParRiskFocusSectionProps) {
  const [mounted, setMounted] = useState(false);
  const [hoveredSegment, setHoveredSegment] = useState<FocusTab | null>(null);
  const [mobileFocusTab, setMobileFocusTab] = useState<FocusTab>('quickWin');
  const [mobileAnalyticsTab, setMobileAnalyticsTab] =
    useState<MobileAnalyticsTab>('hari');
  const [selectedDayKey, setSelectedDayKey] = useState<string | null>(null);
  const [hoveredDesktopDayKey, setHoveredDesktopDayKey] = useState<
    string | null
  >(null);
  const [activeTooltipId, setActiveTooltipId] = useState<string | null>(null);
  const containerRef = useRef<HTMLDivElement | null>(null);

  const totalParOs =
    ctapRisk.totalStatusOs > 0
      ? ctapRisk.totalStatusOs
      : ctapRisk.quickWin.os + ctapRisk.risikoBerat.os;
  const totalParClient =
    ctapRisk.totalStatusClient > 0
      ? ctapRisk.totalStatusClient
      : ctapRisk.quickWin.client + ctapRisk.risikoBerat.client;

  // Trigger smooth entrance animation when mounted or when scope/data changes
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
  }, [scopeLabel, totalParOs, ctapRisk.hasData]);

  // Dismiss any open tap tooltip when clicking outside
  useEffect(() => {
    if (!activeTooltipId) return;
    const handleOutside = (e: MouseEvent) => {
      if (
        containerRef.current &&
        !containerRef.current.contains(e.target as Node)
      ) {
        setActiveTooltipId(null);
      }
    };
    document.addEventListener('click', handleOutside);
    return () => document.removeEventListener('click', handleOutside);
  }, [activeTooltipId]);

  const maxWeekdayOs = useMemo(
    () => Math.max(1, ...ctapRisk.weekdays.map((w) => w.os)),
    [ctapRisk.weekdays]
  );

  const sortedProducts = useMemo(
    () =>
      [...ctapRisk.products].sort(
        (a, b) => b.os - a.os || b.client - a.client
      ),
    [ctapRisk.products]
  );

  const maxProductOs = useMemo(
    () => Math.max(1, ...sortedProducts.map((p) => p.os)),
    [sortedProducts]
  );

  const activeMobileDay = useMemo(() => {
    if (selectedDayKey) {
      const found = ctapRisk.weekdays.find((d) => d.key === selectedDayKey);
      if (found) return found;
    }
    return ctapRisk.peakWeekday || ctapRisk.weekdays[0] || null;
  }, [selectedDayKey, ctapRisk.weekdays, ctapRisk.peakWeekday]);

  const quickWinBreakdown = useMemo(
    () => [
      {
        key: 'belumBayar',
        label: 'Belum Bayar',
        client: ctapRisk.quickWin.belumBayarClient,
        os: ctapRisk.quickWin.belumBayarOs,
      },
      {
        key: 'tidakFull',
        label: 'Tidak Full',
        client: ctapRisk.quickWin.tidakFullClient,
        os: ctapRisk.quickWin.tidakFullOs,
      },
      {
        key: 'belumKetutup',
        label: 'Belum Ketutup',
        client: ctapRisk.quickWin.belumKetutupClient,
        os: ctapRisk.quickWin.belumKetutupOs,
      },
    ],
    [ctapRisk.quickWin]
  );

  const risikoBeratBreakdown = useMemo(
    () => [
      {
        key: 'tidakBergerak',
        label: 'Tidak Bergerak',
        client: ctapRisk.risikoBerat.tidakBergerakClient,
        os: ctapRisk.risikoBerat.tidakBergerakOs,
      },
      {
        key: 'kaburPindah',
        label: 'Kabur / Pindah',
        client: ctapRisk.risikoBerat.kaburPindahClient,
        os: ctapRisk.risikoBerat.kaburPindahOs,
      },
    ],
    [ctapRisk.risikoBerat]
  );

  const activeMobileBreakdown =
    mobileFocusTab === 'quickWin' ? quickWinBreakdown : risikoBeratBreakdown;
  const activeMobileDenom = Math.max(
    1,
    mobileFocusTab === 'quickWin'
      ? ctapRisk.quickWin.os
      : ctapRisk.risikoBerat.os
  );

  return (
    <div
      ref={containerRef}
      onClick={() => {
        if (activeTooltipId) setActiveTooltipId(null);
      }}
      className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-6 shadow-xs space-y-4 sm:space-y-5"
    >
      {/* Header Ringkas & Informatif */}
      <div className="flex items-center justify-between gap-2.5 flex-nowrap">
        <div className="flex items-center gap-2.5 sm:gap-3 min-w-0">
          <div className="w-9 h-9 sm:w-10 sm:h-10 rounded-xl bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
            <ShieldAlert className="w-4 h-4 sm:w-5 sm:h-5" />
          </div>
          <h2 className="text-sm sm:text-lg font-extrabold text-slate-900 font-display leading-tight truncate">
            Peta PAR &amp; Fokus Tagihan
          </h2>
        </div>

        {ctapRisk.hasData && ctapRisk.dominantCondition && (
          <div
            title={`Kondisi Terbanyak: ${ctapRisk.dominantCondition.label} (${formatNumberID(
              ctapRisk.dominantCondition.client
            )} klien · ${formatRupiah(ctapRisk.dominantCondition.os)})`}
            className="inline-flex items-center gap-1 px-2.5 sm:px-3.5 py-1 sm:py-1.5 rounded-full bg-rose-50 border border-rose-200/90 text-[11px] sm:text-xs font-bold text-rose-800 shrink-0 max-w-[48%] sm:max-w-none"
          >
            {/* Mobile compact pill */}
            <span className="sm:hidden truncate">
              Terbanyak:{' '}
              <span className="font-extrabold text-rose-900">
                {ctapRisk.dominantCondition.label}
              </span>
            </span>

            {/* Tablet & Desktop full pill */}
            <span className="hidden sm:inline whitespace-nowrap">
              Kondisi Terbanyak:{' '}
              <span className="font-extrabold text-rose-900">
                {ctapRisk.dominantCondition.label}
              </span>{' '}
              <span className="font-semibold text-rose-700 tabular-nums">
                ({formatNumberID(ctapRisk.dominantCondition.client)} klien ·{' '}
                {formatCompactRupiah(ctapRisk.dominantCondition.os)})
              </span>
            </span>
          </div>
        )}
      </div>

      {!ctapRisk.hasData ? (
        <div className="rounded-xl bg-slate-50 border border-slate-200 p-5 text-center text-xs sm:text-sm text-slate-500">
          Data peta PAR belum tersedia untuk cakupan{' '}
          <strong>{scopeLabel}</strong>.
        </div>
      ) : (
        <>
          {/* ==============================================================
              TAMPILAN TABLET & PC (md: / lg:) — Lebar & Komparatif
          ============================================================== */}
          <div className="hidden md:block space-y-4">
            {/* Panel Utama 3 Kolom: Gas Tagih · Grafik Donat · PAR Berat */}
            <div className="grid grid-cols-[minmax(0,1fr)_206px_minmax(0,1fr)] lg:grid-cols-[minmax(0,1.15fr)_236px_minmax(0,1.15fr)] gap-3.5 items-stretch">
              {/* Kiri: GAS TAGIH (CEPAT BAYAR) */}
              <div
                onMouseEnter={() => setHoveredSegment('quickWin')}
                onMouseLeave={() => setHoveredSegment(null)}
                className={`rounded-2xl border p-4 flex flex-col justify-between gap-3 transition-all duration-200 ${
                  hoveredSegment === 'quickWin'
                    ? 'border-emerald-300 bg-emerald-50/75 ring-2 ring-emerald-400/35 shadow-sm'
                    : 'border-emerald-200/80 bg-emerald-50/45 hover:border-emerald-300/90'
                }`}
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0">
                    <div className="text-[11px] font-extrabold text-emerald-800 tracking-wide">
                      GAS TAGIH (CEPAT BAYAR)
                    </div>
                    <div className="text-[11px] text-emerald-900/65 mt-0.5 truncate">
                      Prioritas tagih paling cepat cair
                    </div>
                  </div>
                  <div className="w-8 h-8 rounded-xl bg-emerald-100 text-emerald-700 flex items-center justify-center shrink-0">
                    <Zap className="w-4 h-4" />
                  </div>
                </div>

                <div className="flex flex-wrap items-baseline justify-between gap-2">
                  <CompactAmount
                    id="desk_quickwin_total"
                    value={ctapRisk.quickWin.os}
                    activeTooltipId={activeTooltipId}
                    onToggleTooltip={setActiveTooltipId}
                    align="left"
                    className="text-xl lg:text-2xl font-extrabold font-mono text-emerald-900 tabular-nums leading-tight"
                  />
                  <span className="inline-flex items-center px-2.5 py-0.5 rounded-full bg-emerald-100/90 border border-emerald-200/80 text-[11px] font-bold text-emerald-800 tabular-nums whitespace-nowrap">
                    {formatNumberID(ctapRisk.quickWin.client)} klien (
                    {formatSharePct(ctapRisk.quickWin.sharePct)})
                  </span>
                </div>

                <div className="grid grid-cols-3 gap-1.5 pt-2.5 border-t border-emerald-200/70">
                  {quickWinBreakdown.map((item) => (
                    <div
                      key={item.key}
                      className="rounded-xl bg-white/90 border border-emerald-100 hover:border-emerald-300 px-2 py-2 transition-colors min-w-0"
                    >
                      <div className="text-[10px] font-semibold text-slate-500 truncate">
                        {item.label}
                      </div>
                      <div className="text-xs font-extrabold text-slate-900 tabular-nums mt-0.5 truncate">
                        {formatNumberID(item.client)} klien
                      </div>
                      <div className="mt-0.5">
                        <CompactAmount
                          id={`desk_qw_${item.key}`}
                          value={item.os}
                          activeTooltipId={activeTooltipId}
                          onToggleTooltip={setActiveTooltipId}
                          align="left"
                          className="text-[11px] font-bold font-mono text-emerald-700 tabular-nums truncate"
                        />
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              {/* Tengah: Grafik Donat Interaktif */}
              <div className="rounded-2xl border border-slate-200/90 bg-slate-50/60 p-3.5 flex flex-col items-center justify-between gap-2">
                <div className="text-[11px] font-bold text-slate-500 tracking-wide">
                  Komposisi Fokus PAR
                </div>

                <InteractiveParDonut
                  size={156}
                  strokeWidth={17}
                  quickWinOs={ctapRisk.quickWin.os}
                  quickWinClient={ctapRisk.quickWin.client}
                  quickWinPct={ctapRisk.quickWin.sharePct}
                  risikoBeratOs={ctapRisk.risikoBerat.os}
                  risikoBeratClient={ctapRisk.risikoBerat.client}
                  risikoBeratPct={ctapRisk.risikoBerat.sharePct}
                  totalParOs={totalParOs}
                  totalParClient={totalParClient}
                  mounted={mounted}
                  highlightedSegment={hoveredSegment}
                  centerFocusSegment={hoveredSegment}
                  onHoverSegment={setHoveredSegment}
                  activeTooltipId={activeTooltipId}
                  onToggleTooltip={setActiveTooltipId}
                  tooltipPrefix="desk"
                />

                <div className="w-full flex items-center justify-center gap-3 pt-1 border-t border-slate-200/70 text-[11px] font-bold tabular-nums">
                  <button
                    type="button"
                    onMouseEnter={() => setHoveredSegment('quickWin')}
                    onMouseLeave={() => setHoveredSegment(null)}
                    className={`inline-flex items-center gap-1.5 cursor-pointer transition-opacity whitespace-nowrap ${
                      hoveredSegment === 'risikoBerat'
                        ? 'opacity-45'
                        : 'opacity-100'
                    }`}
                  >
                    <span className="w-2.5 h-2.5 rounded-full bg-emerald-500 shrink-0" />
                    <span className="text-slate-700">
                      {formatSharePct(ctapRisk.quickWin.sharePct)}
                    </span>
                  </button>
                  <span className="text-slate-300" aria-hidden="true">
                    ·
                  </span>
                  <button
                    type="button"
                    onMouseEnter={() => setHoveredSegment('risikoBerat')}
                    onMouseLeave={() => setHoveredSegment(null)}
                    className={`inline-flex items-center gap-1.5 cursor-pointer transition-opacity whitespace-nowrap ${
                      hoveredSegment === 'quickWin'
                        ? 'opacity-45'
                        : 'opacity-100'
                    }`}
                  >
                    <span className="w-2.5 h-2.5 rounded-full bg-rose-500 shrink-0" />
                    <span className="text-slate-700">
                      {formatSharePct(ctapRisk.risikoBerat.sharePct)}
                    </span>
                  </button>
                </div>
              </div>

              {/* Kanan: PAR BERAT (KUNJUNGAN KHUSUS) */}
              <div
                onMouseEnter={() => setHoveredSegment('risikoBerat')}
                onMouseLeave={() => setHoveredSegment(null)}
                className={`rounded-2xl border p-4 flex flex-col justify-between gap-3 transition-all duration-200 ${
                  hoveredSegment === 'risikoBerat'
                    ? 'border-rose-300 bg-rose-50/75 ring-2 ring-rose-400/35 shadow-sm'
                    : 'border-rose-200/80 bg-rose-50/45 hover:border-rose-300/90'
                }`}
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0">
                    <div className="text-[11px] font-extrabold text-rose-800 tracking-wide">
                      PAR BERAT (KUNJUNGAN KHUSUS)
                    </div>
                    <div className="text-[11px] text-rose-900/65 mt-0.5 truncate">
                      Butuh penanganan &amp; supervisi intensif
                    </div>
                  </div>
                  <div className="w-8 h-8 rounded-xl bg-rose-100 text-rose-700 flex items-center justify-center shrink-0">
                    <AlertOctagon className="w-4 h-4" />
                  </div>
                </div>

                <div className="flex flex-wrap items-baseline justify-between gap-2">
                  <CompactAmount
                    id="desk_berat_total"
                    value={ctapRisk.risikoBerat.os}
                    activeTooltipId={activeTooltipId}
                    onToggleTooltip={setActiveTooltipId}
                    align="left"
                    className="text-xl lg:text-2xl font-extrabold font-mono text-rose-900 tabular-nums leading-tight"
                  />
                  <span className="inline-flex items-center px-2.5 py-0.5 rounded-full bg-rose-100/90 border border-rose-200/80 text-[11px] font-bold text-rose-800 tabular-nums whitespace-nowrap">
                    {formatNumberID(ctapRisk.risikoBerat.client)} klien (
                    {formatSharePct(ctapRisk.risikoBerat.sharePct)})
                  </span>
                </div>

                <div className="grid grid-cols-2 gap-2 pt-2.5 border-t border-rose-200/70">
                  {risikoBeratBreakdown.map((item) => (
                    <div
                      key={item.key}
                      className="rounded-xl bg-white/90 border border-rose-100 hover:border-rose-300 px-2.5 py-2 transition-colors min-w-0"
                    >
                      <div className="text-[10px] font-semibold text-slate-500 truncate">
                        {item.label}
                      </div>
                      <div className="text-xs font-extrabold text-slate-900 tabular-nums mt-0.5 truncate">
                        {formatNumberID(item.client)} klien
                      </div>
                      <div className="mt-0.5">
                        <CompactAmount
                          id={`desk_rb_${item.key}`}
                          value={item.os}
                          activeTooltipId={activeTooltipId}
                          onToggleTooltip={setActiveTooltipId}
                          align="right"
                          className="text-[11px] font-bold font-mono text-rose-700 tabular-nums truncate"
                        />
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>

            {/* Panel Grafik Bawah 2 Kolom */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4 items-stretch">
              {/* Kiri: Hari Paling Rawan PAR (Grafik Batang Vertikal Senin–Jumat) */}
              <div className="rounded-2xl border border-slate-200 bg-white p-4 sm:p-5 flex flex-col justify-between gap-4">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2 min-w-0">
                    <CalendarClock className="w-4 h-4 text-amber-600 shrink-0" />
                    <h3 className="text-xs sm:text-sm font-extrabold text-slate-800 truncate">
                      Hari Paling Rawan PAR
                    </h3>
                  </div>
                  {ctapRisk.peakWeekday && (
                    <span className="px-2.5 py-0.5 rounded-full bg-amber-100/90 border border-amber-200 text-amber-800 text-[11px] font-extrabold whitespace-nowrap shrink-0">
                      Puncak: {ctapRisk.peakWeekday.label}
                    </span>
                  )}
                </div>

                {/* Vertical Bar Chart */}
                <div className="relative pt-8 pb-1">
                  {/* Subtle horizontal reference gridlines */}
                  <div
                    aria-hidden="true"
                    className="pointer-events-none absolute inset-x-0 top-8 bottom-11 flex flex-col justify-between"
                  >
                    <div className="border-t border-dashed border-slate-200/80" />
                    <div className="border-t border-dashed border-slate-200/70" />
                    <div className="border-t border-dashed border-slate-200/60" />
                    <div className="border-t border-slate-200" />
                  </div>

                  <div className="relative z-10 grid grid-cols-5 gap-2.5 sm:gap-3 items-end">
                    {ctapRisk.weekdays.map((day, idx) => {
                      const isPeak =
                        ctapRisk.peakWeekday?.key === day.key &&
                        (day.os > 0 || day.client > 0);
                      const isHovered = hoveredDesktopDayKey === day.key;
                      const heightPct =
                        day.os > 0
                          ? Math.max(12, Math.round((day.os / maxWeekdayOs) * 100))
                          : 0;

                      return (
                        <div
                          key={day.key}
                          onMouseEnter={() => setHoveredDesktopDayKey(day.key)}
                          onMouseLeave={() => setHoveredDesktopDayKey(null)}
                          className="flex flex-col items-center group/bar"
                        >
                          {/* Bar Plot Area */}
                          <div className="relative w-full h-36 flex items-end justify-center">
                            {/* Floating Tooltip on hover (exact Rupiah) */}
                            {isHovered && (
                              <div
                                role="tooltip"
                                className="pointer-events-none absolute -top-9 left-1/2 -translate-x-1/2 z-30 whitespace-nowrap rounded-lg bg-slate-900 px-2.5 py-1 text-[11px] font-bold text-white shadow-lg"
                              >
                                <span>{day.label}</span>
                                <span className="mx-1 text-slate-400">·</span>
                                <span className="font-mono tabular-nums">
                                  {formatRupiah(day.os)}
                                </span>
                                <span className="ml-1 text-slate-300 font-normal">
                                  ({formatNumberID(day.client)} klien)
                                </span>
                              </div>
                            )}

                            {/* Floating Peak Label or Non-Peak Compact Value */}
                            <div
                              className="w-full max-w-[54px] flex flex-col items-center justify-end h-full"
                              title={`${day.label}: ${formatRupiah(day.os)} (${formatNumberID(day.client)} klien)`}
                            >
                              {isPeak && !isHovered && (
                                <div className="mb-1.5 px-2 py-0.5 rounded-full bg-amber-50 border border-amber-300 text-amber-900 text-[10px] font-extrabold whitespace-nowrap shadow-2xs tabular-nums">
                                  Tertinggi · {formatCompactRupiah(day.os)}
                                </div>
                              )}
                              {!isPeak && day.os > 0 && !isHovered && (
                                <div className="mb-1 text-[10px] font-mono font-bold text-slate-500 whitespace-nowrap tabular-nums">
                                  {formatCompactRupiah(day.os)}
                                </div>
                              )}

                              <div
                                className={`w-full rounded-t-xl origin-bottom transition-transform duration-500 ease-out motion-reduce:transition-none cursor-pointer ${
                                  isPeak
                                    ? 'bg-gradient-to-t from-amber-500 via-amber-400 to-orange-400 shadow-sm shadow-amber-500/25 ring-1 ring-amber-400/40'
                                    : 'bg-gradient-to-t from-[#0f5c63] to-teal-500/85 hover:from-[#0a454b] hover:to-teal-500'
                                }`}
                                style={{
                                  height: `${heightPct}%`,
                                  transform: mounted ? 'scaleY(1)' : 'scaleY(0)',
                                  transitionDelay: `${idx * 65}ms`,
                                }}
                              />
                            </div>
                          </div>

                          {/* Day Label & Client Count */}
                          <div className="mt-2 text-center">
                            <div
                              className={`text-xs leading-tight ${
                                isPeak
                                  ? 'font-extrabold text-amber-800'
                                  : 'font-bold text-slate-700'
                              }`}
                            >
                              {day.label}
                            </div>
                            <div className="text-[11px] font-semibold text-slate-500 tabular-nums leading-tight mt-0.5">
                              {formatNumberID(day.client)} klien
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>

              {/* Kanan: Kategori & Produk Berisiko */}
              <div className="rounded-2xl border border-slate-200 bg-white p-4 sm:p-5 flex flex-col justify-between gap-3.5">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2 min-w-0">
                    <Layers className="w-4 h-4 text-indigo-600 shrink-0" />
                    <h3 className="text-xs sm:text-sm font-extrabold text-slate-800 truncate">
                      Kategori &amp; Produk Berisiko
                    </h3>
                  </div>
                </div>

                {/* 2 Spotlight Chips */}
                <div className="grid grid-cols-2 gap-2.5">
                  <div className="rounded-xl bg-indigo-50/75 border border-indigo-200/80 px-3 py-2.5 min-w-0">
                    <div className="text-[10px] font-bold uppercase tracking-wide text-indigo-700">
                      Kategori Tertinggi
                    </div>
                    <div className="text-sm font-extrabold text-indigo-950 mt-0.5 truncate">
                      {ctapRisk.peakCategory?.label || '-'}
                    </div>
                    <div className="flex items-center gap-1 text-[11px] font-semibold text-indigo-800 tabular-nums mt-0.5">
                      <span>
                        {ctapRisk.peakCategory
                          ? `${formatNumberID(ctapRisk.peakCategory.client)} klien`
                          : '0 klien'}
                      </span>
                      <span aria-hidden="true">·</span>
                      <CompactAmount
                        id="desk_peak_cat"
                        value={ctapRisk.peakCategory?.os || 0}
                        activeTooltipId={activeTooltipId}
                        onToggleTooltip={setActiveTooltipId}
                        align="left"
                        className="font-mono font-bold text-indigo-900"
                      />
                    </div>
                  </div>

                  <div className="rounded-xl bg-rose-50/75 border border-rose-200/80 px-3 py-2.5 min-w-0">
                    <div className="text-[10px] font-bold uppercase tracking-wide text-rose-700">
                      Produk Tertinggi
                    </div>
                    <div className="text-sm font-extrabold text-rose-950 mt-0.5 truncate">
                      {ctapRisk.peakProduct?.label || '-'}
                    </div>
                    <div className="flex items-center gap-1 text-[11px] font-semibold text-rose-800 tabular-nums mt-0.5">
                      <span>
                        {ctapRisk.peakProduct
                          ? `${formatNumberID(ctapRisk.peakProduct.client)} klien`
                          : '0 klien'}
                      </span>
                      <span aria-hidden="true">·</span>
                      <CompactAmount
                        id="desk_peak_prod"
                        value={ctapRisk.peakProduct?.os || 0}
                        activeTooltipId={activeTooltipId}
                        onToggleTooltip={setActiveTooltipId}
                        align="right"
                        className="font-mono font-bold text-rose-900"
                      />
                    </div>
                  </div>
                </div>

                {/* Horizontal Pill-Bar Product Ranking */}
                <div className="space-y-2">
                  {sortedProducts.map((prod, idx) => {
                    const isPeak =
                      ctapRisk.peakProduct?.key === prod.key &&
                      (prod.os > 0 || prod.client > 0);
                    const widthPct =
                      prod.os > 0
                        ? Math.max(4, Math.round((prod.os / maxProductOs) * 100))
                        : 0;
                    return (
                      <div key={prod.key} className="space-y-1">
                        <div className="flex items-center justify-between gap-2 text-xs">
                          <span
                            className={`font-bold truncate ${
                              isPeak ? 'text-rose-700' : 'text-slate-700'
                            }`}
                          >
                            {prod.label}
                          </span>
                          <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-600 tabular-nums shrink-0">
                            <span>{formatNumberID(prod.client)} klien</span>
                            <span className="text-slate-300" aria-hidden="true">
                              ·
                            </span>
                            <CompactAmount
                              id={`desk_prod_${prod.key}`}
                              value={prod.os}
                              activeTooltipId={activeTooltipId}
                              onToggleTooltip={setActiveTooltipId}
                              align="right"
                              className={`font-mono font-bold ${
                                isPeak ? 'text-rose-700' : 'text-slate-800'
                              }`}
                            />
                          </span>
                        </div>
                        <div className="h-2.5 rounded-full bg-slate-100 overflow-hidden">
                          <div
                            className={`h-full rounded-full origin-left transition-transform duration-500 ease-out motion-reduce:transition-none ${
                              isPeak
                                ? 'bg-gradient-to-r from-rose-500 to-rose-400'
                                : 'bg-gradient-to-r from-[#0f5c63]/80 to-teal-500/75'
                            }`}
                            style={{
                              width: `${widthPct}%`,
                              transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                              transitionDelay: `${idx * 45}ms`,
                            }}
                          />
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          </div>

          {/* ==============================================================
              TAMPILAN MOBILE / HP (< md) — Interaktif & Ringkas
          ============================================================== */}
          <div className="md:hidden space-y-3.5">
            {/* Kartu 1: Fokus & Estimasi PAR (Interaktif) */}
            <div className="rounded-2xl border border-slate-200/90 bg-slate-50/50 p-3.5 space-y-3.5">
              <div className="flex items-center justify-between">
                <span className="text-xs font-extrabold text-slate-800">
                  Fokus &amp; Estimasi PAR
                </span>
                <span className="text-[10px] font-semibold text-slate-400">
                  Ketuk nominal untuk detail penuh
                </span>
              </div>

              {/* Bagian Atas: Donat + 2 Kotak Ringkasan Tappable */}
              <div className="grid grid-cols-[124px_minmax(0,1fr)] gap-3 items-center">
                <InteractiveParDonut
                  size={124}
                  strokeWidth={14}
                  quickWinOs={ctapRisk.quickWin.os}
                  quickWinClient={ctapRisk.quickWin.client}
                  quickWinPct={ctapRisk.quickWin.sharePct}
                  risikoBeratOs={ctapRisk.risikoBerat.os}
                  risikoBeratClient={ctapRisk.risikoBerat.client}
                  risikoBeratPct={ctapRisk.risikoBerat.sharePct}
                  totalParOs={totalParOs}
                  totalParClient={totalParClient}
                  mounted={mounted}
                  highlightedSegment={mobileFocusTab}
                  centerFocusSegment={null}
                  onSelectSegment={(seg) => setMobileFocusTab(seg)}
                  activeTooltipId={activeTooltipId}
                  onToggleTooltip={setActiveTooltipId}
                  tooltipPrefix="mob"
                  compactCenter
                />

                <div className="space-y-2 min-w-0">
                  {/* Kotak Ringkasan Gas Tagih */}
                  <button
                    type="button"
                    onClick={() => setMobileFocusTab('quickWin')}
                    aria-pressed={mobileFocusTab === 'quickWin'}
                    title={`Gas Tagih: ${formatRupiah(ctapRisk.quickWin.os)}`}
                    className={`w-full text-left rounded-xl border px-3 py-2 transition-all duration-150 cursor-pointer ${
                      mobileFocusTab === 'quickWin'
                        ? 'bg-emerald-50 border-emerald-300 ring-1 ring-emerald-400/50 shadow-2xs'
                        : 'bg-white border-slate-200 hover:border-emerald-200'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-1">
                      <span className="inline-flex items-center gap-1 text-[11px] font-extrabold text-emerald-800 truncate">
                        <Zap className="w-3 h-3 shrink-0" />
                        <span>Gas Tagih</span>
                      </span>
                      <span className="text-[10px] font-bold text-emerald-700 tabular-nums shrink-0">
                        {formatSharePct(ctapRisk.quickWin.sharePct)}
                      </span>
                    </div>
                    <div className="flex items-baseline justify-between gap-1.5 mt-0.5">
                      <span className="text-sm font-extrabold font-mono text-slate-900 tabular-nums truncate">
                        {formatCompactRupiah(ctapRisk.quickWin.os)}
                      </span>
                      <span className="text-[10px] font-semibold text-slate-500 tabular-nums whitespace-nowrap">
                        {formatNumberID(ctapRisk.quickWin.client)} klien
                      </span>
                    </div>
                  </button>

                  {/* Kotak Ringkasan PAR Berat */}
                  <button
                    type="button"
                    onClick={() => setMobileFocusTab('risikoBerat')}
                    aria-pressed={mobileFocusTab === 'risikoBerat'}
                    title={`PAR Berat: ${formatRupiah(ctapRisk.risikoBerat.os)}`}
                    className={`w-full text-left rounded-xl border px-3 py-2 transition-all duration-150 cursor-pointer ${
                      mobileFocusTab === 'risikoBerat'
                        ? 'bg-rose-50 border-rose-300 ring-1 ring-rose-400/50 shadow-2xs'
                        : 'bg-white border-slate-200 hover:border-rose-200'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-1">
                      <span className="inline-flex items-center gap-1 text-[11px] font-extrabold text-rose-800 truncate">
                        <AlertOctagon className="w-3 h-3 shrink-0" />
                        <span>PAR Berat</span>
                      </span>
                      <span className="text-[10px] font-bold text-rose-700 tabular-nums shrink-0">
                        {formatSharePct(ctapRisk.risikoBerat.sharePct)}
                      </span>
                    </div>
                    <div className="flex items-baseline justify-between gap-1.5 mt-0.5">
                      <span className="text-sm font-extrabold font-mono text-slate-900 tabular-nums truncate">
                        {formatCompactRupiah(ctapRisk.risikoBerat.os)}
                      </span>
                      <span className="text-[10px] font-semibold text-slate-500 tabular-nums whitespace-nowrap">
                        {formatNumberID(ctapRisk.risikoBerat.client)} klien
                      </span>
                    </div>
                  </button>
                </div>
              </div>

              {/* Bagian Tengah: Segmented Toggle Pill */}
              <div
                role="tablist"
                aria-label="Pilih rincian Fokus PAR"
                className="grid grid-cols-2 gap-1 p-1 rounded-xl bg-slate-200/70 border border-slate-200"
              >
                <button
                  type="button"
                  role="tab"
                  aria-selected={mobileFocusTab === 'quickWin'}
                  onClick={() => setMobileFocusTab('quickWin')}
                  className={`py-2 px-2.5 rounded-lg text-xs font-bold transition-all duration-150 cursor-pointer whitespace-nowrap truncate ${
                    mobileFocusTab === 'quickWin'
                      ? 'bg-emerald-50 text-emerald-800 border border-emerald-200 shadow-2xs font-extrabold'
                      : 'text-slate-600 hover:text-slate-800 border border-transparent'
                  }`}
                >
                  Gas Tagih ({formatNumberID(ctapRisk.quickWin.client)})
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={mobileFocusTab === 'risikoBerat'}
                  onClick={() => setMobileFocusTab('risikoBerat')}
                  className={`py-2 px-2.5 rounded-lg text-xs font-bold transition-all duration-150 cursor-pointer whitespace-nowrap truncate ${
                    mobileFocusTab === 'risikoBerat'
                      ? 'bg-rose-50 text-rose-800 border border-rose-200 shadow-2xs font-extrabold'
                      : 'text-slate-600 hover:text-slate-800 border border-transparent'
                  }`}
                >
                  PAR Berat ({formatNumberID(ctapRisk.risikoBerat.client)})
                </button>
              </div>

              {/* Bagian Bawah: Rincian Horizontal Progress Bar Tab Aktif */}
              <div
                key={mobileFocusTab}
                className="animate-view rounded-xl bg-white border border-slate-200/80 p-3 space-y-2.5"
              >
                {activeMobileBreakdown.map((item, idx) => {
                  const pct =
                    item.os > 0
                      ? Math.max(4, Math.round((item.os / activeMobileDenom) * 100))
                      : 0;
                  const isQuick = mobileFocusTab === 'quickWin';
                  return (
                    <div key={item.key} className="space-y-1">
                      <div className="flex items-center justify-between gap-2 text-xs">
                        <span className="font-bold text-slate-700 truncate">
                          {item.label}
                        </span>
                        <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-500 tabular-nums shrink-0">
                          <span>{formatNumberID(item.client)} klien</span>
                          <span className="text-slate-300" aria-hidden="true">
                            ·
                          </span>
                          <CompactAmount
                            id={`mob_focus_${item.key}`}
                            value={item.os}
                            activeTooltipId={activeTooltipId}
                            onToggleTooltip={setActiveTooltipId}
                            align="right"
                            className={`font-mono font-bold ${
                              isQuick ? 'text-emerald-700' : 'text-rose-700'
                            }`}
                          />
                        </span>
                      </div>
                      <div className="h-2 rounded-full bg-slate-100 overflow-hidden">
                        <div
                          className={`h-full rounded-full origin-left transition-transform duration-500 ease-out motion-reduce:transition-none ${
                            isQuick
                              ? 'bg-gradient-to-r from-emerald-500 to-teal-400'
                              : 'bg-gradient-to-r from-rose-500 to-rose-400'
                          }`}
                          style={{
                            width: `${pct}%`,
                            transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                            transitionDelay: `${idx * 55}ms`,
                          }}
                        />
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Kartu 2: Kartu Analitik 2 Tab (Hari Rawan | Kategori & Produk) */}
            <div className="rounded-2xl border border-slate-200/90 bg-white p-3.5 space-y-3.5">
              <div
                role="tablist"
                aria-label="Analitik PAR"
                className="grid grid-cols-2 gap-1 p-1 rounded-xl bg-slate-100 border border-slate-200/80"
              >
                <button
                  type="button"
                  role="tab"
                  aria-selected={mobileAnalyticsTab === 'hari'}
                  onClick={() => setMobileAnalyticsTab('hari')}
                  className={`inline-flex items-center justify-center gap-1.5 py-2 px-2.5 rounded-lg text-xs font-bold transition-all duration-150 cursor-pointer whitespace-nowrap ${
                    mobileAnalyticsTab === 'hari'
                      ? 'bg-white text-slate-900 shadow-2xs border border-slate-200/80 font-extrabold'
                      : 'text-slate-500 hover:text-slate-800 border border-transparent'
                  }`}
                >
                  <CalendarClock className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                  <span>Hari Rawan</span>
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={mobileAnalyticsTab === 'produk'}
                  onClick={() => setMobileAnalyticsTab('produk')}
                  className={`inline-flex items-center justify-center gap-1.5 py-2 px-2.5 rounded-lg text-xs font-bold transition-all duration-150 cursor-pointer whitespace-nowrap ${
                    mobileAnalyticsTab === 'produk'
                      ? 'bg-white text-slate-900 shadow-2xs border border-slate-200/80 font-extrabold'
                      : 'text-slate-500 hover:text-slate-800 border border-transparent'
                  }`}
                >
                  <Layers className="w-3.5 h-3.5 text-indigo-600 shrink-0" />
                  <span>Kategori &amp; Produk</span>
                </button>
              </div>

              {mobileAnalyticsTab === 'hari' ? (
                <div key="mob_tab_hari" className="animate-view space-y-3">
                  {/* Balon Tooltip Melayang untuk Batang Terpilih */}
                  {activeMobileDay && (
                    <div className="flex flex-col items-center">
                      <div className="inline-flex flex-wrap items-center justify-center gap-x-1.5 gap-y-0.5 px-3 py-1.5 rounded-xl bg-slate-900 text-white text-xs font-bold shadow-sm tabular-nums">
                        <span
                          className={
                            ctapRisk.peakWeekday?.key === activeMobileDay.key
                              ? 'text-amber-300 font-extrabold'
                              : 'text-teal-300 font-extrabold'
                          }
                        >
                          {activeMobileDay.label}
                        </span>
                        <span className="text-slate-500" aria-hidden="true">
                          ·
                        </span>
                        <span className="font-mono">
                          {formatCompactRupiah(activeMobileDay.os)}
                        </span>
                        <span className="text-slate-300 font-semibold">
                          ({formatNumberID(activeMobileDay.client)} klien)
                        </span>
                      </div>
                      <div className="text-[10px] font-mono font-semibold text-slate-500 mt-1 tabular-nums">
                        Nominal penuh: {formatRupiah(activeMobileDay.os)}
                      </div>
                    </div>
                  )}

                  {/* Grafik Batang Vertikal Mobile (Sen, Sel, Rab, Kam, Jum) */}
                  <div className="relative pt-2">
                    <div
                      aria-hidden="true"
                      className="pointer-events-none absolute inset-x-0 top-2 bottom-10 flex flex-col justify-between"
                    >
                      <div className="border-t border-dashed border-slate-200/80" />
                      <div className="border-t border-dashed border-slate-200/60" />
                      <div className="border-t border-slate-200" />
                    </div>

                    <div className="relative z-10 grid grid-cols-5 gap-2 items-end">
                      {ctapRisk.weekdays.map((day, idx) => {
                        const isPeak =
                          ctapRisk.peakWeekday?.key === day.key &&
                          (day.os > 0 || day.client > 0);
                        const isSelected = activeMobileDay?.key === day.key;
                        const heightPct =
                          day.os > 0
                            ? Math.max(
                                14,
                                Math.round((day.os / maxWeekdayOs) * 100)
                              )
                            : 0;

                        return (
                          <button
                            key={day.key}
                            type="button"
                            onClick={() => setSelectedDayKey(day.key)}
                            aria-pressed={isSelected}
                            className="flex flex-col items-center cursor-pointer focus-visible:outline-none group"
                          >
                            <div className="w-full h-28 flex items-end justify-center">
                              <div
                                className={`w-full max-w-[38px] rounded-t-xl origin-bottom transition-all duration-500 ease-out motion-reduce:transition-none ${
                                  isPeak
                                    ? 'bg-gradient-to-t from-amber-500 to-orange-400'
                                    : 'bg-gradient-to-t from-[#0f5c63] to-teal-500/85'
                                } ${
                                  isSelected
                                    ? 'ring-2 ring-offset-2 ring-slate-900/70 opacity-100'
                                    : 'opacity-75'
                                }`}
                                style={{
                                  height: `${heightPct}%`,
                                  transform: mounted
                                    ? 'scaleY(1)'
                                    : 'scaleY(0)',
                                  transitionDelay: `${idx * 55}ms`,
                                }}
                              />
                            </div>
                            <span
                              className={`mt-1.5 text-xs leading-tight ${
                                isSelected
                                  ? 'font-extrabold text-slate-900'
                                  : isPeak
                                  ? 'font-bold text-amber-800'
                                  : 'font-semibold text-slate-600'
                              }`}
                            >
                              {getShortWeekdayLabel(day.label)}
                            </span>
                            <span className="text-[10px] font-semibold text-slate-400 tabular-nums leading-tight">
                              {formatNumberID(day.client)}
                            </span>
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  <p className="text-[11px] font-medium text-slate-400 text-center">
                    Ketuk batang untuk detail harian
                  </p>
                </div>
              ) : (
                <div key="mob_tab_produk" className="animate-view space-y-3">
                  {/* 2 Spotlight Chips */}
                  <div className="grid grid-cols-2 gap-2">
                    <div className="rounded-xl bg-indigo-50/75 border border-indigo-200/80 p-2.5 min-w-0">
                      <div className="text-[10px] font-bold uppercase tracking-wide text-indigo-700">
                        Kategori Tertinggi
                      </div>
                      <div className="text-xs font-extrabold text-indigo-950 mt-0.5 truncate">
                        {ctapRisk.peakCategory?.label || '-'}
                      </div>
                      <div className="flex flex-wrap items-center gap-x-1 text-[10px] font-semibold text-indigo-800 tabular-nums mt-0.5">
                        <span>
                          {ctapRisk.peakCategory
                            ? `${formatNumberID(ctapRisk.peakCategory.client)} klien`
                            : '0 klien'}
                        </span>
                        <span aria-hidden="true">·</span>
                        <CompactAmount
                          id="mob_peak_cat"
                          value={ctapRisk.peakCategory?.os || 0}
                          activeTooltipId={activeTooltipId}
                          onToggleTooltip={setActiveTooltipId}
                          align="left"
                          className="font-mono font-bold text-indigo-900"
                        />
                      </div>
                    </div>

                    <div className="rounded-xl bg-rose-50/75 border border-rose-200/80 p-2.5 min-w-0">
                      <div className="text-[10px] font-bold uppercase tracking-wide text-rose-700">
                        Produk Tertinggi
                      </div>
                      <div className="text-xs font-extrabold text-rose-950 mt-0.5 truncate">
                        {ctapRisk.peakProduct?.label || '-'}
                      </div>
                      <div className="flex flex-wrap items-center gap-x-1 text-[10px] font-semibold text-rose-800 tabular-nums mt-0.5">
                        <span>
                          {ctapRisk.peakProduct
                            ? `${formatNumberID(ctapRisk.peakProduct.client)} klien`
                            : '0 klien'}
                        </span>
                        <span aria-hidden="true">·</span>
                        <CompactAmount
                          id="mob_peak_prod"
                          value={ctapRisk.peakProduct?.os || 0}
                          activeTooltipId={activeTooltipId}
                          onToggleTooltip={setActiveTooltipId}
                          align="right"
                          className="font-mono font-bold text-rose-900"
                        />
                      </div>
                    </div>
                  </div>

                  {/* Daftar Batang Horizontal Produk */}
                  <div className="space-y-2">
                    {sortedProducts.map((prod, idx) => {
                      const isPeak =
                        ctapRisk.peakProduct?.key === prod.key &&
                        (prod.os > 0 || prod.client > 0);
                      const widthPct =
                        prod.os > 0
                          ? Math.max(
                              4,
                              Math.round((prod.os / maxProductOs) * 100)
                            )
                          : 0;
                      return (
                        <div key={prod.key} className="space-y-1">
                          <div className="flex items-center justify-between gap-2 text-xs">
                            <span
                              className={`font-bold truncate ${
                                isPeak ? 'text-rose-700' : 'text-slate-700'
                              }`}
                            >
                              {prod.label}
                            </span>
                            <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-600 tabular-nums shrink-0">
                              <span>{formatNumberID(prod.client)} klien</span>
                              <span
                                className="text-slate-300"
                                aria-hidden="true"
                              >
                                ·
                              </span>
                              <CompactAmount
                                id={`mob_prod_${prod.key}`}
                                value={prod.os}
                                activeTooltipId={activeTooltipId}
                                onToggleTooltip={setActiveTooltipId}
                                align="right"
                                className={`font-mono font-bold ${
                                  isPeak ? 'text-rose-700' : 'text-slate-800'
                                }`}
                              />
                            </span>
                          </div>
                          <div className="h-2 rounded-full bg-slate-100 overflow-hidden">
                            <div
                              className={`h-full rounded-full origin-left transition-transform duration-500 ease-out motion-reduce:transition-none ${
                                isPeak
                                  ? 'bg-gradient-to-r from-rose-500 to-rose-400'
                                  : 'bg-gradient-to-r from-[#0f5c63]/80 to-teal-500/75'
                              }`}
                              style={{
                                width: `${widthPct}%`,
                                transform: mounted ? 'scaleX(1)' : 'scaleX(0)',
                                transitionDelay: `${idx * 45}ms`,
                              }}
                            />
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>
          </div>
        </>
      )}
    </div>
  );
}

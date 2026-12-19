import { useCallback, useMemo } from 'react';
import { CalendarDays } from 'lucide-react';
import {
  Bar,
  CartesianGrid,
  ComposedChart,
  Line,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import type {
  WeeklyParTrafficBucket,
  WeeklyParTrafficResult,
} from '../utils/parTrafficAnalytics';
import { formatNumberID, formatRupiah } from '../utils/formatters';

interface WeeklyParTrafficChartProps {
  traffic: WeeklyParTrafficResult;
  title?: string;
  subtitle?: string;
  compact?: boolean;
  selectedWeekKey?: string;
  onSelectWeekKey?: (weekKey: string) => void;
}

interface WeeklyTrafficPlotDatum extends WeeklyParTrafficBucket {
  naikMagnitude: number;
  osBerkurangMagnitude: number;
  turunMagnitude: number;
}

function formatCompactRupiah(val: number): string {
  const abs = Math.abs(val);
  if (abs >= 1_000_000_000) {
    return `${(abs / 1_000_000_000).toFixed(1).replace('.', ',')} M`;
  }
  if (abs >= 1_000_000) {
    return `${(abs / 1_000_000).toFixed(1).replace('.', ',')} Jt`;
  }
  if (abs >= 1_000) {
    return `${(abs / 1_000).toFixed(0)} Rb`;
  }
  return formatNumberID(abs);
}

function WeeklyTrafficTooltip({
  active,
  payload,
}: {
  active?: boolean;
  payload?: ReadonlyArray<{ payload?: WeeklyTrafficPlotDatum }>;
}) {
  if (!active || !payload || payload.length === 0) return null;
  const datum = payload[0]?.payload;
  if (!datum) return null;

  return (
    <div className="rounded-xl bg-white border border-slate-200 shadow-lg p-3 text-xs space-y-2.5 min-w-[265px]">
      <div className="border-b border-slate-100 pb-1.5 flex items-start justify-between gap-3">
        <div>
          <div className="font-extrabold text-[#0f5c63]">{datum.label}</div>
          <div className="text-[11px] text-slate-500">
            {datum.fullDateRangeLabel || datum.dateRangeLabel}
          </div>
        </div>
        <div className="text-right shrink-0">
          <div className="text-[10px] font-bold uppercase tracking-wide text-teal-700">
            Jumlah Kasus
          </div>
          <div className="font-mono tabular-nums font-extrabold text-sm text-slate-900">
            {formatNumberID(datum.totalCases)} kasus
          </div>
        </div>
      </div>

      {/* Rincian Jumlah Kasus & Besaran Nominal (Rp) */}
      <div className="space-y-1.5">
        <div className="flex items-center justify-between gap-3">
          <span className="inline-flex items-center gap-1.5 text-slate-700 font-semibold">
            <span className="w-2.5 h-2.5 rounded-full bg-rose-600 shrink-0" />
            Naik PAR
          </span>
          <span className="font-mono tabular-nums font-extrabold text-rose-600 text-right">
            {formatNumberID(datum.naikCases)} kss ·{' '}
            {formatRupiah(datum.naikMagnitude)}
          </span>
        </div>

        <div className="flex items-center justify-between gap-3">
          <span className="inline-flex items-center gap-1.5 text-slate-700 font-semibold">
            <span className="w-2.5 h-2.5 rounded-full bg-sky-600 shrink-0" />
            OS Berkurang
          </span>
          <span className="font-mono tabular-nums font-extrabold text-sky-700 text-right">
            {formatNumberID(datum.osBerkurangCases)} kss ·{' '}
            {formatRupiah(datum.osBerkurangMagnitude)}
          </span>
        </div>

        <div className="flex items-center justify-between gap-3">
          <span className="inline-flex items-center gap-1.5 text-slate-700 font-semibold">
            <span className="w-2.5 h-2.5 rounded-full bg-emerald-600 shrink-0" />
            Turun PAR
          </span>
          <span className="font-mono tabular-nums font-extrabold text-emerald-700 text-right">
            {formatNumberID(datum.turunCases)} kss ·{' '}
            {formatRupiah(datum.turunMagnitude)}
          </span>
        </div>
      </div>

      {/* Ringkasan Pemisahan Total Penurunan & Perubahan Bersih (Net) */}
      <div className="border-t border-slate-100 pt-1.5 space-y-1 text-[11px]">
        <div className="flex items-center justify-between gap-3">
          <span className="text-slate-500 font-semibold">
            Total Penurunan (Turun + OS Berk.)
          </span>
          <span className="font-mono tabular-nums font-bold text-emerald-700 text-right">
            {formatRupiah(
              datum.totalPenurunanOs === 0 ? 0 : -Math.abs(datum.totalPenurunanOs)
            )}
          </span>
        </div>
        <div className="flex items-center justify-between gap-3">
          <span className="text-slate-600 font-bold">
            Perubahan Bersih (Net)
          </span>
          <span
            className={`font-mono tabular-nums font-extrabold text-right ${
              datum.netOs > 0
                ? 'text-rose-600'
                : datum.netOs < 0
                ? 'text-emerald-700'
                : 'text-slate-700'
            }`}
          >
            {datum.netOs > 0 ? '+' : ''}
            {formatRupiah(datum.netOs)}
          </span>
        </div>
      </div>
    </div>
  );
}

const WEEKLY_CHART_MARGIN = { top: 14, right: 6, left: -12, bottom: 8 };
const WEEKLY_X_AXIS_LINE = { stroke: '#cbd5e1' };
const WEEKLY_CASES_Y_TICK = { fontSize: 11, fill: '#0f766e', fontWeight: 600 };
const WEEKLY_OS_Y_TICK = { fontSize: 11, fill: '#475569', fontWeight: 600 };
const WEEKLY_TOOLTIP_CURSOR = { fill: '#f1f5f9', fillOpacity: 0.7 };
const WEEKLY_TOOLTIP_CONTENT = <WeeklyTrafficTooltip />;
const WEEKLY_BAR_RADIUS: [number, number, number, number] = [6, 6, 0, 0];
const WEEKLY_DOT_NAIK = { r: 4, stroke: '#e11d48', strokeWidth: 2, fill: '#ffffff' };
const WEEKLY_ACTIVE_DOT_NAIK = { r: 6, stroke: '#ffffff', strokeWidth: 2, fill: '#e11d48' };
const WEEKLY_DOT_OS = { r: 4, stroke: '#0284c7', strokeWidth: 2, fill: '#ffffff' };
const WEEKLY_ACTIVE_DOT_OS = { r: 6, stroke: '#ffffff', strokeWidth: 2, fill: '#0284c7' };
const WEEKLY_DOT_TURUN = { r: 4, stroke: '#059669', strokeWidth: 2, fill: '#ffffff' };
const WEEKLY_ACTIVE_DOT_TURUN = { r: 6, stroke: '#ffffff', strokeWidth: 2, fill: '#059669' };

function formatCasesTick(v: number | string): string {
  return formatNumberID(Number(v));
}

function formatNominalTick(v: number | string): string {
  return formatCompactRupiah(Number(v));
}

export function WeeklyParTrafficChart({
  traffic,
  title = 'Grafik Traffic PAR Mingguan',
  compact = false,
  selectedWeekKey,
  onSelectWeekKey,
}: WeeklyParTrafficChartProps) {

  // Plot ketiga garis tren berdasarkan besaran nominal (Math.abs(nominal)) agar semakin besar
  // nominalnya titik/garis selalu naik ke atas dan semakin kecil nominalnya turun ke bawah.
  const { chartData, casesDomain, nominalDomain } = useMemo(() => {
    const mapped: WeeklyTrafficPlotDatum[] = traffic.weeks.map((wk) => {
      const naikMag = Math.abs(
        Number.isFinite(wk.naikOs) && wk.naikOs !== 0
          ? wk.naikOs
          : wk.naikOsSigned || 0
      );
      const osBerkurangMag = Math.abs(
        Number.isFinite(wk.osBerkurangOs) && wk.osBerkurangOs !== 0
          ? wk.osBerkurangOs
          : wk.osBerkurangOsSigned || 0
      );
      const turunMag = Math.abs(
        Number.isFinite(wk.turunOs) && wk.turunOs !== 0
          ? wk.turunOs
          : wk.turunOsSigned || 0
      );
      return {
        ...wk,
        naikMagnitude: naikMag,
        osBerkurangMagnitude: osBerkurangMag,
        turunMagnitude: turunMag,
      };
    });

    const peakCases = mapped.reduce(
      (max, item) => Math.max(max, Math.abs(item.totalCases || 0)),
      0
    );
    const peakNominal = mapped.reduce(
      (max, item) =>
        Math.max(
          max,
          item.naikMagnitude,
          item.osBerkurangMagnitude,
          item.turunMagnitude
        ),
      0
    );

    const maxCases = Math.max(2, Math.ceil(peakCases * 1.18));
    const maxNominal =
      peakNominal > 0 ? Math.ceil(peakNominal * 1.18) : 1_000_000;

    return {
      chartData: mapped,
      casesDomain: [0, maxCases] as [number, number],
      nominalDomain: [0, maxNominal] as [number, number],
    };
  }, [traffic.weeks]);

  const renderXAxisTick = useCallback(
    (props: {
      x?: number | string;
      y?: number | string;
      payload?: { value?: string };
    }) => {
      const x = Number(props.x || 0);
      const y = Number(props.y || 0);
      const val = String(props.payload?.value || '');
      const wk = chartData.find((w) => w.shortLabel === val);
      const isSelected = selectedWeekKey === val;
      return (
        <g transform={`translate(${x},${y})`}>
          <text
            x={0}
            y={0}
            dy={12}
            textAnchor="middle"
            fill={isSelected ? '#0f5c63' : '#1e293b'}
            fontSize={11}
            fontWeight={isSelected ? 800 : 700}
          >
            {val}
          </text>
          {wk && (
            <text
              x={0}
              y={0}
              dy={26}
              textAnchor="middle"
              fill="#64748b"
              fontSize={10}
            >
              {wk.dateRangeLabel}
            </text>
          )}
        </g>
      );
    },
    [chartData, selectedWeekKey]
  );

  return (
    <div
      className={`bg-white rounded-2xl border border-slate-200/80 ${
        compact ? 'p-4 sm:p-5' : 'p-5 sm:p-6'
      } shadow-xs space-y-4`}
    >
      {/* Header Bersih */}
      <div className="flex items-start gap-3">
        <div className="w-9 h-9 rounded-xl bg-teal-50 text-[#0f5c63] flex items-center justify-center shrink-0">
          <CalendarDays className="w-4 h-4 sm:w-5 sm:h-5" />
        </div>
        <div>
          <h2 className="text-sm sm:text-base font-extrabold text-slate-900 font-display">
            {title}
          </h2>
        </div>
      </div>

      {!traffic.hasDatedRows ? (
        <div className="rounded-xl bg-slate-50 border border-slate-200 p-5 text-center text-xs sm:text-sm text-slate-500">
          Data belum tersedia
        </div>
      ) : (
        <div className="space-y-3">
          {/* Legenda Jelas: Balok Jumlah Kasus & Tiga Garis Tren Besaran Nominal */}
          <div className="flex flex-wrap items-center justify-between gap-x-5 gap-y-2 rounded-xl bg-slate-50/90 border border-slate-200/70 px-3 py-2 text-[11px]">
            <div className="flex flex-wrap items-center gap-x-3 gap-y-1.5">
              <span className="font-bold text-slate-400 uppercase tracking-wider text-[10px]">
                Balok:
              </span>
              <span className="inline-flex items-center gap-1.5 font-bold text-slate-700">
                <span className="w-3 h-3 rounded-xs bg-teal-600/25 border border-teal-700/70 shrink-0" />
                Jumlah Kasus
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-x-3.5 gap-y-1.5">
              <span className="font-bold text-slate-400 uppercase tracking-wider text-[10px]">
                Garis Nominal (Rp):
              </span>
              <span className="inline-flex items-center gap-1.5 font-bold text-rose-700">
                <span className="inline-flex items-center">
                  <span className="w-3.5 h-0.5 bg-rose-600" />
                  <span className="w-2 h-2 -ml-2.5 rounded-full bg-white border-2 border-rose-600" />
                </span>
                Naik PAR
              </span>
              <span className="inline-flex items-center gap-1.5 font-bold text-sky-700">
                <span className="inline-flex items-center">
                  <span className="w-3.5 h-0.5 bg-sky-600" />
                  <span className="w-2 h-2 -ml-2.5 rounded-full bg-white border-2 border-sky-600" />
                </span>
                OS Berkurang
              </span>
              <span className="inline-flex items-center gap-1.5 font-bold text-emerald-700">
                <span className="inline-flex items-center">
                  <span className="w-3.5 h-0.5 bg-emerald-600" />
                  <span className="w-2 h-2 -ml-2.5 rounded-full bg-white border-2 border-emerald-600" />
                </span>
                Turun PAR
              </span>
            </div>
          </div>

          {/* Grafik Kombinasi: Balok Jumlah Kasus (Kiri) + 3 Garis Tren Besaran Nominal (Kanan) */}
          <div className={`w-full ${compact ? 'h-60 sm:h-72' : 'h-64 sm:h-80'}`}>
            <ResponsiveContainer width="100%" height="100%">
              <ComposedChart
                data={chartData}
                margin={WEEKLY_CHART_MARGIN}
                onClick={(state) => {
                  if (!onSelectWeekKey) return;
                  const clickedLabel = state?.activeLabel;
                  if (typeof clickedLabel === 'string') {
                    const matched = chartData.find(
                      (w) =>
                        w.shortLabel === clickedLabel ||
                        w.fullLabel === clickedLabel
                    );
                    if (matched) {
                      onSelectWeekKey(
                        selectedWeekKey === matched.weekKey
                          ? 'ALL'
                          : matched.weekKey
                      );
                    }
                  }
                }}
              >
                <CartesianGrid
                  strokeDasharray="3 3"
                  stroke="#e2e8f0"
                  vertical={false}
                />
                <XAxis
                  dataKey="shortLabel"
                  tick={renderXAxisTick}
                  height={42}
                  axisLine={WEEKLY_X_AXIS_LINE}
                  tickLine={false}
                />
                <YAxis
                  yAxisId="cases"
                  orientation="left"
                  allowDecimals={false}
                  domain={casesDomain}
                  tickFormatter={formatCasesTick}
                  tick={WEEKLY_CASES_Y_TICK}
                  axisLine={false}
                  tickLine={false}
                  width={42}
                />
                <YAxis
                  yAxisId="os"
                  orientation="right"
                  domain={nominalDomain}
                  tickFormatter={formatNominalTick}
                  tick={WEEKLY_OS_Y_TICK}
                  axisLine={false}
                  tickLine={false}
                  width={56}
                />
                <Tooltip
                  content={WEEKLY_TOOLTIP_CONTENT}
                  cursor={WEEKLY_TOOLTIP_CURSOR}
                />

                {/* Balok Khusus Jumlah Kasus (Sumbu Y Kiri) */}
                <Bar
                  id="weekly-bar-cases"
                  yAxisId="cases"
                  dataKey="totalCases"
                  name="Jumlah Kasus"
                  fill="#0d9488"
                  fillOpacity={0.22}
                  stroke="#0f766e"
                  strokeOpacity={0.65}
                  strokeWidth={1.2}
                  radius={WEEKLY_BAR_RADIUS}
                  maxBarSize={38}
                />

                {/* Garis Tren 1: Besaran Nominal Naik PAR (Merah, Sumbu Y Kanan) */}
                <Line
                  id="weekly-line-naik"
                  yAxisId="os"
                  type="monotone"
                  dataKey="naikMagnitude"
                  name="Naik PAR"
                  stroke="#e11d48"
                  strokeWidth={2.6}
                  connectNulls
                  dot={WEEKLY_DOT_NAIK}
                  activeDot={WEEKLY_ACTIVE_DOT_NAIK}
                />

                {/* Garis Tren 2: Besaran Nominal OS Berkurang (Biru, Sumbu Y Kanan) */}
                <Line
                  id="weekly-line-os-berkurang"
                  yAxisId="os"
                  type="monotone"
                  dataKey="osBerkurangMagnitude"
                  name="OS Berkurang"
                  stroke="#0284c7"
                  strokeWidth={2.6}
                  connectNulls
                  dot={WEEKLY_DOT_OS}
                  activeDot={WEEKLY_ACTIVE_DOT_OS}
                />

                {/* Garis Tren 3: Besaran Nominal Turun PAR (Hijau, Sumbu Y Kanan) */}
                <Line
                  id="weekly-line-turun"
                  yAxisId="os"
                  type="monotone"
                  dataKey="turunMagnitude"
                  name="Turun PAR"
                  stroke="#059669"
                  strokeWidth={2.6}
                  connectNulls
                  dot={WEEKLY_DOT_TURUN}
                  activeDot={WEEKLY_ACTIVE_DOT_TURUN}
                />
              </ComposedChart>
            </ResponsiveContainer>
          </div>
        </div>
      )}
    </div>
  );
}

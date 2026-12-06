import { useState } from 'react';
import { CalendarDays } from 'lucide-react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Legend,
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

type TrafficChartMetric = 'CASES' | 'OS';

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
  payload?: ReadonlyArray<{ payload?: WeeklyParTrafficBucket }>;
}) {
  if (!active || !payload || payload.length === 0) return null;
  const datum = payload[0]?.payload;
  if (!datum) return null;

  return (
    <div className="rounded-xl bg-white border border-slate-200 shadow-lg p-3 text-xs space-y-2 min-w-[235px]">
      <div className="border-b border-slate-100 pb-1.5">
        <div className="font-extrabold text-[#0f5c63]">{datum.fullLabel}</div>
        <div className="text-[11px] text-slate-500">
          Total {formatNumberID(datum.totalCases)} transaksi PAR
        </div>
      </div>

      <div className="space-y-1.5">
        <div className="flex items-center justify-between gap-3">
          <span className="inline-flex items-center gap-1.5 text-slate-600 font-semibold">
            <span className="w-2.5 h-2.5 rounded-xs bg-rose-600 shrink-0" />
            Naik PAR
          </span>
          <span className="font-mono tabular-nums font-extrabold text-rose-600 text-right">
            {formatNumberID(datum.naikCases)} kss · {formatRupiah(datum.naikOs)}
          </span>
        </div>

        <div className="flex items-center justify-between gap-3">
          <span className="inline-flex items-center gap-1.5 text-slate-600 font-semibold">
            <span className="w-2.5 h-2.5 rounded-xs bg-emerald-600 shrink-0" />
            Turun PAR
          </span>
          <span className="font-mono tabular-nums font-extrabold text-emerald-700 text-right">
            {formatNumberID(datum.turunCases)} kss · {formatRupiah(datum.turunOs)}
          </span>
        </div>

        <div className="flex items-center justify-between gap-3">
          <span className="inline-flex items-center gap-1.5 text-slate-600 font-semibold">
            <span className="w-2.5 h-2.5 rounded-xs bg-cyan-600 shrink-0" />
            OS Berkurang
          </span>
          <span className="font-mono tabular-nums font-extrabold text-cyan-700 text-right">
            {formatNumberID(datum.osBerkurangCases)} kss ·{' '}
            {formatRupiah(datum.osBerkurangOs)}
          </span>
        </div>
      </div>
    </div>
  );
}

export function WeeklyParTrafficChart({
  traffic,
  title = 'Grafik Traffic PAR Mingguan',
  subtitle,
  compact = false,
  selectedWeekKey,
  onSelectWeekKey,
}: WeeklyParTrafficChartProps) {
  const [metric, setMetric] = useState<TrafficChartMetric>('CASES');

  const resolvedSubtitle =
    subtitle ||
    (traffic.hasDatedRows
      ? `Kalender kerja Senin–Jumat · Periode ${traffic.activeMonthLabel} (${formatNumberID(
          traffic.totalDatedCases
        )} transaksi)`
      : 'Kalender kerja Senin–Jumat');

  return (
    <div
      className={`bg-white rounded-2xl border border-slate-200/80 ${
        compact ? 'p-4 sm:p-5' : 'p-5 sm:p-6'
      } shadow-xs space-y-4`}
    >
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div className="flex items-start gap-3">
          <div className="w-9 h-9 rounded-xl bg-teal-50 text-[#0f5c63] flex items-center justify-center shrink-0">
            <CalendarDays className="w-4 h-4 sm:w-5 sm:h-5" />
          </div>
          <div>
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900 font-display">
              {title}
            </h2>
            <p className="text-[11px] sm:text-xs text-slate-500 mt-0.5">
              {resolvedSubtitle}
            </p>
          </div>
        </div>

        {traffic.hasDatedRows && (
          <div className="inline-flex items-center rounded-xl bg-slate-100 p-1 self-start sm:self-auto shrink-0">
            <button
              type="button"
              onClick={() => setMetric('CASES')}
              className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-colors cursor-pointer ${
                metric === 'CASES'
                  ? 'bg-[#0f5c63] text-white shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Jumlah Kasus
            </button>
            <button
              type="button"
              onClick={() => setMetric('OS')}
              className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-colors cursor-pointer ${
                metric === 'OS'
                  ? 'bg-[#0f5c63] text-white shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Nominal OS
            </button>
          </div>
        )}
      </div>

      {!traffic.hasDatedRows ? (
        <div className="rounded-xl bg-slate-50 border border-slate-200 p-5 text-center text-xs text-slate-500">
          {traffic.summaryText}
        </div>
      ) : (
        <div className="space-y-3">
          <div className={`w-full ${compact ? 'h-56 sm:h-64' : 'h-64 sm:h-72'}`}>
            <ResponsiveContainer width="100%" height="100%">
              <BarChart
                data={traffic.weeks}
                margin={{ top: 10, right: 12, left: metric === 'OS' ? 4 : -12, bottom: 8 }}
                barGap={4}
                onClick={(state) => {
                  if (!onSelectWeekKey) return;
                  const clickedLabel = state?.activeLabel;
                  if (typeof clickedLabel === 'string') {
                    const matched = traffic.weeks.find(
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
                <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                <XAxis
                  dataKey="shortLabel"
                  tick={(props: {
                    x?: number | string;
                    y?: number | string;
                    payload?: { value?: string };
                  }) => {
                    const x = Number(props.x || 0);
                    const y = Number(props.y || 0);
                    const val = String(props.payload?.value || '');
                    const wk = traffic.weeks.find((w) => w.shortLabel === val);
                    const isSelected = selectedWeekKey === val;
                    return (
                      <g transform={`translate(${x},${y})`}>
                        <text
                          x={0}
                          y={0}
                          dy={12}
                          textAnchor="middle"
                          fill={isSelected ? '#0f5c63' : '#334155'}
                          fontSize={11}
                          fontWeight={isSelected ? 800 : 700}
                        >
                          {val}
                        </text>
                        {wk && (
                          <text
                            x={0}
                            y={0}
                            dy={25}
                            textAnchor="middle"
                            fill="#64748b"
                            fontSize={10}
                          >
                            {wk.dateRangeLabel}
                          </text>
                        )}
                      </g>
                    );
                  }}
                  height={40}
                  axisLine={{ stroke: '#cbd5e1' }}
                  tickLine={false}
                />
                <YAxis
                  allowDecimals={false}
                  tickFormatter={
                    metric === 'OS'
                      ? (v: number) => formatCompactRupiah(v)
                      : (v: number) => formatNumberID(v)
                  }
                  tick={{ fontSize: 11, fill: '#64748b' }}
                  axisLine={false}
                  tickLine={false}
                  width={metric === 'OS' ? 58 : 42}
                />
                <Tooltip content={<WeeklyTrafficTooltip />} cursor={{ fill: '#f1f5f9' }} />
                <Legend
                  verticalAlign="top"
                  height={28}
                  iconType="square"
                  wrapperStyle={{ fontSize: '11px', fontWeight: 700 }}
                />
                <Bar
                  dataKey={metric === 'CASES' ? 'naikCases' : 'naikOs'}
                  name="Naik PAR"
                  fill="#e11d48"
                  radius={[5, 5, 0, 0]}
                  maxBarSize={26}
                />
                <Bar
                  dataKey={metric === 'CASES' ? 'turunCases' : 'turunOs'}
                  name="Turun PAR"
                  fill="#059669"
                  radius={[5, 5, 0, 0]}
                  maxBarSize={26}
                />
                <Bar
                  dataKey={metric === 'CASES' ? 'osBerkurangCases' : 'osBerkurangOs'}
                  name="OS Berkurang"
                  fill="#0891b2"
                  radius={[5, 5, 0, 0]}
                  maxBarSize={26}
                />
              </BarChart>
            </ResponsiveContainer>
          </div>

          {/* Ringkasan Singkat Traffic Mingguan */}
          <div className="rounded-xl bg-slate-50 border border-slate-200/80 px-3.5 py-2.5 text-xs text-slate-600 leading-relaxed flex flex-wrap items-center justify-between gap-2">
            <span>{traffic.summaryText}</span>
            {traffic.undatedCases > 0 && (
              <span className="text-[11px] font-semibold text-slate-500 whitespace-nowrap">
                ({formatNumberID(traffic.undatedCases)} transaksi tanpa tanggal)
              </span>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

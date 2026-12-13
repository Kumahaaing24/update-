import { useMemo, useState } from 'react';
import {
  Bar,
  CartesianGrid,
  ComposedChart,
  Legend,
  Line,
  ReferenceLine,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import {
  Activity,
  Calendar,
  ChevronDown,
  ChevronUp,
  Layers,
  Maximize2,
  ShieldAlert,
  TrendingUp,
  Users,
  Wallet,
} from 'lucide-react';
import type {
  AnnualMonthSummary,
  AnnualProgressData,
  AnnualStaffMonthRecord,
} from '../types/branch';
import { computeValidParPercent } from '../utils/annualProgressParser';
import { matchesStaffFilter, normalizeStaffName } from '../utils/excelParser';
import { formatNumberID, formatRupiah } from '../utils/formatters';
import {
  FullscreenTablePortal,
  TableFullscreenWrapper,
} from './TableFullscreenWrapper';

type AnnualMetricTab = 'PAR' | 'TPK' | 'CAPAIAN' | 'OS_PERUBAHAN';

const ANNUAL_TAB_OPTIONS: ReadonlyArray<{
  id: AnnualMetricTab;
  label: string;
}> = [
  { id: 'PAR', label: 'PAR' },
  { id: 'TPK', label: 'TPK' },
  { id: 'CAPAIAN', label: 'Capaian' },
  { id: 'OS_PERUBAHAN', label: 'OS Perubahan' },
];

function TwoLineHeader({
  line1,
  line2,
  align = 'center',
}: {
  line1: string;
  line2?: string;
  align?: 'left' | 'center' | 'right';
}) {
  const alignCls =
    align === 'center'
      ? 'items-center text-center'
      : align === 'left'
      ? 'items-start text-left'
      : 'items-end text-right';
  if (!line2) {
    return (
      <span className={`block leading-[1.2] whitespace-nowrap ${alignCls}`}>
        {line1}
      </span>
    );
  }
  return (
    <span className={`inline-flex flex-col leading-[1.18] ${alignCls}`}>
      <span className="whitespace-nowrap">{line1}</span>
      <span className="whitespace-nowrap">{line2}</span>
    </span>
  );
}

interface AnnualProgressAnalyticsSectionProps {
  annualProgressData?: AnnualProgressData;
  isStaffMode: boolean;
  staffFilterName: string;
}

interface MonthDataPoint {
  monthKey: string;
  monthLabel: string;
  shortLabel: string;
  sheetName: string;
  staffCount: number;
  colZHeader: string;
  rec: AnnualStaffMonthRecord;
  /** Acuan grafik pilihan PAR: Kolom F REKAP (rekap bulanan), Kolom F REKAP STAF (fokus staf), atau Kolom F JANUARI–DESEMBER */
  perubahanOsParChart: number;
  /** Acuan rincian per bulan: Kolom F pada sheet JANUARI–DESEMBER */
  perubahanOsParMonthly: number;
  perubahanSourceTag: string;
}

function formatCompactRupiahAxis(val: number): string {
  const abs = Math.abs(val);
  const sign = val < 0 ? '-' : '';
  if (abs >= 1_000_000_000) {
    return `${sign}${(abs / 1_000_000_000).toFixed(1).replace('.0', '')} M`;
  }
  if (abs >= 1_000_000) {
    return `${sign}${(abs / 1_000_000).toFixed(1).replace('.0', '')} Jt`;
  }
  if (abs >= 1_000) {
    return `${sign}${(abs / 1_000).toFixed(0)} Rb`;
  }
  return `${sign}${abs}`;
}

function formatSignedRupiah(val: number): string {
  if (!Number.isFinite(val) || Math.abs(val) < 1e-9) return 'Rp 0';
  const sign = val > 0 ? '+' : '-';
  return `${sign}${formatRupiah(Math.abs(val))}`;
}

const STANDARD_CHART_MARGIN = { top: 10, right: 12, left: 0, bottom: 4 };
const X_AXIS_TICK = { fontSize: 11, fill: '#334155', fontWeight: 700 };
const Y_AXIS_TICK_DEFAULT = { fontSize: 10, fill: '#475569' };
const Y_AXIS_TICK_PAR_RIGHT = { fontSize: 10, fill: '#e11d48' };
const Y_AXIS_TICK_TPK_RIGHT = { fontSize: 10, fill: '#0f766e' };
const Y_AXIS_TICK_CAPAIAN_RIGHT = { fontSize: 10, fill: '#0369a1' };
const STANDARD_TOOLTIP_CONTENT_STYLE = {
  borderRadius: '12px',
  borderColor: '#cbd5e1',
  fontSize: '12px',
  boxShadow: '0 8px 20px rgba(15,23,42,0.08)',
};
const LEGEND_WRAPPER_STYLE = { fontSize: '11px' };
const BAR_RADIUS_STD: [number, number, number, number] = [6, 6, 0, 0];
const LINE_DOT_PAR = { r: 4, fill: '#e11d48' };
const LINE_DOT_TPK = { r: 4, fill: '#f59e0b' };
const LINE_DOT_CAPAIAN = { r: 4, fill: '#0284c7' };
const ACTIVE_DOT_6 = { r: 6 };

const OS_PERUBAHAN_PLUS_COLOR = '#e11d48';
const OS_PERUBAHAN_MINUS_COLOR = '#16a34a';
const OS_PERUBAHAN_GRADIENT_ID = 'annual-os-perubahan-sign-gradient';
const Y_AXIS_DOMAIN_ZERO_AUTO: [number, 'auto'] = [0, 'auto'];

function formatCompactRupiahTick(v: number | string): string {
  return formatCompactRupiahAxis(Number(v));
}

function formatPercentTick(v: number | string): string {
  return `${formatNumberID(Number(v), 1)}%`;
}

function formatParTooltipValue(value: unknown, name: unknown): [string, string] {
  const num = Number(value || 0);
  const label = String(name ?? '');
  if (label === '% PAR') {
    return [`${formatNumberID(num, 2)}%`, label];
  }
  return [formatRupiah(num), label];
}

function formatTpkTooltipValue(value: unknown, name: unknown): [string, string] {
  const num = Number(value || 0);
  const label = String(name ?? '');
  if (label === 'Jumlah TPK') {
    return [`${formatNumberID(num, 0)} klien`, label];
  }
  return [formatRupiah(num), label];
}

function formatCapaianTooltipValue(value: unknown, name: unknown): [string, string] {
  const num = Number(value || 0);
  const label = String(name ?? '');
  if (label === 'Total Poin') {
    return [formatNumberID(num, 1), label];
  }
  return [formatRupiah(num), label];
}

function formatMonthTooltipLabel(label: unknown): string {
  return `Bulan ${String(label ?? '')}`;
}

interface AnnualChartDatum {
  bulan: string;
  bulanLengkap: string;
  netOsParLabel: string;
  perubahanOsParChart: number;
  perubahanOsParMonthly: number;
  perubahanOsParAbs: number;
  perubahanSign: 'PLUS' | 'MINUS';
  osPar: number;
  pctOsPar: number;
  osPerubahan: number;
  parBaru: number;
  parSelesai: number;
  osBerkurang: number;
  tpk: number;
  osPokokTpk: number;
  outstanding: number;
  disburse: number;
  netAnggota: number;
  totalPoin: number;
  klien: number;
}

function buildAnnualChartData(
  points: MonthDataPoint[],
  netOsParLabel: string
): AnnualChartDatum[] {
  const out: AnnualChartDatum[] = [];
  for (let i = 0; i < points.length; i++) {
    const p = points[i];
    const validPctOsPar = computeValidParPercent(
      p.rec.osPar,
      p.rec.outstanding,
      p.rec.pctOsPar
    );
    const rawPerubahan = Number(p.perubahanOsParChart) || 0;
    const perubahanOsParAbs = Math.abs(rawPerubahan);
    const perubahanSign: 'PLUS' | 'MINUS' =
      rawPerubahan < 0 ? 'MINUS' : 'PLUS';

    out.push({
      bulan: p.shortLabel,
      bulanLengkap: p.monthLabel,
      netOsParLabel,
      perubahanOsParChart: rawPerubahan,
      perubahanOsParMonthly: p.perubahanOsParMonthly,
      perubahanOsParAbs,
      perubahanSign,
      osPar: p.rec.osPar,
      pctOsPar: validPctOsPar,
      osPerubahan: p.rec.osPerubahan,
      parBaru: p.rec.parBaru,
      parSelesai: p.rec.parSelesai,
      osBerkurang: p.rec.osBerkurang,
      tpk: p.rec.tpk,
      osPokokTpk: p.rec.osPokokTpk,
      outstanding: p.rec.outstanding,
      disburse: p.rec.disburse,
      netAnggota: p.rec.netAnggota,
      totalPoin: p.rec.totalPoin,
      klien: p.rec.klien,
    });
  }
  return out;
}

interface CustomDotProps {
  cx?: number;
  cy?: number;
  index?: number;
  payload?: AnnualChartDatum;
}

function renderOsPerubahanDot(props: CustomDotProps) {
  const { cx, cy, index, payload } = props;
  if (
    typeof cx !== 'number' ||
    typeof cy !== 'number' ||
    !Number.isFinite(cx) ||
    !Number.isFinite(cy)
  ) {
    return null;
  }
  const color =
    payload?.perubahanSign === 'MINUS'
      ? OS_PERUBAHAN_MINUS_COLOR
      : OS_PERUBAHAN_PLUS_COLOR;
  return (
    <circle
      key={`os-perubahan-dot-${index ?? cx}`}
      cx={cx}
      cy={cy}
      r={4.5}
      fill={color}
      stroke="#ffffff"
      strokeWidth={1.5}
    />
  );
}

function renderOsPerubahanActiveDot(props: CustomDotProps) {
  const { cx, cy, payload } = props;
  if (
    typeof cx !== 'number' ||
    typeof cy !== 'number' ||
    !Number.isFinite(cx) ||
    !Number.isFinite(cy)
  ) {
    return null;
  }
  const color =
    payload?.perubahanSign === 'MINUS'
      ? OS_PERUBAHAN_MINUS_COLOR
      : OS_PERUBAHAN_PLUS_COLOR;
  return (
    <circle
      cx={cx}
      cy={cy}
      r={6.5}
      fill={color}
      stroke="#ffffff"
      strokeWidth={2}
    />
  );
}

interface OsPerubahanTooltipProps {
  active?: boolean;
  payload?: ReadonlyArray<{ payload?: AnnualChartDatum }>;
}

function renderOsPerubahanTooltip({
  active,
  payload,
}: OsPerubahanTooltipProps) {
  if (!active || !payload || payload.length === 0) return null;
  const d = payload[0]?.payload;
  if (!d) return null;

  const isMinus = d.perubahanSign === 'MINUS';
  const signColor = isMinus
    ? OS_PERUBAHAN_MINUS_COLOR
    : OS_PERUBAHAN_PLUS_COLOR;
  const signLabel = isMinus ? 'Besaran Minus (< 0)' : 'Plus / ≥ 0';

  return (
    <div className="rounded-xl bg-white border border-slate-300 px-3 py-2.5 shadow-lg text-xs space-y-1.5 min-w-[230px]">
      <div className="font-extrabold text-slate-900 border-b border-slate-100 pb-1">
        Bulan {d.bulanLengkap}
      </div>
      <div className="flex items-center justify-between gap-3">
        <span className="inline-flex items-center gap-1.5 text-slate-600 font-medium">
          <span className="w-2.5 h-2.5 rounded-xs bg-[#004d4d] shrink-0" />
          <span>{d.netOsParLabel}</span>
        </span>
        <span className="font-bold font-mono tabular-nums text-[#004d4d]">
          {formatRupiah(d.osPar)}
        </span>
      </div>
      <div className="pt-1 border-t border-slate-100 space-y-1">
        <div className="flex items-center justify-between gap-3">
          <span className="inline-flex items-center gap-1.5 text-slate-600 font-medium">
            <span
              className="w-2.5 h-2.5 rounded-full shrink-0"
              style={{ backgroundColor: signColor }}
            />
            <span>Perubahan OS PAR</span>
          </span>
          <span
            className="font-bold font-mono tabular-nums"
            style={{ color: signColor }}
          >
            {formatSignedRupiah(d.perubahanOsParChart)}
          </span>
        </div>
        <div className="flex items-center justify-between gap-2 text-[11px]">
          <span className="text-slate-500 font-mono tabular-nums">
            Plot grafik (≥ 0): {formatRupiah(d.perubahanOsParAbs)}
          </span>
          <span
            className={`px-1.5 py-0.5 rounded font-bold whitespace-nowrap ${
              isMinus
                ? 'bg-emerald-50 text-emerald-700'
                : 'bg-rose-50 text-rose-700'
            }`}
          >
            {signLabel}
          </span>
        </div>
      </div>
    </div>
  );
}

export function AnnualProgressAnalyticsSection({
  annualProgressData,
  isStaffMode,
  staffFilterName,
}: AnnualProgressAnalyticsSectionProps) {
  const [activeTab, setActiveTab] = useState<AnnualMetricTab>('PAR');
  const [selectedStaffKey, setSelectedStaffKey] = useState<string>('ALL');
  const [showMonthlyBreakdown, setShowMonthlyBreakdown] = useState(false);
  const [showLatestStaffBreakdown, setShowLatestStaffBreakdown] =
    useState(false);
  const [isChartFullscreen, setIsChartFullscreen] = useState(false);

  const populatedMonths = useMemo<AnnualMonthSummary[]>(() => {
    if (!annualProgressData?.months) return [];
    return annualProgressData.months.filter((m) => m.hasData);
  }, [annualProgressData]);

  // Daftar opsi staf unik dari seluruh bulan terisi dan REKAP STAF
  const availableStaffOptions = useMemo(() => {
    if (isStaffMode) return [];
    const map = new Map<string, string>();
    for (const m of populatedMonths) {
      for (const s of m.staffRows) {
        const key = normalizeStaffName(s.staffName);
        if (key && !map.has(key)) {
          map.set(key, s.staffName.replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim());
        }
      }
    }
    for (const rs of annualProgressData?.rekapStafRows || []) {
      const key = normalizeStaffName(rs.staffName);
      if (key && !map.has(key)) {
        map.set(key, rs.staffName.replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim());
      }
    }
    return Array.from(map.entries())
      .map(([key, name]) => ({ key, name }))
      .sort((a, b) => a.name.localeCompare(b.name));
  }, [populatedMonths, annualProgressData?.rekapStafRows, isStaffMode]);

  const effectiveStaffKey = useMemo(() => {
    if (isStaffMode) return '__SELF__';
    if (
      selectedStaffKey !== 'ALL' &&
      !availableStaffOptions.some((o) => o.key === selectedStaffKey)
    ) {
      return 'ALL';
    }
    return selectedStaffKey;
  }, [isStaffMode, selectedStaffKey, availableStaffOptions]);

  const isStaffFocused = isStaffMode || effectiveStaffKey !== 'ALL';

  // Baris REKAP STAF (Kolom F) untuk staf yang sedang difokuskan (jika sheet REKAP STAF tersedia)
  const matchedRekapStafRow = useMemo<AnnualStaffMonthRecord | null>(() => {
    if (!isStaffFocused) return null;
    const rows = annualProgressData?.rekapStafRows || [];
    if (rows.length === 0) return null;
    if (isStaffMode) {
      return (
        rows.find((s) => matchesStaffFilter(s.staffName, staffFilterName)) ||
        null
      );
    }
    return (
      rows.find(
        (s) =>
          normalizeStaffName(s.staffName) === effectiveStaffKey ||
          matchesStaffFilter(s.staffName, effectiveStaffKey)
      ) || null
    );
  }, [
    isStaffFocused,
    annualProgressData?.rekapStafRows,
    isStaffMode,
    staffFilterName,
    effectiveStaffKey,
  ]);

  // Titik data bulanan (HANYA bulan terisi; bulan kosong dilewati):
  // - Skala Cabang (Total Cabang): acuan utama sheet REKAP (JANUARI–DESEMBER), fallback ke sheet bulanan bila REKAP belum tersedia/0
  // - Performa & Grafik Per Staf: baca langsung baris nama staf dari seluruh sheet bulan JANUARI–DESEMBER yang terisi (+ REKAP STAF sebagai pelengkap)
  const monthlyPoints = useMemo<MonthDataPoint[]>(() => {
    const out: MonthDataPoint[] = [];
    const rekapBulananLabel =
      annualProgressData?.rekapBulananSheetName || 'REKAP';
    const rekapStafLabel =
      annualProgressData?.rekapStafSheetName || 'REKAP STAF';

    for (const m of populatedMonths) {
      if (isStaffMode) {
        const matched = m.staffRows.find((s) =>
          matchesStaffFilter(s.staffName, staffFilterName)
        );
        if (!matched) continue;
        const hasMonthlyColF = Math.abs(matched.osPerubahan) > 1e-9;
        const hasRekapStafFallback =
          !hasMonthlyColF &&
          typeof matched.rekapStafOsPerubahan === 'number' &&
          Number.isFinite(matched.rekapStafOsPerubahan) &&
          Math.abs(matched.rekapStafOsPerubahan) > 1e-9;
        const perubahanVal = hasRekapStafFallback
          ? (matched.rekapStafOsPerubahan as number)
          : matched.osPerubahan;
        out.push({
          monthKey: m.monthKey,
          monthLabel: m.monthLabel,
          shortLabel: m.shortLabel,
          sheetName: m.sheetName,
          staffCount: 1,
          colZHeader: m.colZHeader,
          rec: matched,
          perubahanOsParChart: perubahanVal,
          perubahanOsParMonthly: perubahanVal,
          perubahanSourceTag: hasRekapStafFallback
            ? `${rekapStafLabel} · Kolom F`
            : `${m.sheetName || m.monthKey} · Kolom F`,
        });
      } else if (effectiveStaffKey !== 'ALL') {
        const matched = m.staffRows.find(
          (s) =>
            normalizeStaffName(s.staffName) === effectiveStaffKey ||
            matchesStaffFilter(s.staffName, effectiveStaffKey)
        );
        if (!matched) continue;
        const hasMonthlyColF = Math.abs(matched.osPerubahan) > 1e-9;
        const hasRekapStafFallback =
          !hasMonthlyColF &&
          typeof matched.rekapStafOsPerubahan === 'number' &&
          Number.isFinite(matched.rekapStafOsPerubahan) &&
          Math.abs(matched.rekapStafOsPerubahan) > 1e-9;
        const perubahanVal = hasRekapStafFallback
          ? (matched.rekapStafOsPerubahan as number)
          : matched.osPerubahan;
        out.push({
          monthKey: m.monthKey,
          monthLabel: m.monthLabel,
          shortLabel: m.shortLabel,
          sheetName: m.sheetName,
          staffCount: 1,
          colZHeader: m.colZHeader,
          rec: matched,
          perubahanOsParChart: perubahanVal,
          perubahanOsParMonthly: perubahanVal,
          perubahanSourceTag: hasRekapStafFallback
            ? `${rekapStafLabel} · Kolom F`
            : `${m.sheetName || m.monthKey} · Kolom F`,
        });
      } else {
        const hasRekapColF =
          Boolean(m.rekapHasRow) &&
          typeof m.rekapOsPerubahan === 'number' &&
          Number.isFinite(m.rekapOsPerubahan);
        const perubahanBranchVal = hasRekapColF
          ? (m.rekapOsPerubahan as number)
          : m.branchTotal.osPerubahan;
        out.push({
          monthKey: m.monthKey,
          monthLabel: m.monthLabel,
          shortLabel: m.shortLabel,
          sheetName: m.sheetName,
          staffCount: m.staffCount,
          colZHeader: m.colZHeader,
          rec: m.branchTotal,
          perubahanOsParChart: perubahanBranchVal,
          perubahanOsParMonthly: perubahanBranchVal,
          perubahanSourceTag: hasRekapColF
            ? `${rekapBulananLabel} · Kolom F`
            : `${m.sheetName || m.monthKey} · Kolom F`,
        });
      }
    }

    // Jika fokus ke staf dan data hanya ada di REKAP STAF (belum muncul di sheet bulan JANUARI–DESEMBER), gunakan REKAP STAF sebagai pelengkap
    if (out.length === 0 && matchedRekapStafRow) {
      out.push({
        monthKey: 'REKAP_STAF',
        monthLabel: rekapStafLabel,
        shortLabel: 'Rekap',
        sheetName: rekapStafLabel,
        staffCount: 1,
        colZHeader: '',
        rec: matchedRekapStafRow,
        perubahanOsParChart: matchedRekapStafRow.osPerubahan,
        perubahanOsParMonthly: matchedRekapStafRow.osPerubahan,
        perubahanSourceTag: `${rekapStafLabel} · Kolom F`,
      });
    }

    return out;
  }, [
    populatedMonths,
    isStaffMode,
    staffFilterName,
    effectiveStaffKey,
    annualProgressData?.rekapBulananSheetName,
    annualProgressData?.rekapStafSheetName,
    matchedRekapStafRow,
  ]);

  const hasDisburseData = useMemo(
    () => monthlyPoints.some((p) => Math.abs(p.rec.disburse) > 0),
    [monthlyPoints]
  );

  const hasDirectMonthlyStaffPoints = useMemo(
    () => monthlyPoints.some((p) => p.monthKey !== 'REKAP_STAF'),
    [monthlyPoints]
  );
  const rekapBulananName = annualProgressData?.rekapBulananSheetName || 'REKAP';
  const rekapStafName = annualProgressData?.rekapStafSheetName || 'REKAP STAF';
  const isBranchFromRekap = useMemo(
    () =>
      !isStaffFocused &&
      monthlyPoints.some((p) =>
        p.perubahanSourceTag.startsWith(rekapBulananName)
      ),
    [isStaffFocused, monthlyPoints, rekapBulananName]
  );

  const parBarLegendName = 'Net Outstanding PAR';

  const chartData = useMemo(
    () => buildAnnualChartData(monthlyPoints, parBarLegendName),
    [monthlyPoints, parBarLegendName]
  );

  // Warna garis pada tab OS Perubahan (Math.abs >= 0):
  // merah (#e11d48) untuk nilai plus / tidak minus (>= 0), hijau (#16a34a) untuk besaran minus (< 0)
  const osPerubahanLineColorConfig = useMemo(() => {
    const n = chartData.length;
    if (n === 0) {
      return {
        stroke: OS_PERUBAHAN_PLUS_COLOR,
        stops: [] as Array<{ key: string; offset: string; color: string }>,
      };
    }
    if (n === 1) {
      return {
        stroke:
          chartData[0].perubahanSign === 'MINUS'
            ? OS_PERUBAHAN_MINUS_COLOR
            : OS_PERUBAHAN_PLUS_COLOR,
        stops: [] as Array<{ key: string; offset: string; color: string }>,
      };
    }

    let hasPlus = false;
    let hasMinus = false;
    let minAbs = Infinity;
    let maxAbs = -Infinity;
    for (let i = 0; i < n; i++) {
      const val = chartData[i].perubahanOsParAbs;
      if (val < minAbs) minAbs = val;
      if (val > maxAbs) maxAbs = val;
      if (i > 0) {
        if (chartData[i].perubahanSign === 'MINUS') hasMinus = true;
        else hasPlus = true;
      }
    }

    if (!hasMinus) {
      return {
        stroke: OS_PERUBAHAN_PLUS_COLOR,
        stops: [] as Array<{ key: string; offset: string; color: string }>,
      };
    }
    if (!hasPlus) {
      return {
        stroke: OS_PERUBAHAN_MINUS_COLOR,
        stops: [] as Array<{ key: string; offset: string; color: string }>,
      };
    }
    // Jika semua nilai Math.abs identik (garis mendatar tinggi 0), hindari gradient objectBoundingBox yang bisa tak tampak di SVG
    if (maxAbs - minAbs <= 1e-9) {
      const lastSign = chartData[n - 1].perubahanSign;
      return {
        stroke:
          lastSign === 'MINUS'
            ? OS_PERUBAHAN_MINUS_COLOR
            : OS_PERUBAHAN_PLUS_COLOR,
        stops: [] as Array<{ key: string; offset: string; color: string }>,
      };
    }

    const stops: Array<{ key: string; offset: string; color: string }> = [];
    for (let i = 1; i < n; i++) {
      const segColor =
        chartData[i].perubahanSign === 'MINUS'
          ? OS_PERUBAHAN_MINUS_COLOR
          : OS_PERUBAHAN_PLUS_COLOR;
      const startPct = (((i - 1) / (n - 1)) * 100).toFixed(4);
      const endPct = ((i / (n - 1)) * 100).toFixed(4);
      stops.push({
        key: `os-seg-${i}-start`,
        offset: `${startPct}%`,
        color: segColor,
      });
      stops.push({
        key: `os-seg-${i}-end`,
        offset: `${endPct}%`,
        color: segColor,
      });
    }
    return {
      stroke: `url(#${OS_PERUBAHAN_GRADIENT_ID})`,
      stops,
    };
  }, [chartData]);

  // Jika belum ada file Progres Tahunan sama sekali, jangan memenuhi tampilan Tahunan yang sudah ada
  if (!annualProgressData?.fileName) {
    return null;
  }

  const latestPoint =
    monthlyPoints.length > 0 ? monthlyPoints[monthlyPoints.length - 1] : null;
  const prevPoint =
    monthlyPoints.length >= 2 ? monthlyPoints[monthlyPoints.length - 2] : null;
  const latestMonthFull =
    [...populatedMonths].reverse().find((m) => m.staffRows.length > 0) ||
    (populatedMonths.length > 0
      ? populatedMonths[populatedMonths.length - 1]
      : null);

  const selectedStaffDisplayName = isStaffMode
    ? staffFilterName || 'Anda'
    : effectiveStaffKey === 'ALL'
    ? 'Total Cabang'
    : availableStaffOptions.find((o) => o.key === effectiveStaffKey)?.name ||
      'Staf Terpilih';

  const parChartSourceBadge = isStaffFocused
    ? hasDirectMonthlyStaffPoints
      ? matchedRekapStafRow
        ? `JANUARI–DESEMBER (+ ${rekapStafName})`
        : 'JANUARI–DESEMBER · Net OS PAR'
      : `${rekapStafName} · Net OS PAR`
    : isBranchFromRekap
    ? `${rekapBulananName} · Net OS PAR`
    : 'JANUARI–DESEMBER · Net OS PAR';

  const osPerubahanSourceBadge = isStaffFocused
    ? hasDirectMonthlyStaffPoints
      ? matchedRekapStafRow
        ? `JANUARI–DESEMBER (+ ${rekapStafName})`
        : 'JANUARI–DESEMBER · Perubahan OS PAR'
      : `${rekapStafName} · Perubahan OS PAR`
    : isBranchFromRekap
    ? `${rekapBulananName} · Perubahan OS PAR`
    : 'JANUARI–DESEMBER · Perubahan OS PAR';

  const activeTabLabel =
    ANNUAL_TAB_OPTIONS.find((t) => t.id === activeTab)?.label || 'PAR';

  const activeChartTitle =
    activeTab === 'PAR'
      ? isStaffFocused
        ? hasDirectMonthlyStaffPoints
          ? 'Tren Net Outstanding PAR & % PAR Staf per Bulan Terisi'
          : 'Tren Net Outstanding PAR & % PAR Staf'
        : isBranchFromRekap
        ? 'Tren Net Outstanding PAR & % PAR Cabang per Bulan Terisi'
        : 'Tren Net Outstanding PAR & % PAR per Bulan Terisi'
      : activeTab === 'OS_PERUBAHAN'
      ? isStaffFocused
        ? 'Tren Perubahan OS PAR & Net Outstanding PAR Staf per Bulan Terisi'
        : 'Tren Perubahan OS PAR & Net Outstanding PAR Cabang per Bulan Terisi'
      : activeTab === 'TPK'
      ? 'Tren Pergerakan OS Pokok TPK & Jumlah TPK per Bulan Terisi'
      : hasDisburseData
      ? 'Tren Outstanding, Disburse & Total Poin per Bulan Terisi'
      : 'Tren Outstanding & Total Poin per Bulan Terisi';

  const renderAnnualChartContent = (heightClass: string) => (
    <div className={`w-full ${heightClass}`}>
      <ResponsiveContainer width="100%" height="100%">
        {activeTab === 'PAR' ? (
          <ComposedChart data={chartData} margin={STANDARD_CHART_MARGIN}>
            <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
            <XAxis dataKey="bulan" tick={X_AXIS_TICK} />
            <YAxis
              yAxisId="left"
              tickFormatter={formatCompactRupiahTick}
              tick={Y_AXIS_TICK_DEFAULT}
              width={56}
            />
            <YAxis
              yAxisId="right"
              orientation="right"
              tickFormatter={formatPercentTick}
              tick={Y_AXIS_TICK_PAR_RIGHT}
              width={46}
            />
            <ReferenceLine
              yAxisId="left"
              y={0}
              stroke="#94a3b8"
              strokeDasharray="3 3"
            />
            <Tooltip
              contentStyle={STANDARD_TOOLTIP_CONTENT_STYLE}
              formatter={formatParTooltipValue}
              labelFormatter={formatMonthTooltipLabel}
            />
            <Legend wrapperStyle={LEGEND_WRAPPER_STYLE} />
            <Bar
              id="bar-net-os-par"
              yAxisId="left"
              dataKey="osPar"
              name={parBarLegendName}
              fill="#004d4d"
              radius={BAR_RADIUS_STD}
              maxBarSize={44}
            />
            <Line
              id="line-pct-par"
              yAxisId="right"
              type="monotone"
              dataKey="pctOsPar"
              name="% PAR"
              stroke="#e11d48"
              strokeWidth={2.5}
              dot={LINE_DOT_PAR}
              activeDot={ACTIVE_DOT_6}
            />
          </ComposedChart>
        ) : activeTab === 'OS_PERUBAHAN' ? (
          <ComposedChart data={chartData} margin={STANDARD_CHART_MARGIN}>
            {osPerubahanLineColorConfig.stops.length > 0 && (
              <defs>
                <linearGradient
                  id={OS_PERUBAHAN_GRADIENT_ID}
                  x1="0"
                  y1="0"
                  x2="1"
                  y2="0"
                >
                  {osPerubahanLineColorConfig.stops.map((st) => (
                    <stop
                      key={st.key}
                      offset={st.offset}
                      stopColor={st.color}
                    />
                  ))}
                </linearGradient>
              </defs>
            )}
            <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
            <XAxis dataKey="bulan" tick={X_AXIS_TICK} />
            <YAxis
              yAxisId="left"
              domain={Y_AXIS_DOMAIN_ZERO_AUTO}
              tickFormatter={formatCompactRupiahTick}
              tick={Y_AXIS_TICK_DEFAULT}
              width={56}
            />
            <YAxis
              yAxisId="right"
              orientation="right"
              domain={Y_AXIS_DOMAIN_ZERO_AUTO}
              tickFormatter={formatCompactRupiahTick}
              tick={Y_AXIS_TICK_DEFAULT}
              width={54}
            />
            <ReferenceLine
              yAxisId="left"
              y={0}
              stroke="#94a3b8"
              strokeDasharray="3 3"
            />
            <Tooltip content={renderOsPerubahanTooltip} />
            <Bar
              id="bar-os-perubahan-net-par"
              yAxisId="left"
              dataKey="osPar"
              name={parBarLegendName}
              fill="#004d4d"
              radius={BAR_RADIUS_STD}
              maxBarSize={44}
            />
            <Line
              id="line-os-perubahan-abs"
              yAxisId="right"
              type="linear"
              dataKey="perubahanOsParAbs"
              name="Perubahan OS PAR"
              stroke={osPerubahanLineColorConfig.stroke}
              strokeWidth={2.5}
              dot={renderOsPerubahanDot}
              activeDot={renderOsPerubahanActiveDot}
            />
          </ComposedChart>
        ) : activeTab === 'TPK' ? (
          <ComposedChart data={chartData} margin={STANDARD_CHART_MARGIN}>
            <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
            <XAxis dataKey="bulan" tick={X_AXIS_TICK} />
            <YAxis
              yAxisId="left"
              tickFormatter={formatCompactRupiahTick}
              tick={Y_AXIS_TICK_DEFAULT}
              width={56}
            />
            <YAxis
              yAxisId="right"
              orientation="right"
              allowDecimals={false}
              tick={Y_AXIS_TICK_TPK_RIGHT}
              width={36}
            />
            <Tooltip
              contentStyle={STANDARD_TOOLTIP_CONTENT_STYLE}
              formatter={formatTpkTooltipValue}
              labelFormatter={formatMonthTooltipLabel}
            />
            <Legend wrapperStyle={LEGEND_WRAPPER_STYLE} />
            <Bar
              id="bar-os-pokok-tpk"
              yAxisId="left"
              dataKey="osPokokTpk"
              name="OS Pokok TPK"
              fill="#004d4d"
              radius={BAR_RADIUS_STD}
              maxBarSize={44}
            />
            <Line
              id="line-jumlah-tpk"
              yAxisId="right"
              type="monotone"
              dataKey="tpk"
              name="Jumlah TPK"
              stroke="#f59e0b"
              strokeWidth={2.5}
              dot={LINE_DOT_TPK}
              activeDot={ACTIVE_DOT_6}
            />
          </ComposedChart>
        ) : (
          <ComposedChart data={chartData} margin={STANDARD_CHART_MARGIN}>
            <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
            <XAxis dataKey="bulan" tick={X_AXIS_TICK} />
            <YAxis
              yAxisId="left"
              tickFormatter={formatCompactRupiahTick}
              tick={Y_AXIS_TICK_DEFAULT}
              width={56}
            />
            <YAxis
              yAxisId="right"
              orientation="right"
              tick={Y_AXIS_TICK_CAPAIAN_RIGHT}
              width={42}
            />
            <Tooltip
              contentStyle={STANDARD_TOOLTIP_CONTENT_STYLE}
              formatter={formatCapaianTooltipValue}
              labelFormatter={formatMonthTooltipLabel}
            />
            <Legend wrapperStyle={LEGEND_WRAPPER_STYLE} />
            <Bar
              id="bar-outstanding"
              yAxisId="left"
              dataKey="outstanding"
              name="Outstanding"
              fill="#004d4d"
              radius={BAR_RADIUS_STD}
              maxBarSize={40}
            />
            {hasDisburseData && (
              <Bar
                id="bar-disburse"
                yAxisId="left"
                dataKey="disburse"
                name="Disburse"
                fill="#14b8a6"
                radius={BAR_RADIUS_STD}
                maxBarSize={40}
              />
            )}
            <Line
              id="line-total-poin"
              yAxisId="right"
              type="monotone"
              dataKey="totalPoin"
              name="Total Poin"
              stroke="#0284c7"
              strokeWidth={2.5}
              dot={LINE_DOT_CAPAIAN}
              activeDot={ACTIVE_DOT_6}
            />
          </ComposedChart>
        )}
      </ResponsiveContainer>
    </div>
  );

  const renderMonthlyComparisonTable = () => (
    <table className="w-max min-w-full text-left border-collapse text-xs sm:text-[13px]">
      <thead className="sticky top-0 z-20 bg-[#0f5c63] text-white">
        <tr className="border-b border-teal-800/60">
          <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom whitespace-nowrap sticky left-0 z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark min-w-[104px] sm:min-w-[116px]">
            Bulan
          </th>
          {activeTab === 'PAR' && (
            <>
              <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[88px] sm:min-w-[96px]">
                <TwoLineHeader line1="PAR" line2="Baru" align="center" />
              </th>
              <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[92px] sm:min-w-[100px]">
                <TwoLineHeader line1="PAR" line2="Selesai" align="center" />
              </th>
              <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[102px] sm:min-w-[112px]">
                <TwoLineHeader line1="OS" line2="Berkurang" align="center" />
              </th>
              <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[152px] sm:min-w-[168px]">
                <TwoLineHeader line1="Net OS" line2="PAR" align="center" />
              </th>
              <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom min-w-[92px] sm:min-w-[102px]">
                <TwoLineHeader line1="%" line2="PAR" align="center" />
              </th>
            </>
          )}
          {activeTab === 'OS_PERUBAHAN' && (
            <>
              <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[88px] sm:min-w-[96px]">
                <TwoLineHeader line1="PAR" line2="Baru" align="center" />
              </th>
              <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[92px] sm:min-w-[100px]">
                <TwoLineHeader line1="PAR" line2="Selesai" align="center" />
              </th>
              <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[102px] sm:min-w-[112px]">
                <TwoLineHeader line1="OS" line2="Berkurang" align="center" />
              </th>
              <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[158px] sm:min-w-[174px]">
                <TwoLineHeader line1="Perubahan" line2="OS PAR" align="center" />
              </th>
              <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom min-w-[152px] sm:min-w-[168px]">
                <TwoLineHeader line1="Net OS" line2="PAR" align="center" />
              </th>
            </>
          )}
          {activeTab === 'TPK' && (
            <>
              <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[112px] sm:min-w-[124px]">
                <TwoLineHeader line1="Jumlah" line2="TPK" align="center" />
              </th>
              <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom min-w-[164px] sm:min-w-[180px]">
                <TwoLineHeader line1="OS Pokok" line2="TPK" align="center" />
              </th>
            </>
          )}
          {activeTab === 'CAPAIAN' && (
            <>
              <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[168px] sm:min-w-[184px]">
                <TwoLineHeader line1="Outstanding" align="center" />
              </th>
              <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom min-w-[164px] sm:min-w-[180px]">
                <TwoLineHeader line1="Disburse" align="center" />
              </th>
            </>
          )}
        </tr>
      </thead>
      <tbody className="divide-y divide-slate-100 bg-white">
        {monthlyPoints.map((p) => {
          const rowPctOsPar = computeValidParPercent(
            p.rec.osPar,
            p.rec.outstanding,
            p.rec.pctOsPar
          );

          return (
            <tr
              key={p.monthKey}
              className="group hover:bg-teal-50/40 transition-colors"
            >
              <td className="py-3 px-3.5 sm:px-4 text-center text-[13px] sm:text-sm font-bold text-slate-900 whitespace-nowrap sticky left-0 z-10 bg-white group-hover:bg-teal-50 border-r border-slate-200/80 sticky-col-shadow">
                {p.monthLabel}
              </td>
              {activeTab === 'PAR' && (
                <>
                  <td className="py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-rose-700 whitespace-nowrap">
                    {formatNumberID(p.rec.parBaru, 0)}
                  </td>
                  <td className="py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-emerald-700 whitespace-nowrap">
                    {formatNumberID(p.rec.parSelesai, 0)}
                  </td>
                  <td className="py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-slate-800 whitespace-nowrap">
                    {formatNumberID(p.rec.osBerkurang, 0)}
                  </td>
                  <td className="py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] text-[#004d4d] whitespace-nowrap">
                    {formatRupiah(p.rec.osPar)}
                  </td>
                  <td
                    className={`py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] whitespace-nowrap ${
                      rowPctOsPar > 5 ? 'text-rose-600' : 'text-[#004d4d]'
                    }`}
                  >
                    {formatNumberID(rowPctOsPar, 2)}%
                  </td>
                </>
              )}
              {activeTab === 'OS_PERUBAHAN' && (
                <>
                  <td className="py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-rose-700 whitespace-nowrap">
                    {formatNumberID(p.rec.parBaru, 0)}
                  </td>
                  <td className="py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-emerald-700 whitespace-nowrap">
                    {formatNumberID(p.rec.parSelesai, 0)}
                  </td>
                  <td className="py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-slate-800 whitespace-nowrap">
                    {formatNumberID(p.rec.osBerkurang, 0)}
                  </td>
                  <td
                    className={`py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] whitespace-nowrap ${
                      p.perubahanOsParChart < 0
                        ? 'text-emerald-700'
                        : p.perubahanOsParChart > 0
                        ? 'text-rose-600'
                        : 'text-slate-800'
                    }`}
                  >
                    {formatSignedRupiah(p.perubahanOsParChart)}
                  </td>
                  <td className="py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-[#004d4d] whitespace-nowrap">
                    {formatRupiah(p.rec.osPar)}
                  </td>
                </>
              )}
              {activeTab === 'TPK' && (
                <>
                  <td className="py-3 px-3.5 sm:px-4 text-center text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-slate-900 whitespace-nowrap">
                    {formatNumberID(p.rec.tpk, 0)}
                  </td>
                  <td className="py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] text-[#004d4d] whitespace-nowrap">
                    {formatRupiah(p.rec.osPokokTpk)}
                  </td>
                </>
              )}
              {activeTab === 'CAPAIAN' && (
                <>
                  <td className="py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] text-slate-900 whitespace-nowrap">
                    {formatRupiah(p.rec.outstanding)}
                  </td>
                  <td className="py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] text-[#004d4d] whitespace-nowrap">
                    {formatRupiah(p.rec.disburse)}
                  </td>
                </>
              )}
            </tr>
          );
        })}
      </tbody>
    </table>
  );

  const fullscreenTabSwitcher = (
    <div className="inline-flex items-center rounded-lg bg-[#0f5c63] p-0.5 border border-cyan-700 max-w-full overflow-x-auto">
      {ANNUAL_TAB_OPTIONS.map((t) => (
        <button
          key={t.id}
          type="button"
          onClick={() => setActiveTab(t.id)}
          className={`px-2 py-1 rounded-md text-[10.5px] sm:text-xs font-bold transition-colors whitespace-nowrap cursor-pointer ${
            activeTab === t.id
              ? 'bg-white text-[#08383d]'
              : 'text-cyan-100 hover:text-white'
          }`}
        >
          {t.label}
        </button>
      ))}
    </div>
  );

  const extraSourceSheetNames = (annualProgressData.rekapSheets || []).map(
    (r) => r.sheetName
  );

  const rangeBadgeText =
    populatedMonths.length === 0
      ? annualProgressData.rekapStafRows?.length
        ? `${annualProgressData.rekapStafSheetName || 'REKAP STAF'} (${annualProgressData.rekapStafRows.length} staf)`
        : '0 Bulan Terisi'
      : populatedMonths.length === 1
      ? `1 Bulan Terisi: ${populatedMonths[0].monthLabel}`
      : `${populatedMonths.length} Bulan Terisi: ${populatedMonths[0].shortLabel} – ${
          populatedMonths[populatedMonths.length - 1].shortLabel
        }`;

  return (
    <section className="rounded-2xl bg-white border border-teal-900/15 shadow-xs overflow-hidden">
      {/* Header Utama */}
      <div className="p-4 sm:p-5 bg-gradient-to-r from-[#004d4d] to-[#0f5c63] text-white space-y-3">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div className="min-w-0 space-y-1">
            <div className="flex flex-wrap items-center gap-2">
              <Calendar className="w-4 h-4 text-teal-200 shrink-0" />
              <h2 className="text-sm sm:text-base font-extrabold tracking-tight">
                Analisa Pergerakan Progres Tahunan
                {annualProgressData.detectedYear
                  ? ` ${annualProgressData.detectedYear}`
                  : ''}
              </h2>
            </div>
            <p className="text-[11px] sm:text-xs text-teal-100/90 truncate">
              Sumber: <strong className="text-white">{annualProgressData.fileName}</strong>
              {extraSourceSheetNames.length > 0 && (
                <span> · Termasuk {extraSourceSheetNames.join(', ')}</span>
              )}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-white/15 border border-white/20 text-[11px] font-bold text-white">
              <span>{rangeBadgeText}</span>
            </span>

            {!isStaffMode && availableStaffOptions.length > 0 && (
              <select
                value={effectiveStaffKey}
                onChange={(e) => {
                  setSelectedStaffKey(e.target.value);
                  setShowLatestStaffBreakdown(false);
                }}
                aria-label="Filter staf analisa tahunan"
                className="text-xs font-bold px-2.5 py-1.5 rounded-lg bg-white text-slate-900 border border-teal-200 outline-none max-w-[190px] truncate cursor-pointer"
              >
                <option value="ALL">Total Cabang</option>
                {availableStaffOptions.map((opt) => (
                  <option key={opt.key} value={opt.key}>
                    {opt.name}
                  </option>
                ))}
              </select>
            )}
          </div>
        </div>

        {/* Strip Indikator 12 Bulan (Hanya bulan terisi yang dihitung, kosong dilewati) */}
        <div className="grid grid-cols-6 sm:grid-cols-12 gap-1">
          {annualProgressData.months.map((m) => (
            <div
              key={m.monthKey}
              className={`px-1.5 py-1 rounded-md text-center text-[10px] font-bold transition-colors ${
                m.hasData
                  ? 'bg-teal-300/25 text-white border border-teal-200/50'
                  : 'bg-black/15 text-teal-200/45 border border-white/10'
              }`}
              title={
                m.hasData
                  ? `${m.monthLabel}: Terisi (${m.staffCount} staf)`
                  : `${m.monthLabel}: Kosong (dilewati dari grafik & perhitungan tren)`
              }
            >
              {m.shortLabel}
            </div>
          ))}
        </div>
      </div>

      {/* Isi Analisa */}
      {monthlyPoints.length === 0 ? (
        <div className="p-6 text-center space-y-1.5">
          <div className="text-sm font-bold text-slate-800">
            {populatedMonths.length === 0
              ? 'Belum Ada Bulan yang Terisi Angka Capaian'
              : `Data ${selectedStaffDisplayName} Tidak Ditemukan pada Bulan Terisi`}
          </div>
          <p className="text-xs text-slate-500 max-w-md mx-auto leading-relaxed">
            {populatedMonths.length === 0
              ? 'Sheet bulanan terdeteksi namun seluruh bulan masih kosong. Setelah angka capaian diisi pada file rekap tahunan dan diunggah ulang, grafik pergerakan antar-bulan akan tampil otomatis.'
              : 'Nama staf belum muncul pada sheet bulan yang terisi di file Progres Tahunan saat ini.'}
          </p>
        </div>
      ) : (
        <div className="p-4 sm:p-5 space-y-5">
          {/* Tab Metrik Analisa: PAR | TPK | Capaian | OS Perubahan */}
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
            <div
              role="tablist"
              aria-label="Kategori Analisa Progres Tahunan"
              className="grid grid-cols-2 sm:inline-grid sm:grid-cols-4 gap-1 p-1 rounded-xl bg-slate-100 border border-slate-200 w-full sm:w-auto"
            >
              <button
                type="button"
                role="tab"
                aria-selected={activeTab === 'PAR'}
                onClick={() => setActiveTab('PAR')}
                className={`flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-extrabold transition-all cursor-pointer ${
                  activeTab === 'PAR'
                    ? 'bg-white text-teal-900 shadow-xs border border-slate-200'
                    : 'text-slate-600 hover:text-slate-900 border border-transparent'
                }`}
              >
                <ShieldAlert className="w-3.5 h-3.5 shrink-0" />
                <span>PAR</span>
              </button>

              <button
                type="button"
                role="tab"
                aria-selected={activeTab === 'TPK'}
                onClick={() => setActiveTab('TPK')}
                className={`flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-extrabold transition-all cursor-pointer ${
                  activeTab === 'TPK'
                    ? 'bg-white text-teal-900 shadow-xs border border-slate-200'
                    : 'text-slate-600 hover:text-slate-900 border border-transparent'
                }`}
              >
                <Wallet className="w-3.5 h-3.5 shrink-0" />
                <span>TPK</span>
              </button>

              <button
                type="button"
                role="tab"
                aria-selected={activeTab === 'CAPAIAN'}
                onClick={() => setActiveTab('CAPAIAN')}
                className={`flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-extrabold transition-all cursor-pointer ${
                  activeTab === 'CAPAIAN'
                    ? 'bg-white text-teal-900 shadow-xs border border-slate-200'
                    : 'text-slate-600 hover:text-slate-900 border border-transparent'
                }`}
              >
                <TrendingUp className="w-3.5 h-3.5 shrink-0" />
                <span>Capaian</span>
              </button>

              <button
                type="button"
                role="tab"
                aria-selected={activeTab === 'OS_PERUBAHAN'}
                onClick={() => setActiveTab('OS_PERUBAHAN')}
                className={`flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-extrabold transition-all cursor-pointer ${
                  activeTab === 'OS_PERUBAHAN'
                    ? 'bg-white text-teal-900 shadow-xs border border-slate-200'
                    : 'text-slate-600 hover:text-slate-900 border border-transparent'
                }`}
              >
                <Activity className="w-3.5 h-3.5 shrink-0" />
                <span>OS Perubahan</span>
              </button>
            </div>

            <div className="text-xs text-slate-500 flex items-center gap-1.5">
              <Layers className="w-3.5 h-3.5 text-teal-700 shrink-0" />
              <span>
                Tampilan: <strong className="text-slate-800">{selectedStaffDisplayName}</strong>
                {prevPoint && latestPoint
                  ? ` · Banding ${prevPoint.shortLabel} → ${latestPoint.shortLabel}`
                  : latestPoint
                  ? ` · Posisi ${latestPoint.monthLabel}`
                  : ''}
              </span>
            </div>
          </div>

          {/* Grafik Pergerakan Bulanan (hanya plot bulan terisi, tanpa angka 0 palsu) */}
          <div className="rounded-xl border border-slate-200/90 bg-slate-50/60 p-3.5 sm:p-4 space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs font-extrabold text-slate-800">
                {activeChartTitle}
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                {activeTab === 'PAR' && (
                  <span className="text-[11px] font-bold text-teal-900 bg-teal-50 border border-teal-200 px-2 py-0.5 rounded-md">
                    {parChartSourceBadge}
                  </span>
                )}
                {activeTab === 'OS_PERUBAHAN' && (
                  <span className="text-[11px] font-bold text-teal-900 bg-teal-50 border border-teal-200 px-2 py-0.5 rounded-md">
                    {osPerubahanSourceBadge}
                  </span>
                )}
                {monthlyPoints.length === 1 && (
                  <span className="text-[11px] font-semibold text-slate-600 bg-white border border-slate-200 px-2 py-0.5 rounded-md">
                    Baru 1 bulan terisi ({monthlyPoints[0].monthLabel}) · Bulan kosong dilewati
                  </span>
                )}
                <button
                  type="button"
                  onClick={() => setIsChartFullscreen(true)}
                  className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-white hover:bg-teal-50 text-[#0f5c63] border border-slate-200 hover:border-teal-300 text-[11px] font-bold shadow-2xs transition-colors cursor-pointer whitespace-nowrap"
                  title="Tampilkan grafik & rincian dalam Layar Penuh (Landscape)"
                >
                  <Maximize2 className="w-3.5 h-3.5 shrink-0" />
                  <span>Layar Penuh</span>
                </button>
              </div>
            </div>

            {renderAnnualChartContent('h-[245px] landscape:h-[225px] sm:h-[285px]')}

            {activeTab === 'OS_PERUBAHAN' && (
              <div className="flex flex-wrap items-center justify-center gap-x-4 gap-y-1.5 pt-1 text-[11px] font-semibold text-slate-600">
                <span className="inline-flex items-center gap-1.5">
                  <span className="w-3 h-2.5 rounded-xs bg-[#004d4d] shrink-0" />
                  <span>{parBarLegendName}</span>
                </span>
                <span className="inline-flex items-center gap-1.5">
                  <span className="w-3.5 h-0.5 rounded-full bg-[#e11d48] shrink-0" />
                  <span className="text-rose-700">Merah: Plus / ≥ 0</span>
                </span>
                <span className="inline-flex items-center gap-1.5">
                  <span className="w-3.5 h-0.5 rounded-full bg-[#16a34a] shrink-0" />
                  <span className="text-emerald-700">Hijau: Besaran Minus (&lt; 0)</span>
                </span>
              </div>
            )}
          </div>

          {/* Tabel Perbandingan Antar-Bulan (Terlipat Bawaan / Collapsible + Layar Penuh & Landscape) */}
          <div className="pt-1 border-t border-slate-100 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <button
                type="button"
                onClick={() => setShowMonthlyBreakdown((prev) => !prev)}
                className="inline-flex items-center gap-1.5 text-xs font-extrabold text-[#0f5c63] hover:text-[#004d4d] transition-colors cursor-pointer"
                aria-expanded={showMonthlyBreakdown}
              >
                <Calendar className="w-3.5 h-3.5 shrink-0" />
                <span>
                  {showMonthlyBreakdown
                    ? `Tutup Rincian Pergerakan Antar-Bulan (${activeTabLabel})`
                    : `Lihat Rincian Pergerakan Antar-Bulan (${monthlyPoints.length} bulan · ${activeTabLabel})`}
                </span>
                {showMonthlyBreakdown ? (
                  <ChevronUp className="w-4 h-4 shrink-0" />
                ) : (
                  <ChevronDown className="w-4 h-4 shrink-0" />
                )}
              </button>
              {showMonthlyBreakdown && (
                <span className="text-[11px] font-semibold text-slate-500">
                  {selectedStaffDisplayName}
                </span>
              )}
            </div>

            {showMonthlyBreakdown && (
              <TableFullscreenWrapper
                title={`Rincian Pergerakan Antar-Bulan (${activeTabLabel})`}
                subtitle={`${selectedStaffDisplayName} · ${monthlyPoints.length} Bulan Terisi · Kolom pertama & judul terkunci`}
                maxHeightClass="max-h-[420px] landscape:max-h-[65dvh]"
                headerExtra={fullscreenTabSwitcher}
              >
                {renderMonthlyComparisonTable()}
              </TableFullscreenWrapper>
            )}
          </div>

          {/* Portal Layar Penuh Grafik & Rincian (Auto Landscape + Putar Landscape) */}
          <FullscreenTablePortal
            open={isChartFullscreen}
            title={`Analisa Pergerakan Progres Tahunan · ${activeTabLabel}`}
            subtitle={`${selectedStaffDisplayName} · ${rangeBadgeText}`}
            onClose={() => setIsChartFullscreen(false)}
            headerExtra={fullscreenTabSwitcher}
          >
            <div className="p-3 sm:p-5 space-y-4 bg-white min-h-full">
              <div className="rounded-xl border border-slate-200/90 bg-slate-50/60 p-3 sm:p-4 space-y-2">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="text-xs sm:text-sm font-extrabold text-slate-800">
                    {activeChartTitle}
                  </div>
                  {(activeTab === 'PAR' || activeTab === 'OS_PERUBAHAN') && (
                    <span className="text-[11px] font-bold text-teal-900 bg-teal-50 border border-teal-200 px-2 py-0.5 rounded-md">
                      {activeTab === 'PAR'
                        ? parChartSourceBadge
                        : osPerubahanSourceBadge}
                    </span>
                  )}
                </div>
                {renderAnnualChartContent('h-[240px] sm:h-[310px]')}
                {activeTab === 'OS_PERUBAHAN' && (
                  <div className="flex flex-wrap items-center justify-center gap-x-4 gap-y-1.5 pt-1 text-[11px] font-semibold text-slate-600">
                    <span className="inline-flex items-center gap-1.5">
                      <span className="w-3 h-2.5 rounded-xs bg-[#004d4d] shrink-0" />
                      <span>{parBarLegendName}</span>
                    </span>
                    <span className="inline-flex items-center gap-1.5">
                      <span className="w-3.5 h-0.5 rounded-full bg-[#e11d48] shrink-0" />
                      <span className="text-rose-700">Merah: Plus / ≥ 0</span>
                    </span>
                    <span className="inline-flex items-center gap-1.5">
                      <span className="w-3.5 h-0.5 rounded-full bg-[#16a34a] shrink-0" />
                      <span className="text-emerald-700">Hijau: Besaran Minus (&lt; 0)</span>
                    </span>
                  </div>
                )}
              </div>

              <div className="space-y-1.5">
                <div className="text-xs font-extrabold text-slate-800">
                  Rincian Pergerakan Antar-Bulan ({monthlyPoints.length} Bulan Terisi)
                </div>
                <div className="table-scroll-x rounded-xl border border-slate-200">
                  {renderMonthlyComparisonTable()}
                </div>
              </div>
            </div>
          </FullscreenTablePortal>

          {/* Opsi Rincian per Staf pada Bulan Terakhir (khusus mode Manajer / Total Cabang, terlipat default agar ringkas) */}
          {!isStaffMode &&
            effectiveStaffKey === 'ALL' &&
            latestMonthFull &&
            latestMonthFull.staffRows.length > 0 && (
              <div className="pt-1 border-t border-slate-100 space-y-3">
                <button
                  type="button"
                  onClick={() =>
                    setShowLatestStaffBreakdown((prev) => !prev)
                  }
                  className="inline-flex items-center gap-1.5 text-xs font-extrabold text-[#0f5c63] hover:text-[#004d4d] transition-colors cursor-pointer"
                  aria-expanded={showLatestStaffBreakdown}
                >
                  <Users className="w-3.5 h-3.5 shrink-0" />
                  <span>
                    {showLatestStaffBreakdown
                      ? `Tutup Rincian Staf (${latestMonthFull.monthLabel})`
                      : `Lihat Rincian Staf Bulan ${latestMonthFull.monthLabel} (${latestMonthFull.staffRows.length} staf)`}
                  </span>
                  {showLatestStaffBreakdown ? (
                    <ChevronUp className="w-4 h-4 shrink-0" />
                  ) : (
                    <ChevronDown className="w-4 h-4 shrink-0" />
                  )}
                </button>

                {showLatestStaffBreakdown && (
                  <TableFullscreenWrapper
                    title={`Rincian Staf Bulan ${latestMonthFull.monthLabel} (${latestMonthFull.staffRows.length} Staf)`}
                    subtitle="Klik nama staf untuk melihat grafik pergerakan · Kolom pertama & judul terkunci"
                    maxHeightClass="max-h-[420px] landscape:max-h-[65dvh]"
                  >
                    <table className="w-max min-w-full text-left border-collapse text-xs sm:text-[13px]">
                      <thead className="sticky top-0 z-20 bg-[#0f5c63] text-white">
                        <tr className="border-b border-teal-800/60">
                          <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom whitespace-nowrap sticky left-0 z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark min-w-[148px]">
                            Nama Staf
                          </th>
                          <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[156px]">
                            <TwoLineHeader line1="Perubahan" line2="OS PAR" align="center" />
                          </th>
                          <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[152px]">
                            <TwoLineHeader line1="Net OS" line2="PAR" align="center" />
                          </th>
                          <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[88px]">
                            <TwoLineHeader line1="%" line2="PAR" align="center" />
                          </th>
                          <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[78px]">
                            <TwoLineHeader line1="TPK" align="center" />
                          </th>
                          <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[152px]">
                            <TwoLineHeader line1="OS Pokok" line2="TPK" align="center" />
                          </th>
                          <th className="py-3 px-3.5 sm:px-4 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[164px]">
                            <TwoLineHeader line1="Outstanding" align="center" />
                          </th>
                          <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom border-r border-white/10 min-w-[88px]">
                            <TwoLineHeader line1="Net" line2="Agt" align="center" />
                          </th>
                          <th className="py-3 px-3 sm:px-3.5 font-extrabold text-[11px] sm:text-xs text-center align-bottom min-w-[84px]">
                            <TwoLineHeader line1="Poin" align="center" />
                          </th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 bg-white">
                        {latestMonthFull.staffRows
                          .slice()
                          .sort((a, b) => b.totalPoin - a.totalPoin)
                          .map((st) => {
                            const staffPerubahanColF =
                              Math.abs(st.osPerubahan) > 1e-9
                                ? st.osPerubahan
                                : typeof st.rekapStafOsPerubahan === 'number' &&
                                  Number.isFinite(st.rekapStafOsPerubahan)
                                ? st.rekapStafOsPerubahan
                                : st.osPerubahan;
                            const staffPctOsPar = computeValidParPercent(
                              st.osPar,
                              st.outstanding,
                              st.pctOsPar
                            );
                            return (
                              <tr
                                key={normalizeStaffName(st.staffName) || st.staffName}
                                onClick={() =>
                                  setSelectedStaffKey(
                                    normalizeStaffName(st.staffName)
                                  )
                                }
                                className="group hover:bg-teal-50/50 transition-colors cursor-pointer"
                                title="Klik untuk melihat grafik pergerakan staf ini"
                              >
                                <td className="py-3 px-3.5 sm:px-4 text-center text-[13px] sm:text-sm font-bold text-slate-900 whitespace-nowrap sticky left-0 z-10 bg-white group-hover:bg-teal-50 border-r border-slate-200/80 sticky-col-shadow">
                                  {st.staffName}
                                </td>
                                <td
                                  className={`py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] whitespace-nowrap ${
                                    staffPerubahanColF < 0
                                      ? 'text-emerald-700'
                                      : staffPerubahanColF > 0
                                      ? 'text-rose-600'
                                      : 'text-slate-800'
                                  }`}
                                >
                                  {formatSignedRupiah(staffPerubahanColF)}
                                </td>
                                <td className="py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-slate-900 whitespace-nowrap">
                                  {formatRupiah(st.osPar)}
                                </td>
                                <td
                                  className={`py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] whitespace-nowrap ${
                                    staffPctOsPar > 5
                                      ? 'text-rose-600'
                                      : 'text-[#004d4d]'
                                  }`}
                                >
                                  {formatNumberID(staffPctOsPar, 2)}%
                                </td>
                                <td className="py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-slate-900 whitespace-nowrap">
                                  {formatNumberID(st.tpk, 0)}
                                </td>
                                <td className="py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-slate-900 whitespace-nowrap">
                                  {formatRupiah(st.osPokokTpk)}
                                </td>
                                <td className="py-3 px-3.5 sm:px-4 text-right text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] text-slate-900 whitespace-nowrap">
                                  {formatRupiah(st.outstanding)}
                                </td>
                                <td className="py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-bold font-mono tabular-nums tracking-[-0.015em] text-slate-900 whitespace-nowrap">
                                  {formatNumberID(st.netAnggota, 0)}
                                </td>
                                <td className="py-3 px-3 sm:px-3.5 text-center text-[15px] sm:text-base font-extrabold font-mono tabular-nums tracking-[-0.015em] text-[#004d4d] whitespace-nowrap">
                                  {formatNumberID(st.totalPoin, 1)}
                                </td>
                              </tr>
                            );
                          })}
                      </tbody>
                    </table>
                  </TableFullscreenWrapper>
                )}
              </div>
            )}
        </div>
      )}
    </section>
  );
}

import { useMemo, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight, Search } from 'lucide-react';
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
import type { ExcelSheetsMap } from '../types/branch';
import {
  extractDetailParRows,
  matchesCtapStaffFilter,
  stripCtapStaffCodePrefix,
  sumDetailParRows,
  type DetailParStaffRow,
} from '../utils/detailParAnalytics';
import { formatNumberID, formatRupiah } from '../utils/formatters';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { getSheetRowsCaseInsensitive } from '../utils/excelParser';
import { TableFullscreenWrapper } from './TableFullscreenWrapper';

interface DetailParBulananSectionProps {
  sheets: ExcelSheetsMap;
  isStaffRestricted?: boolean;
  staffFilterName?: string | null;
  staffFilterCandidates?: string[] | null;
  staffFilterNik?: string | null;
}

interface DualMetricChartDatum {
  label: string;
  fullLabel: string;
  client: number;
  outstanding: number;
}

interface TahapChartDatum {
  label: string;
  fullLabel: string;
  setor: number;
  tab: number;
  detailRow?: DetailParStaffRow;
}

function formatCompactRupiahAxis(val: number): string {
  const abs = Math.abs(val);
  const sign = val < 0 ? '-' : '';
  if (abs >= 1_000_000_000) {
    return `${sign}${(abs / 1_000_000_000).toFixed(1).replace('.', ',')} M`;
  }
  if (abs >= 1_000_000) {
    return `${sign}${(abs / 1_000_000).toFixed(1).replace('.', ',')} Jt`;
  }
  if (abs >= 1_000) {
    return `${sign}${(abs / 1_000).toFixed(0)} Rb`;
  }
  return `${sign}${formatNumberID(abs)}`;
}

function DualMetricTooltip({
  active,
  payload,
}: {
  active?: boolean;
  payload?: ReadonlyArray<{ payload?: DualMetricChartDatum }>;
}) {
  if (!active || !payload || payload.length === 0) return null;
  const datum = payload[0]?.payload;
  if (!datum) return null;

  return (
    <div className="rounded-xl bg-white border border-slate-200 shadow-lg p-3 text-xs space-y-1.5 min-w-[210px]">
      <div className="font-extrabold text-[#004d4d] border-b border-slate-100 pb-1">
        {datum.fullLabel}
      </div>
      <div className="flex items-center justify-between gap-4">
        <span className="text-slate-600 font-semibold">Client:</span>
        <span className="font-mono tabular-nums font-extrabold text-[#004d4d]">
          {formatNumberID(datum.client)} Client
        </span>
      </div>
      <div className="flex items-center justify-between gap-4">
        <span className="text-slate-600 font-semibold">Outstanding:</span>
        <span className="font-mono tabular-nums font-extrabold text-orange-600">
          {formatRupiah(datum.outstanding)}
        </span>
      </div>
    </div>
  );
}

function TahapTooltip({
  active,
  payload,
}: {
  active?: boolean;
  payload?: ReadonlyArray<{ payload?: TahapChartDatum }>;
}) {
  if (!active || !payload || payload.length === 0) return null;
  const datum = payload[0]?.payload;
  if (!datum) return null;

  return (
    <div className="rounded-xl bg-white border border-slate-200 shadow-lg p-3 text-xs space-y-1.5 min-w-[215px]">
      <div className="font-extrabold text-[#004d4d] border-b border-slate-100 pb-1">
        {datum.fullLabel}
      </div>
      <div className="flex items-center justify-between gap-4">
        <span className="text-slate-600 font-semibold">Total Setor:</span>
        <span className="font-mono tabular-nums font-extrabold text-[#004d4d]">
          {formatNumberID(datum.setor)}
        </span>
      </div>
      <div className="flex items-center justify-between gap-4">
        <span className="text-slate-600 font-semibold">Total Tab:</span>
        <span className="font-mono tabular-nums font-extrabold text-orange-600">
          {formatNumberID(datum.tab)}
        </span>
      </div>
      {datum.detailRow && (
        <div className="pt-1 border-t border-slate-100 space-y-0.5 text-[11px] text-slate-600">
          <div className="flex justify-between gap-3">
            <span>Minggu Ke-1 (Setor / Tab):</span>
            <span className="font-mono tabular-nums font-bold text-slate-800">
              {formatNumberID(datum.detailRow.tahap1Setor)} / {formatNumberID(datum.detailRow.tahap1Tab)}
            </span>
          </div>
          <div className="flex justify-between gap-3">
            <span>Minggu Ke-2 (Setor / Tab):</span>
            <span className="font-mono tabular-nums font-bold text-slate-800">
              {formatNumberID(datum.detailRow.tahap2Setor)} / {formatNumberID(datum.detailRow.tahap2Tab)}
            </span>
          </div>
          <div className="flex justify-between gap-3">
            <span>Minggu Ke-3 (Setor / Tab):</span>
            <span className="font-mono tabular-nums font-bold text-slate-800">
              {formatNumberID(datum.detailRow.tahap3Setor)} / {formatNumberID(datum.detailRow.tahap3Tab)}
            </span>
          </div>
          <div className="flex justify-between gap-3">
            <span>Minggu Ke-4 (Setor / Tab):</span>
            <span className="font-mono tabular-nums font-bold text-slate-800">
              {formatNumberID(datum.detailRow.tahap4Setor)} / {formatNumberID(datum.detailRow.tahap4Tab)}
            </span>
          </div>
          <div className="flex justify-between gap-3">
            <span>Minggu Ke-5 (Setor / Tab):</span>
            <span className="font-mono tabular-nums font-bold text-slate-800">
              {formatNumberID(datum.detailRow.tahap5Setor)} / {formatNumberID(datum.detailRow.tahap5Tab)}
            </span>
          </div>
        </div>
      )}
    </div>
  );
}

export function DetailParBulananSection({
  sheets,
  isStaffRestricted = false,
  staffFilterName = null,
  staffFilterCandidates = null,
  staffFilterNik = null,
}: DetailParBulananSectionProps) {
  const { getCustomHeader } = useTableCustomization();
  const [selectedStaff, setSelectedStaff] = useState<string>('ALL');
  const [tableSearch, setTableSearch] = useState<string>('');
  const parTableScrollRef = useRef<HTMLDivElement>(null);

  const lockedStaffMode = Boolean(isStaffRestricted || staffFilterName);
  const activeStaffFilter =
    staffFilterCandidates && staffFilterCandidates.length > 0
      ? staffFilterCandidates
      : staffFilterName;

  // Sumber data baku dari sheet CTAP (rentang A–BL, Baris 1 & 2 Header, Baris 3+ Data Staf)
  const rawStaffRows = useMemo(
    () => extractDetailParRows(getSheetRowsCaseInsensitive(sheets, 'CTAP')),
    [sheets]
  );

  const allStaffRows = useMemo(() => {
    if (!lockedStaffMode) return rawStaffRows;
    return rawStaffRows.filter((r) =>
      matchesCtapStaffFilter(r.namaStaf, activeStaffFilter, staffFilterNik)
    );
  }, [rawStaffRows, lockedStaffMode, activeStaffFilter, staffFilterNik]);

  const staffOptions = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    allStaffRows.forEach((row) => {
      const upper = row.namaStaf.toUpperCase();
      if (!seen.has(upper)) {
        seen.add(upper);
        list.push(row.namaStaf);
      }
    });
    return list;
  }, [allStaffRows]);

  const effectiveSelectedStaff = useMemo(() => {
    if (lockedStaffMode) {
      return allStaffRows[0]?.namaStaf || staffFilterName || 'STAF';
    }
    if (selectedStaff === 'ALL') return 'ALL';
    const stillExists = staffOptions.some(
      (name) => name.toUpperCase() === selectedStaff.toUpperCase()
    );
    return stillExists ? selectedStaff : 'ALL';
  }, [lockedStaffMode, allStaffRows, staffFilterName, selectedStaff, staffOptions]);

  const chartScopedRows = useMemo(() => {
    if (lockedStaffMode) return allStaffRows;
    if (effectiveSelectedStaff === 'ALL') return allStaffRows;
    return allStaffRows.filter(
      (r) => r.namaStaf.toUpperCase() === effectiveSelectedStaff.toUpperCase()
    );
  }, [lockedStaffMode, allStaffRows, effectiveSelectedStaff]);

  const chartTotals = useMemo(
    () => sumDetailParRows(chartScopedRows),
    [chartScopedRows]
  );

  // Grafik 1: Komposisi Status dan Kondisi PAR (P–AE, Total AF–AG)
  const statusChartData = useMemo<DualMetricChartDatum[]>(
    () => [
      {
        label: 'Tdk Bergerak',
        fullLabel: 'Tidak Bergerak',
        client: chartTotals.tidakBergerakClient,
        outstanding: chartTotals.tidakBergerakOs,
      },
      {
        label: 'Blm Ketutup',
        fullLabel: 'Ada - Belum Ketutup Tunggakan',
        client: chartTotals.belumKetutupClient,
        outstanding: chartTotals.belumKetutupOs,
      },
      {
        label: 'Tdk Full',
        fullLabel: 'Ada - Tidak Full / Masih Nabung',
        client: chartTotals.tidakFullClient,
        outstanding: chartTotals.tidakFullOs,
      },
      {
        label: 'Blm Bayar',
        fullLabel: 'Ada - Belum Bayar',
        client: chartTotals.belumBayarClient,
        outstanding: chartTotals.belumBayarOs,
      },
      {
        label: 'Sulit Ketemu',
        fullLabel: 'Ada - Sulit Ketemu',
        client: chartTotals.sulitKetemuClient,
        outstanding: chartTotals.sulitKetemuOs,
      },
      {
        label: 'Belum Tau',
        fullLabel: 'Belum Tau',
        client: chartTotals.belumTauClient,
        outstanding: chartTotals.belumTauOs,
      },
      {
        label: 'Kabur/Pindah',
        fullLabel: 'Kabur / Pindah',
        client: chartTotals.kaburPindahClient,
        outstanding: chartTotals.kaburPindahOs,
      },
      {
        label: 'PAR Baru',
        fullLabel: 'PAR Baru',
        client: chartTotals.baruClient,
        outstanding: chartTotals.baruOs,
      },
    ],
    [chartTotals]
  );

  // Grafik 2: Sebaran PAR Berdasarkan Hari (AI–AR, melewati AH)
  const dayChartData = useMemo<DualMetricChartDatum[]>(
    () => [
      {
        label: 'Senin',
        fullLabel: 'Hari Senin',
        client: chartTotals.seninClient,
        outstanding: chartTotals.seninOs,
      },
      {
        label: 'Selasa',
        fullLabel: 'Hari Selasa',
        client: chartTotals.selasaClient,
        outstanding: chartTotals.selasaOs,
      },
      {
        label: 'Rabu',
        fullLabel: 'Hari Rabu',
        client: chartTotals.rabuClient,
        outstanding: chartTotals.rabuOs,
      },
      {
        label: 'Kamis',
        fullLabel: 'Hari Kamis',
        client: chartTotals.kamisClient,
        outstanding: chartTotals.kamisOs,
      },
      {
        label: 'Jumat',
        fullLabel: 'Hari Jumat',
        client: chartTotals.jumatClient,
        outstanding: chartTotals.jumatOs,
      },
    ],
    [chartTotals]
  );

  // Grafik 3: Kategori Top-Up / Reguler (AS–AX, Total AY–AZ)
  const loanTypeChartData = useMemo<DualMetricChartDatum[]>(
    () => [
      {
        label: 'Khusus',
        fullLabel: 'Kategori: Khusus',
        client: chartTotals.khususClient,
        outstanding: chartTotals.khususOs,
      },
      {
        label: 'Non Top-Up',
        fullLabel: 'Kategori: Non Top-Up',
        client: chartTotals.nonTopUpClient,
        outstanding: chartTotals.nonTopUpOs,
      },
      {
        label: 'Reguler',
        fullLabel: 'Kategori: Reguler',
        client: chartTotals.regulerClient,
        outstanding: chartTotals.regulerOs,
      },
    ],
    [chartTotals]
  );

  // Grafik 4: Sebaran PAR per Produk Pinjaman (BA–BL)
  const productChartData = useMemo<DualMetricChartDatum[]>(
    () => [
      {
        label: 'P.Umum',
        fullLabel: 'Produk Pinjaman: P.Umum',
        client: chartTotals.pUmumClient,
        outstanding: chartTotals.pUmumOs,
      },
      {
        label: 'P.Mikro Bisnis',
        fullLabel: 'Produk Pinjaman: P.Mikro Bisnis',
        client: chartTotals.pMikroBisnisClient,
        outstanding: chartTotals.pMikroBisnisOs,
      },
      {
        label: 'P.Arta',
        fullLabel: 'Produk Pinjaman: P.Arta',
        client: chartTotals.pArtaClient,
        outstanding: chartTotals.pArtaOs,
      },
      {
        label: 'P.Renovasi',
        fullLabel: 'Produk Pinjaman: P.Renovasi',
        client: chartTotals.pRenovasiClient,
        outstanding: chartTotals.pRenovasiOs,
      },
      {
        label: 'PPD',
        fullLabel: 'Produk Pinjaman: PPD',
        client: chartTotals.ppdClient,
        outstanding: chartTotals.ppdOs,
      },
      {
        label: 'P.Sanitasi',
        fullLabel: 'Produk Pinjaman: P.Sanitasi',
        client: chartTotals.pSanitasiClient,
        outstanding: chartTotals.pSanitasiOs,
      },
    ],
    [chartTotals]
  );

  // Grafik 5: Efektivitas Setoran PAR Minggu Ke-1 s/d 5 per Staf (F–O)
  const tahapChartData = useMemo<TahapChartDatum[]>(() => {
    if (effectiveSelectedStaff !== 'ALL' && chartScopedRows.length === 1) {
      const row = chartScopedRows[0];
      return [
        {
          label: 'Minggu Ke-1',
          fullLabel: `${row.namaStaf} · Minggu Ke-1`,
          setor: row.tahap1Setor,
          tab: row.tahap1Tab,
        },
        {
          label: 'Minggu Ke-2',
          fullLabel: `${row.namaStaf} · Minggu Ke-2`,
          setor: row.tahap2Setor,
          tab: row.tahap2Tab,
        },
        {
          label: 'Minggu Ke-3',
          fullLabel: `${row.namaStaf} · Minggu Ke-3`,
          setor: row.tahap3Setor,
          tab: row.tahap3Tab,
        },
        {
          label: 'Minggu Ke-4',
          fullLabel: `${row.namaStaf} · Minggu Ke-4`,
          setor: row.tahap4Setor,
          tab: row.tahap4Tab,
        },
        {
          label: 'Minggu Ke-5',
          fullLabel: `${row.namaStaf} · Minggu Ke-5`,
          setor: row.tahap5Setor,
          tab: row.tahap5Tab,
        },
      ];
    }

    return chartScopedRows.map((row) => {
      const cleanShort = stripCtapStaffCodePrefix(row.namaStaf) || row.namaStaf;
      return {
        label:
          cleanShort.length > 12 ? `${cleanShort.slice(0, 11)}…` : cleanShort,
        fullLabel: `${row.namaStaf} (Minggu Ke-1 s/d 5)`,
        setor: row.totalSetor,
        tab: row.totalTab,
        detailRow: row,
      };
    });
  }, [chartScopedRows, effectiveSelectedStaff]);

  const tableFilteredRows = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    return chartScopedRows.filter((row) =>
      q === '' ? true : row.namaStaf.toLowerCase().includes(q)
    );
  }, [chartScopedRows, tableSearch]);

  const tableTotals = useMemo(
    () => sumDetailParRows(tableFilteredRows),
    [tableFilteredRows]
  );

  if (allStaffRows.length === 0) {
    return (
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-teal-900/15 space-y-2">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div>
            <h2 className="text-base sm:text-lg font-extrabold text-[#004d4d]">
              Analisis Detail PAR Bulanan
            </h2>
          </div>
        </div>
        <div className="rounded-xl bg-slate-50 border border-slate-200 p-5 text-center text-xs text-slate-500">
          {lockedStaffMode && rawStaffRows.length > 0
            ? `Data analisis PAR atas nama ${staffFilterName || 'Anda'} belum ditemukan pada sheet CTAP.`
            : 'Data analisis PAR pada sheet CTAP belum tersedia. Silakan unggah file Excel laporan cabang terbaru melalui menu Pengaturan.'}
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-5 pt-2">
      {/* Header Bagian & Filter Nama Staf */}
      <div className="bg-[#004d4d] text-white rounded-2xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-extrabold tracking-tight">
              Analisis Detail PAR Bulanan
            </h2>
          </div>

          {lockedStaffMode ? (
            <div className="inline-flex items-center gap-2 self-start sm:self-auto px-3.5 py-2 rounded-xl bg-white/15 border border-white/20 text-xs font-bold text-white">
              <span className="text-teal-100">Staf:</span>
              <span>{allStaffRows[0]?.namaStaf || staffFilterName}</span>
            </div>
          ) : (
            <div className="flex items-center gap-2 self-start sm:self-auto">
              <label
                htmlFor="detail-par-staff-filter"
                className="text-xs font-bold text-teal-100 whitespace-nowrap"
              >
                Nama Staf:
              </label>
              <select
                id="detail-par-staff-filter"
                value={effectiveSelectedStaff}
                onChange={(e) => setSelectedStaff(e.target.value)}
                className="text-xs font-bold px-3 py-2 rounded-xl bg-white text-[#004d4d] border border-teal-200 outline-none cursor-pointer min-h-[38px]"
              >
                <option value="ALL">Semua Cabang</option>
                {staffOptions.map((staffName) => (
                  <option key={staffName} value={staffName}>
                    {staffName}
                  </option>
                ))}
              </select>
            </div>
          )}
        </div>

        {/* 3 Ringkasan Cepat PAR */}
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <div className="min-w-0 rounded-xl bg-white/10 border border-white/15 p-3.5">
            <div className="text-[11px] font-semibold text-teal-100">
              Rekening &amp; Anggota PAR
            </div>
            <div className="text-base sm:text-lg font-extrabold font-mono tabular-nums text-white mt-1 break-words">
              {formatNumberID(chartTotals.jmlRekeningPar)} Rek ·{' '}
              {formatNumberID(chartTotals.jmlAnggotaPar)} Agt
            </div>
          </div>

          <div className="min-w-0 rounded-xl bg-white/10 border border-orange-400/40 p-3.5">
            <div className="text-[11px] font-semibold text-orange-200">
              Total Status PAR Klien ({formatNumberID(chartTotals.totalStatusClient)} Client)
            </div>
            <div className="text-base sm:text-lg font-extrabold font-mono tabular-nums text-orange-300 mt-1 break-words">
              {formatRupiah(chartTotals.totalStatusOs)}
            </div>
          </div>

          <div className="min-w-0 rounded-xl bg-white/10 border border-white/15 p-3.5">
            <div className="text-[11px] font-semibold text-teal-100">
              Efektivitas Minggu Ke-1 s/d 5
            </div>
            <div className="text-base sm:text-lg font-extrabold font-mono tabular-nums text-white mt-1 break-words">
              {formatNumberID(chartTotals.totalSetor)} Setor ·{' '}
              <span className="text-orange-300">
                {formatNumberID(chartTotals.totalTab)} Tab
              </span>
            </div>
          </div>
        </div>
      </div>

      {/* Grid Grafik Interaktif */}
      <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
        {/* Grafik 1: Komposisi Status dan Kondisi PAR (8 Status, P–AE / Total AF–AG) */}
        <div className="bg-white rounded-2xl p-4 sm:p-5 border border-slate-200/90 space-y-3">
          <div>
            <h3 className="text-sm sm:text-base font-extrabold text-[#004d4d]">
              1. Komposisi Status dan Kondisi PAR
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Perbandingan Client dan Outstanding (Rp) pada 8 kondisi PAR
            </p>
          </div>
          <div className="w-full overflow-x-auto pb-1">
            <div className="min-w-[560px] h-[290px]">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={statusChartData}
                  margin={{ top: 10, right: 10, left: 0, bottom: 20 }}
                  barGap={4}
                >
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                  <XAxis
                    dataKey="label"
                    interval={0}
                    angle={-15}
                    textAnchor="end"
                    height={52}
                    tick={{ fontSize: 10, fill: '#334155', fontWeight: 600 }}
                    axisLine={{ stroke: '#cbd5e1' }}
                    tickLine={false}
                  />
                  <YAxis
                    yAxisId="client"
                    width={42}
                    allowDecimals={false}
                    tick={{ fontSize: 10, fill: '#004d4d', fontWeight: 600 }}
                    axisLine={false}
                    tickLine={false}
                  />
                  <YAxis
                    yAxisId="os"
                    orientation="right"
                    width={62}
                    tickFormatter={formatCompactRupiahAxis}
                    tick={{ fontSize: 10, fill: '#ea580c', fontWeight: 600 }}
                    axisLine={false}
                    tickLine={false}
                  />
                  <Tooltip content={<DualMetricTooltip />} />
                  <Legend wrapperStyle={{ fontSize: '11px', paddingTop: '4px' }} />
                  <Bar
                    yAxisId="client"
                    dataKey="client"
                    name="Client"
                    fill="#004d4d"
                    radius={[4, 4, 0, 0]}
                    maxBarSize={24}
                  />
                  <Bar
                    yAxisId="os"
                    dataKey="outstanding"
                    name="Outstanding (Rp)"
                    fill="#ea580c"
                    radius={[4, 4, 0, 0]}
                    maxBarSize={24}
                  />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        {/* Grafik 2: Sebaran PAR Berdasarkan Hari (Senin - Jumat, AI–AR) */}
        <div className="bg-white rounded-2xl p-4 sm:p-5 border border-slate-200/90 space-y-3">
          <div>
            <h3 className="text-sm sm:text-base font-extrabold text-[#004d4d]">
              2. Sebaran PAR Berdasarkan Hari
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Perbandingan Client dan Outstanding (Rp) dari Senin hingga Jumat
            </p>
          </div>
          <div className="w-full h-[290px]">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart
                data={dayChartData}
                margin={{ top: 10, right: 10, left: 0, bottom: 8 }}
                barGap={6}
              >
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                <XAxis
                  dataKey="label"
                  interval={0}
                  tick={{ fontSize: 11, fill: '#334155', fontWeight: 600 }}
                  axisLine={{ stroke: '#cbd5e1' }}
                  tickLine={false}
                />
                <YAxis
                  yAxisId="client"
                  width={42}
                  allowDecimals={false}
                  tick={{ fontSize: 10, fill: '#004d4d', fontWeight: 600 }}
                  axisLine={false}
                  tickLine={false}
                />
                <YAxis
                  yAxisId="os"
                  orientation="right"
                  width={62}
                  tickFormatter={formatCompactRupiahAxis}
                  tick={{ fontSize: 10, fill: '#dc2626', fontWeight: 600 }}
                  axisLine={false}
                  tickLine={false}
                />
                <Tooltip content={<DualMetricTooltip />} />
                <Legend wrapperStyle={{ fontSize: '11px', paddingTop: '4px' }} />
                <Bar
                  yAxisId="client"
                  dataKey="client"
                  name="Client"
                  fill="#004d4d"
                  radius={[4, 4, 0, 0]}
                  maxBarSize={28}
                />
                <Bar
                  yAxisId="os"
                  dataKey="outstanding"
                  name="Outstanding (Rp)"
                  fill="#dc2626"
                  radius={[4, 4, 0, 0]}
                  maxBarSize={28}
                />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>

        {/* Grafik 3: Kategori Top-Up / Reguler (AS–AX, Total AY–AZ) */}
        <div className="bg-white rounded-2xl p-4 sm:p-5 border border-slate-200/90 space-y-3">
          <div>
            <h3 className="text-sm sm:text-base font-extrabold text-[#004d4d]">
              3. Kategori Top-Up / Reguler
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Perbandingan Client dan Outstanding (Rp) antara Khusus, Non Top-Up, dan Reguler
            </p>
          </div>
          <div className="w-full h-[290px]">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart
                data={loanTypeChartData}
                margin={{ top: 10, right: 10, left: 0, bottom: 8 }}
                barGap={8}
              >
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                <XAxis
                  dataKey="label"
                  interval={0}
                  tick={{ fontSize: 11, fill: '#334155', fontWeight: 600 }}
                  axisLine={{ stroke: '#cbd5e1' }}
                  tickLine={false}
                />
                <YAxis
                  yAxisId="client"
                  width={42}
                  allowDecimals={false}
                  tick={{ fontSize: 10, fill: '#004d4d', fontWeight: 600 }}
                  axisLine={false}
                  tickLine={false}
                />
                <YAxis
                  yAxisId="os"
                  orientation="right"
                  width={62}
                  tickFormatter={formatCompactRupiahAxis}
                  tick={{ fontSize: 10, fill: '#ea580c', fontWeight: 600 }}
                  axisLine={false}
                  tickLine={false}
                />
                <Tooltip content={<DualMetricTooltip />} />
                <Legend wrapperStyle={{ fontSize: '11px', paddingTop: '4px' }} />
                <Bar
                  yAxisId="client"
                  dataKey="client"
                  name="Client"
                  fill="#004d4d"
                  radius={[4, 4, 0, 0]}
                  maxBarSize={36}
                />
                <Bar
                  yAxisId="os"
                  dataKey="outstanding"
                  name="Outstanding (Rp)"
                  fill="#ea580c"
                  radius={[4, 4, 0, 0]}
                  maxBarSize={36}
                />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>

        {/* Grafik 4: Sebaran PAR per Produk Pinjaman (BA–BL) */}
        <div className="bg-white rounded-2xl p-4 sm:p-5 border border-slate-200/90 space-y-3">
          <div>
            <h3 className="text-sm sm:text-base font-extrabold text-[#004d4d]">
              4. Sebaran PAR per Produk Pinjaman
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Perbandingan Client dan Outstanding (Rp) per produk pinjaman (P.Umum s/d P.Sanitasi)
            </p>
          </div>
          <div className="w-full overflow-x-auto pb-1">
            <div className="min-w-[460px] h-[290px]">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={productChartData}
                  margin={{ top: 10, right: 10, left: 0, bottom: 18 }}
                  barGap={5}
                >
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                  <XAxis
                    dataKey="label"
                    interval={0}
                    angle={-12}
                    textAnchor="end"
                    height={48}
                    tick={{ fontSize: 10, fill: '#334155', fontWeight: 600 }}
                    axisLine={{ stroke: '#cbd5e1' }}
                    tickLine={false}
                  />
                  <YAxis
                    yAxisId="client"
                    width={42}
                    allowDecimals={false}
                    tick={{ fontSize: 10, fill: '#004d4d', fontWeight: 600 }}
                    axisLine={false}
                    tickLine={false}
                  />
                  <YAxis
                    yAxisId="os"
                    orientation="right"
                    width={62}
                    tickFormatter={formatCompactRupiahAxis}
                    tick={{ fontSize: 10, fill: '#ea580c', fontWeight: 600 }}
                    axisLine={false}
                    tickLine={false}
                  />
                  <Tooltip content={<DualMetricTooltip />} />
                  <Legend wrapperStyle={{ fontSize: '11px', paddingTop: '4px' }} />
                  <Bar
                    yAxisId="client"
                    dataKey="client"
                    name="Client"
                    fill="#004d4d"
                    radius={[4, 4, 0, 0]}
                    maxBarSize={26}
                  />
                  <Bar
                    yAxisId="os"
                    dataKey="outstanding"
                    name="Outstanding (Rp)"
                    fill="#ea580c"
                    radius={[4, 4, 0, 0]}
                    maxBarSize={26}
                  />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        {/* Grafik 5: Efektivitas Setoran PAR Minggu Ke-1 s/d 5 per Staf (F–O) */}
        <div className="bg-white rounded-2xl p-4 sm:p-5 border border-slate-200/90 space-y-3 xl:col-span-2">
          <div>
            <h3 className="text-sm sm:text-base font-extrabold text-[#004d4d]">
              5. Efektivitas Setoran PAR Minggu Ke-1 s/d 5 per Staf
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              {effectiveSelectedStaff === 'ALL'
                ? 'Perbandingan total frekuensi Setor vs Tab (Minggu Ke-1 s/d 5) masing-masing staf'
                : `Rincian frekuensi Setor vs Tab Minggu Ke-1 s/d 5 untuk ${effectiveSelectedStaff}`}
            </p>
          </div>
          <div className="w-full overflow-x-auto pb-1">
            <div
              style={{
                minWidth:
                  tahapChartData.length > 6
                    ? `${tahapChartData.length * 76}px`
                    : '100%',
                height: 290,
              }}
            >
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={tahapChartData}
                  margin={{ top: 10, right: 12, left: 0, bottom: 14 }}
                  barGap={5}
                >
                  <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                  <XAxis
                    dataKey="label"
                    interval={0}
                    tick={{ fontSize: 10, fill: '#334155', fontWeight: 600 }}
                    axisLine={{ stroke: '#cbd5e1' }}
                    tickLine={false}
                  />
                  <YAxis
                    width={42}
                    allowDecimals={false}
                    tick={{ fontSize: 10, fill: '#475569', fontWeight: 600 }}
                    axisLine={false}
                    tickLine={false}
                  />
                  <Tooltip content={<TahapTooltip />} />
                  <Legend wrapperStyle={{ fontSize: '11px', paddingTop: '4px' }} />
                  <Bar
                    dataKey="setor"
                    name="Setor (Minggu Ke-1 s/d 5)"
                    fill="#004d4d"
                    radius={[4, 4, 0, 0]}
                    maxBarSize={28}
                  />
                  <Bar
                    dataKey="tab"
                    name="Tab (Minggu Ke-1 s/d 5)"
                    fill="#f97316"
                    radius={[4, 4, 0, 0]}
                    maxBarSize={28}
                  />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>
      </div>

      {/* Tabel Ringkasan Detail PAR (Sumber Baku Sheet CTAP A–BL) */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/90 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-sm sm:text-base font-extrabold text-[#004d4d]">
              Tabel Ringkasan Detail PAR ({tableFilteredRows.length} Staf)
            </h3>
          </div>

          <div className="flex flex-wrap items-center gap-2 w-full sm:w-auto">
            {!lockedStaffMode && (
              <div className="relative flex-1 sm:w-52">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={tableSearch}
                  onChange={(e) => setTableSearch(e.target.value)}
                  placeholder="Cari nama staf..."
                  className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-[#004d4d] outline-none min-h-[38px]"
                />
              </div>
            )}
            <div className="inline-flex items-center rounded-xl border border-slate-200 bg-slate-50 overflow-hidden shrink-0">
              <button
                type="button"
                onClick={() =>
                  parTableScrollRef.current?.scrollBy({
                    left: -260,
                    behavior: 'smooth',
                  })
                }
                className="px-2.5 py-2 text-slate-700 hover:bg-teal-100 hover:text-[#004d4d] transition-colors cursor-pointer"
                aria-label="Geser tabel Detail PAR ke kiri"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <span className="text-[11px] font-semibold text-slate-500 px-1.5 select-none">
                Geser
              </span>
              <button
                type="button"
                onClick={() =>
                  parTableScrollRef.current?.scrollBy({
                    left: 260,
                    behavior: 'smooth',
                  })
                }
                className="px-2.5 py-2 text-slate-700 hover:bg-teal-100 hover:text-[#004d4d] transition-colors cursor-pointer"
                aria-label="Geser tabel Detail PAR ke kanan"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          </div>
        </div>

        <TableFullscreenWrapper
          title="Rekap PAR Bulanan per Staf"
          subtitle={`${tableFilteredRows.length} staf · Kolom No & Nama Staf terkunci`}
          scrollRef={parTableScrollRef}
          maxHeightClass="max-h-[540px]"
          tableId="par_rekap_bulanan"
          defaultSheet="CTAP"
          defaultStartCol="A"
          defaultEndCol="BL"
          defaultHeaderRow={1}
          defaultDataStartRow={3}
          builtinColumns={[
            { key: 'no', defaultLabel: 'No', lockMapping: true },
            { key: 'namaStaf', defaultLabel: 'Nama Staf', lockMapping: true },
            { key: 'rekPar', defaultLabel: 'Rek PAR', lockMapping: true },
            { key: 'agtPar', defaultLabel: 'Agt PAR', lockMapping: true },
          ]}
        >
          <table className="w-max min-w-full text-left border-collapse text-xs sm:text-[13px]">
            <thead className="bg-[#004d4d] text-white sticky top-0 z-20">
              {/* Baris Header Grup */}
              <tr className="border-b border-teal-700/80 text-[11px] sm:text-xs">
                <th
                  rowSpan={2}
                  className="py-2.5 px-2 text-center font-bold sticky left-0 z-30 bg-[#004d4d] border-r border-teal-700/70 w-[48px] min-w-[48px] max-w-[48px]"
                >
                  {getCustomHeader('par_rekap_bulanan', 'no', 'No')}
                </th>
                <th
                  rowSpan={2}
                  className="py-2.5 px-3.5 text-center font-bold sticky left-[48px] z-30 bg-[#004d4d] border-r border-teal-700/80 min-w-[168px] sticky-col-shadow-dark"
                >
                  {getCustomHeader('par_rekap_bulanan', 'namaStaf', 'Nama Staf')}
                </th>
                <th rowSpan={2} className="py-2.5 px-3.5 text-center font-bold border-r border-teal-700/70 min-w-[92px]">
                  {getCustomHeader('par_rekap_bulanan', 'rekPar', 'Rek PAR')}
                </th>
                <th rowSpan={2} className="py-2.5 px-3.5 text-center font-bold border-r border-teal-700/70 min-w-[92px]">
                  {getCustomHeader('par_rekap_bulanan', 'agtPar', 'Agt PAR')}
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Minggu Ke-1
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Minggu Ke-2
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Minggu Ke-3
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Minggu Ke-4
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Minggu Ke-5
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Tidak Bergerak
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Belum Ketutup Tunggakan
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Tidak Full / Nabung
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70 bg-rose-900/40">
                  Belum Bayar
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Sulit Ketemu
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Belum Tau
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70 bg-rose-900/40">
                  Kabur / Pindah
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70 bg-orange-800/50">
                  PAR Baru
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70 bg-[#003838]">
                  Total Status PAR
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Senin
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Selasa
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Rabu
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Kamis
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Jumat
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Khusus
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Non Top-Up
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  Reguler
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70 bg-[#003838]">
                  Total Top-Up / Reguler
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  P.Umum
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  P.Mikro Bisnis
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  P.Arta
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  P.Renovasi
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold border-r border-teal-700/70">
                  PPD
                </th>
                <th colSpan={2} className="py-2 px-2.5 text-center font-bold">
                  P.Sanitasi
                </th>
              </tr>

              {/* Baris Subheader */}
              <tr className="bg-[#003f3f] text-[10px] sm:text-[11px] text-teal-100">
                {/* Tahap 1 - 5 */}
                <th className="py-2 px-3 text-center font-semibold min-w-[74px]">Setor</th>
                <th className="py-2 px-3 text-center font-semibold border-r border-teal-700/70 min-w-[74px]">Tab</th>
                <th className="py-2 px-3 text-center font-semibold min-w-[74px]">Setor</th>
                <th className="py-2 px-3 text-center font-semibold border-r border-teal-700/70 min-w-[74px]">Tab</th>
                <th className="py-2 px-3 text-center font-semibold min-w-[74px]">Setor</th>
                <th className="py-2 px-3 text-center font-semibold border-r border-teal-700/70 min-w-[74px]">Tab</th>
                <th className="py-2 px-3 text-center font-semibold min-w-[74px]">Setor</th>
                <th className="py-2 px-3 text-center font-semibold border-r border-teal-700/70 min-w-[74px]">Tab</th>
                <th className="py-2 px-3 text-center font-semibold min-w-[74px]">Setor</th>
                <th className="py-2 px-3 text-center font-semibold border-r border-teal-700/70 min-w-[74px]">Tab</th>

                {/* 9 Status (P–AG) + 5 Hari (AI–AR) + 4 Top-Up/Reguler (AS–AZ) + 6 Produk (BA–BL) = 24 pairs */}
                {Array.from({ length: 24 }).map((_, idx) => (
                  <th
                    key={`pair-h-${idx}`}
                    colSpan={2}
                    className="p-0"
                  >
                    <div className="grid grid-cols-[76px_162px] border-r border-teal-700/70">
                      <span className="py-2 px-2.5 text-center font-semibold">Client</span>
                      <span className="py-2 px-3 text-center font-semibold">Outstanding</span>
                    </div>
                  </th>
                ))}
              </tr>
            </thead>

            <tbody className="divide-y divide-slate-100 text-slate-800">
              {tableFilteredRows.length === 0 ? (
                <tr>
                  <td colSpan={62} className="py-8 text-center text-slate-400">
                    Tidak ada nama staf yang cocok dengan pencarian &quot;{tableSearch}&quot;.
                  </td>
                </tr>
              ) : (
                tableFilteredRows.map((row) => (
                  <tr key={row.rowKey} className="group hover:bg-teal-50/40 transition-colors">
                    <td className="py-3 px-2 text-center text-xs sm:text-[13px] font-semibold tabular-nums text-slate-500 sticky left-0 z-10 bg-white group-hover:bg-teal-50 border-r border-slate-100 w-[48px] min-w-[48px] max-w-[48px]">
                      {row.no}
                    </td>
                    <td className="py-3 px-3.5 text-center text-xs sm:text-[13px] font-bold text-slate-900 sticky left-[48px] z-10 bg-white group-hover:bg-teal-50 border-r border-slate-200 whitespace-nowrap sticky-col-shadow">
                      {row.namaStaf}
                    </td>
                    <td className="py-3 px-3.5 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-slate-900 whitespace-nowrap">
                      {formatNumberID(row.jmlRekeningPar)}
                    </td>
                    <td className="py-3 px-3.5 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-slate-900 border-r border-slate-100 whitespace-nowrap">
                      {formatNumberID(row.jmlAnggotaPar)}
                    </td>

                    {/* Tahap 1 - 5 */}
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] text-[#004d4d] font-bold whitespace-nowrap">
                      {formatNumberID(row.tahap1Setor)}
                    </td>
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-orange-600 border-r border-slate-100 whitespace-nowrap">
                      {formatNumberID(row.tahap1Tab)}
                    </td>
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] text-[#004d4d] font-bold whitespace-nowrap">
                      {formatNumberID(row.tahap2Setor)}
                    </td>
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-orange-600 border-r border-slate-100 whitespace-nowrap">
                      {formatNumberID(row.tahap2Tab)}
                    </td>
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] text-[#004d4d] font-bold whitespace-nowrap">
                      {formatNumberID(row.tahap3Setor)}
                    </td>
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-orange-600 border-r border-slate-100 whitespace-nowrap">
                      {formatNumberID(row.tahap3Tab)}
                    </td>
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] text-[#004d4d] font-bold whitespace-nowrap">
                      {formatNumberID(row.tahap4Setor)}
                    </td>
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-orange-600 border-r border-slate-100 whitespace-nowrap">
                      {formatNumberID(row.tahap4Tab)}
                    </td>
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] text-[#004d4d] font-bold whitespace-nowrap">
                      {formatNumberID(row.tahap5Setor)}
                    </td>
                    <td className="py-3 px-3 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-orange-600 border-r border-slate-100 whitespace-nowrap">
                      {formatNumberID(row.tahap5Tab)}
                    </td>

                    {/* 24 pasangan Client & Outstanding (P–AG, AI–AR, AS–AZ, BA–BL) */}
                    {[
                      [row.tidakBergerakClient, row.tidakBergerakOs, false],
                      [row.belumKetutupClient, row.belumKetutupOs, false],
                      [row.tidakFullClient, row.tidakFullOs, false],
                      [row.belumBayarClient, row.belumBayarOs, true],
                      [row.sulitKetemuClient, row.sulitKetemuOs, false],
                      [row.belumTauClient, row.belumTauOs, false],
                      [row.kaburPindahClient, row.kaburPindahOs, true],
                      [row.baruClient, row.baruOs, true],
                      [row.totalStatusClient, row.totalStatusOs, true],
                      [row.seninClient, row.seninOs, false],
                      [row.selasaClient, row.selasaOs, false],
                      [row.rabuClient, row.rabuOs, false],
                      [row.kamisClient, row.kamisOs, false],
                      [row.jumatClient, row.jumatOs, false],
                      [row.khususClient, row.khususOs, false],
                      [row.nonTopUpClient, row.nonTopUpOs, false],
                      [row.regulerClient, row.regulerOs, false],
                      [row.totalJenisClient, row.totalJenisOs, true],
                      [row.pUmumClient, row.pUmumOs, false],
                      [row.pMikroBisnisClient, row.pMikroBisnisOs, false],
                      [row.pArtaClient, row.pArtaOs, false],
                      [row.pRenovasiClient, row.pRenovasiOs, false],
                      [row.ppdClient, row.ppdOs, false],
                      [row.pSanitasiClient, row.pSanitasiOs, false],
                    ].map(([clientVal, osVal, highlight], pairIdx) => (
                      <td key={`cell-pair-${pairIdx}`} colSpan={2} className="p-0">
                        <div className="grid grid-cols-[76px_162px] border-r border-slate-100">
                          <span className="py-3 px-2.5 text-center text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-slate-900 whitespace-nowrap">
                            {formatNumberID(clientVal as number)}
                          </span>
                          <span
                            className={`py-3 px-3 text-right text-[15px] sm:text-base tabular-nums tracking-[-0.015em] whitespace-nowrap ${
                              highlight && (osVal as number) > 0
                                ? 'text-rose-600 font-extrabold'
                                : 'text-slate-900 font-bold'
                            }`}
                          >
                            {formatRupiah(osVal as number)}
                          </span>
                        </div>
                      </td>
                    ))}
                  </tr>
                ))
              )}
            </tbody>

            {tableFilteredRows.length > 0 && (
              <tfoot className="bg-[#003838] text-white font-extrabold border-t-2 border-teal-500 sticky bottom-0 z-20">
                <tr>
                  <td className="py-3 px-2 text-center sticky left-0 z-30 bg-[#003838] border-r border-teal-700/70 w-[48px] min-w-[48px] max-w-[48px]">
                    —
                  </td>
                  <td className="py-3 px-3.5 text-center text-xs sm:text-[13px] sticky left-[48px] z-30 bg-[#003838] border-r border-teal-700/80 whitespace-nowrap sticky-col-shadow-dark">
                    TOTAL ({tableFilteredRows.length} Staf)
                  </td>
                  <td className="py-3 px-3.5 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                    {formatNumberID(tableTotals.jmlRekeningPar)}
                  </td>
                  <td className="py-3 px-3.5 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] border-r border-teal-700/70 whitespace-nowrap">
                    {formatNumberID(tableTotals.jmlAnggotaPar)}
                  </td>

                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap1Setor)}
                  </td>
                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] text-orange-300 border-r border-teal-700/70 whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap1Tab)}
                  </td>
                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap2Setor)}
                  </td>
                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] text-orange-300 border-r border-teal-700/70 whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap2Tab)}
                  </td>
                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap3Setor)}
                  </td>
                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] text-orange-300 border-r border-teal-700/70 whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap3Tab)}
                  </td>
                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap4Setor)}
                  </td>
                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] text-orange-300 border-r border-teal-700/70 whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap4Tab)}
                  </td>
                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap5Setor)}
                  </td>
                  <td className="py-3 px-3 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] text-orange-300 border-r border-teal-700/70 whitespace-nowrap">
                    {formatNumberID(tableTotals.tahap5Tab)}
                  </td>

                  {[
                    [tableTotals.tidakBergerakClient, tableTotals.tidakBergerakOs],
                    [tableTotals.belumKetutupClient, tableTotals.belumKetutupOs],
                    [tableTotals.tidakFullClient, tableTotals.tidakFullOs],
                    [tableTotals.belumBayarClient, tableTotals.belumBayarOs],
                    [tableTotals.sulitKetemuClient, tableTotals.sulitKetemuOs],
                    [tableTotals.belumTauClient, tableTotals.belumTauOs],
                    [tableTotals.kaburPindahClient, tableTotals.kaburPindahOs],
                    [tableTotals.baruClient, tableTotals.baruOs],
                    [tableTotals.totalStatusClient, tableTotals.totalStatusOs],
                    [tableTotals.seninClient, tableTotals.seninOs],
                    [tableTotals.selasaClient, tableTotals.selasaOs],
                    [tableTotals.rabuClient, tableTotals.rabuOs],
                    [tableTotals.kamisClient, tableTotals.kamisOs],
                    [tableTotals.jumatClient, tableTotals.jumatOs],
                    [tableTotals.khususClient, tableTotals.khususOs],
                    [tableTotals.nonTopUpClient, tableTotals.nonTopUpOs],
                    [tableTotals.regulerClient, tableTotals.regulerOs],
                    [tableTotals.totalJenisClient, tableTotals.totalJenisOs],
                    [tableTotals.pUmumClient, tableTotals.pUmumOs],
                    [tableTotals.pMikroBisnisClient, tableTotals.pMikroBisnisOs],
                    [tableTotals.pArtaClient, tableTotals.pArtaOs],
                    [tableTotals.pRenovasiClient, tableTotals.pRenovasiOs],
                    [tableTotals.ppdClient, tableTotals.ppdOs],
                    [tableTotals.pSanitasiClient, tableTotals.pSanitasiOs],
                  ].map(([totClient, totOs], pairIdx) => (
                    <td key={`tot-pair-${pairIdx}`} colSpan={2} className="p-0">
                      <div className="grid grid-cols-[76px_162px] border-r border-teal-700/70">
                        <span className="py-3 px-2.5 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                          {formatNumberID(totClient)}
                        </span>
                        <span className="py-3 px-3 text-right text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap text-orange-200">
                          {formatRupiah(totOs)}
                        </span>
                      </div>
                    </td>
                  ))}
                </tr>
              </tfoot>
            )}
          </table>
        </TableFullscreenWrapper>
      </div>
    </div>
  );
}

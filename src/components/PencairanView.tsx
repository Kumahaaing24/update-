import { Fragment, useMemo, useState } from 'react';
import {
  Banknote,
  Calendar,
  CheckCircle2,
  Coins,
  Search,
  Wallet,
  X,
} from 'lucide-react';
import type {
  ExcelSheetsMap,
  PencairanColumnsConfig,
  PencairanFilter,
  UserProfile,
} from '../types/branch';
import {
  createGlobalStaffSessionFilter,
  DEFAULT_PENCAIRAN_COLUMNS,
  getPencairanRowFields,
  getSheetRowsCaseInsensitive,
  isSummaryRow,
  sanitizePencairanColumns,
} from '../utils/excelParser';
import {
  formatCtrLabel,
  formatIsoDateToDisplayLabel,
  formatNumberID,
  formatRupiah,
  formatTwoLineDateSearchText,
  getExcelDateMonthWeek,
  isExcelDateMatchingIso,
  parseNumericValue,
} from '../utils/formatters';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { TableFullscreenWrapper } from './TableFullscreenWrapper';
import { TwoLineDateCell } from './TwoLineDateCell';

interface PencairanViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  canEditColumns?: boolean;
  pencairanColumns?: PencairanColumnsConfig;
  onApplyPencairanColumns?: (next: PencairanColumnsConfig) => void;
  onResetPencairanColumns?: () => void;
}

interface MappedPencairanRow {
  center: string;
  namaAnggota: string;
  jenisPinjaman: string;
  jenisTopUp: string;
  statusPinjaman: string;
  namaStaf: string;
  jangkaWaktu: string;
  rawTglCair: unknown;
  tglCairSearch: string;
  jmlPencairan: number;
  osPokok: number;
  netDisburse: number;
  poin: string;
  isBatalRealisasi: boolean;
  weekLabel: string;
  weekOrder: number;
}

function parseWeekOrder(label: string): number {
  const m = label.match(/(\d+)/);
  if (m) return parseInt(m[1], 10);
  return 999;
}

function formatPoinTotal(rows: MappedPencairanRow[]): string {
  let sum = 0;
  let hasNumeric = false;
  for (const r of rows) {
    const clean = r.poin.replace(/\s+/g, '').replace(',', '.');
    if (clean && clean !== '-' && /^-?\d+(\.\d+)?$/.test(clean)) {
      hasNumeric = true;
      sum += parseFloat(clean);
    }
  }
  if (!hasNumeric) return '—';
  return Number.isInteger(sum) ? formatNumberID(sum, 0) : formatNumberID(sum, 2);
}

function extractJwNumber(raw: string): string | null {
  const clean = String(raw || '').trim();
  if (!clean || clean === '-' || clean === '—') return null;
  const stripped = clean.replace(/\s*(?:minggu|mgg|mg)\.?$/i, '').trim();
  return stripped || null;
}

export function PencairanView({
  sheets,
  profile,
  pencairanColumns,
  onApplyPencairanColumns,
  onResetPencairanColumns,
}: PencairanViewProps) {
  const [filterType, setFilterType] = useState<PencairanFilter>('ALL');
  const [selectedDateIso, setSelectedDateIso] = useState<string>('');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const selectedDateLabel = useMemo(
    () => (selectedDateIso ? formatIsoDateToDisplayLabel(selectedDateIso) : ''),
    [selectedDateIso]
  );
  const { getCustomHeader } = useTableCustomization();
  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const staffFilterName = sessionFilter.isStaffRestricted
    ? sessionFilter.displayName
    : null;

  const effectiveCols = useMemo(
    () => sanitizePencairanColumns(pencairanColumns),
    [pencairanColumns]
  );

  const mappedRows = useMemo<MappedPencairanRow[]>(() => {
    const rawRows = getSheetRowsCaseInsensitive(
      sheets,
      'DETAIL PENCAIRAN dan TPK'
    );
    let currentSheetWeek: string | null = null;
    const out: MappedPencairanRow[] = [];

    for (const r of rawRows) {
      const rawCols = Array.isArray(r._cols) ? r._cols : [];
      const rowJoined = rawCols
        .slice(0, 12)
        .map((v) => String(v ?? '').trim())
        .join(' ');
      const weekMarkerMatch = rowJoined.match(/\bMINGGU\s*(?:KE)?[-\s]*(\d+)\b/i);

      const {
        center,
        namaAnggota,
        jenisPinjaman,
        jenisTopUp,
        statusPinjaman,
        namaStaf,
        jangkaWaktu,
        rawTglCair,
        rawJumlahPencairan,
        rawOutstandingPokok,
        rawNetDisburse,
        poin,
      } = getPencairanRowFields(r, effectiveCols);

      const jmlPencairan = parseNumericValue(rawJumlahPencairan);
      const osPokok = parseNumericValue(rawOutstandingPokok);
      const isBatalRealisasi =
        statusPinjaman.toLowerCase() === 'batal realisasi';
      const netDisburse = isBatalRealisasi
        ? 0
        : parseNumericValue(rawNetDisburse);

      const isSectionMarkerRow =
        Boolean(weekMarkerMatch) &&
        (namaAnggota === '' ||
          /\bMINGGU\s*(?:KE)?[-\s]*\d+\b/i.test(namaAnggota) ||
          (jmlPencairan === 0 && osPokok === 0 && netDisburse === 0));

      if (isSectionMarkerRow && weekMarkerMatch) {
        currentSheetWeek = `Minggu Ke-${weekMarkerMatch[1]}`;
        continue;
      }

      if (
        isSummaryRow(namaAnggota) ||
        !sessionFilter.matches(namaStaf)
      ) {
        continue;
      }

      let weekLabel = currentSheetWeek || '';
      if (!weekLabel) {
        const weekNum = getExcelDateMonthWeek(rawTglCair);
        weekLabel = weekNum ? `Minggu Ke-${weekNum}` : 'Lainnya';
      }

      out.push({
        center,
        namaAnggota,
        jenisPinjaman,
        jenisTopUp,
        statusPinjaman,
        namaStaf,
        jangkaWaktu,
        rawTglCair,
        tglCairSearch: formatTwoLineDateSearchText(rawTglCair),
        jmlPencairan,
        osPokok,
        netDisburse,
        poin,
        isBatalRealisasi,
        weekLabel,
        weekOrder: parseWeekOrder(weekLabel),
      });
    }

    return out;
  }, [sheets, sessionFilter, effectiveCols]);

  const filtered = useMemo(() => {
    const dateFiltered = selectedDateIso
      ? mappedRows.filter((item) =>
          isExcelDateMatchingIso(item.rawTglCair, selectedDateIso)
        )
      : mappedRows;

    const categoryFiltered = dateFiltered.filter((item) => {
      if (filterType === 'NON_UMUM') {
        const p = item.jenisPinjaman.toUpperCase();
        return p !== '' && p !== 'P.UMUM';
      }
      if (filterType === 'KHUSUS') {
        const k = item.jenisTopUp.toUpperCase();
        return k.includes('KHUSUS');
      }
      return true;
    });

    const q = searchQuery.trim().toLowerCase();
    if (!q) return categoryFiltered;
    return categoryFiltered.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.jenisPinjaman.toLowerCase().includes(q) ||
        item.jenisTopUp.toLowerCase().includes(q) ||
        item.statusPinjaman.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        formatCtrLabel(item.center).toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.jangkaWaktu.toLowerCase().includes(q) ||
        item.tglCairSearch.toLowerCase().includes(q) ||
        item.poin.toLowerCase().includes(q) ||
        item.weekLabel.toLowerCase().includes(q)
    );
  }, [mappedRows, selectedDateIso, filterType, searchQuery]);

  const groupedByWeek = useMemo(() => {
    const map = new Map<string, MappedPencairanRow[]>();
    for (const item of filtered) {
      const list = map.get(item.weekLabel);
      if (list) {
        list.push(item);
      } else {
        map.set(item.weekLabel, [item]);
      }
    }
    const groups = Array.from(map.entries()).map(([weekLabel, items]) => ({
      weekLabel,
      weekOrder: parseWeekOrder(weekLabel),
      items,
      sumJml: items.reduce((s, r) => s + r.jmlPencairan, 0),
      sumOs: items.reduce((s, r) => s + r.osPokok, 0),
      sumNet: items.reduce((s, r) => s + r.netDisburse, 0),
      poinTotal: formatPoinTotal(items),
    }));
    groups.sort((a, b) => a.weekOrder - b.weekOrder);
    return groups;
  }, [filtered]);

  const showWeekHeaders = useMemo(
    () => groupedByWeek.some((g) => g.weekLabel !== 'Lainnya'),
    [groupedByWeek]
  );

  const sumJmlPencairan = useMemo(
    () => filtered.reduce((s, r) => s + r.jmlPencairan, 0),
    [filtered]
  );
  const sumOsPokok = useMemo(
    () => filtered.reduce((s, r) => s + r.osPokok, 0),
    [filtered]
  );
  const sumNetDisburse = useMemo(
    () => filtered.reduce((s, r) => s + r.netDisburse, 0),
    [filtered]
  );
  const sumPoinLabel = useMemo(() => formatPoinTotal(filtered), [filtered]);

  const labelMap: Record<PencairanFilter, string> = {
    ALL: 'Semua',
    NON_UMUM: 'Non Umum',
    KHUSUS: 'Khusus',
  };

  return (
    <section className="animate-view space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div className="w-full sm:w-auto space-y-0.5">
          <div className="flex items-center justify-between gap-2 sm:justify-start sm:gap-3">
            <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
              Detail Pencairan
            </h1>
            {selectedDateIso ? (
              <div className="inline-flex items-center gap-1 shrink-0">
                <div className="relative inline-flex items-center gap-1.5 text-xs font-medium px-3 py-1.5 rounded-full bg-[#0F5E5C] text-white border border-[#0F5E5C] shadow-xs hover:bg-[#0b4846] transition-colors whitespace-nowrap shrink-0 cursor-pointer">
                  <Calendar className="w-3.5 h-3.5 shrink-0" />
                  <span>{selectedDateLabel || selectedDateIso}</span>
                  <input
                    type="date"
                    value={selectedDateIso}
                    onChange={(e) => setSelectedDateIso(e.target.value)}
                    aria-label="Ubah tanggal pencairan"
                    className="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-10 [&::-webkit-calendar-picker-indicator]:absolute [&::-webkit-calendar-picker-indicator]:inset-0 [&::-webkit-calendar-picker-indicator]:w-full [&::-webkit-calendar-picker-indicator]:h-full [&::-webkit-calendar-picker-indicator]:opacity-0 [&::-webkit-calendar-picker-indicator]:cursor-pointer"
                  />
                </div>
                <button
                  type="button"
                  onClick={() => setSelectedDateIso('')}
                  aria-label="Reset filter tanggal"
                  title="Tampilkan semua tanggal"
                  className="relative z-20 inline-flex items-center justify-center w-7 h-7 rounded-full bg-[#0F5E5C] hover:bg-[#093e3c] text-white border border-[#0F5E5C] shadow-xs transition-colors shrink-0 cursor-pointer"
                >
                  <X className="w-3.5 h-3.5 shrink-0" />
                </button>
              </div>
            ) : (
              <div className="relative inline-flex items-center gap-1.5 text-xs font-medium px-3 py-1.5 rounded-full bg-white border border-slate-200 text-slate-600 hover:border-teal-300 hover:text-[#0F5E5C] transition-colors whitespace-nowrap shrink-0 cursor-pointer">
                <Calendar className="w-3.5 h-3.5 shrink-0" />
                <span>Pilih Tanggal</span>
                <input
                  type="date"
                  value={selectedDateIso}
                  onChange={(e) => setSelectedDateIso(e.target.value)}
                  aria-label="Pilih tanggal pencairan"
                  className="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-10 [&::-webkit-calendar-picker-indicator]:absolute [&::-webkit-calendar-picker-indicator]:inset-0 [&::-webkit-calendar-picker-indicator]:w-full [&::-webkit-calendar-picker-indicator]:h-full [&::-webkit-calendar-picker-indicator]:opacity-0 [&::-webkit-calendar-picker-indicator]:cursor-pointer"
                />
              </div>
            )}
          </div>
          {staffFilterName && (
            <p className="text-xs sm:text-sm text-slate-500">
              Realisasi pencairan atas nama {staffFilterName}
            </p>
          )}
        </div>

        <div className="inline-flex rounded-xl bg-slate-200/80 p-1 self-start">
          {(
            [
              { id: 'ALL', label: 'Semua' },
              { id: 'NON_UMUM', label: 'Non Umum' },
              { id: 'KHUSUS', label: 'Khusus' },
            ] as { id: PencairanFilter; label: string }[]
          ).map((f) => (
            <button
              key={f.id}
              type="button"
              onClick={() => setFilterType(f.id)}
              className={`px-3.5 py-1.5 rounded-lg text-xs font-bold transition-colors whitespace-nowrap cursor-pointer ${
                filterType === f.id
                  ? 'bg-[#0f5c63] text-white'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              {f.label}
            </button>
          ))}
        </div>
      </div>

      {/* 4 Summary KPI Cards */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        {/* Jumlah Realisasi */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-teal-600 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Jumlah Realisasi
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-teal-50 text-teal-600 flex items-center justify-center shrink-0">
              <CheckCircle2 className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-teal-700 leading-tight break-words">
              {formatNumberID(filtered.length)} Agt
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Total nasabah cair
            </div>
          </div>
        </div>

        {/* Total Jumlah Pencairan */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-sky-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Total Jumlah Pencairan
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-sky-50 text-sky-600 flex items-center justify-center shrink-0">
              <Coins className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-sm sm:text-lg lg:text-xl font-extrabold font-mono tabular-nums text-sky-700 leading-tight break-words">
              {formatRupiah(sumJmlPencairan)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Plafon bruto cair
            </div>
          </div>
        </div>

        {/* Total OS Pokok */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-amber-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Total OS Pokok
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-amber-50 text-amber-600 flex items-center justify-center shrink-0">
              <Wallet className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-sm sm:text-lg lg:text-xl font-extrabold font-mono tabular-nums text-amber-700 leading-tight break-words">
              {formatRupiah(sumOsPokok)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Potongan / pelunasan
            </div>
          </div>
        </div>

        {/* Total Net Disburse */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-emerald-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Total Net Disburse
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
              <Banknote className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-sm sm:text-lg lg:text-xl font-extrabold font-mono tabular-nums text-emerald-700 leading-tight break-words">
              {formatRupiah(sumNetDisburse)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Dana bersih diterima
            </div>
          </div>
        </div>
      </div>

      {/* Tabel Daftar Pencairan */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
            Daftar Pencairan — {labelMap[filterType]} ({filtered.length})
          </h2>
          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari anggota / CTR / staf..."
              className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none min-h-[38px]"
            />
          </div>
        </div>

        <TableFullscreenWrapper
          title="Rincian Pencairan & TPK"
          subtitle={`${filtered.length} anggota · Kolom pertama & judul terkunci`}
          maxHeightClass="max-h-[520px]"
          tableId="pencairan_daftar"
          defaultSheet="DETAIL PENCAIRAN DAN TPK"
          defaultStartCol="A"
          defaultEndCol="AO"
          builtinColumns={[
            { key: 'namaAnggota', defaultLabel: 'Nama Anggota', colLetter: effectiveCols.namaAnggota },
            { key: 'center', defaultLabel: 'Center (Kolom Excel)', colLetter: effectiveCols.center },
            { key: 'jenisPinjaman', defaultLabel: 'Jenis Pinjaman', colLetter: effectiveCols.jenisPinjaman },
            { key: 'statusPinjaman', defaultLabel: 'Status Pinjaman (Kolom Excel)', colLetter: effectiveCols.statusPinjaman },
            { key: 'namaStaf', defaultLabel: 'Nama Staf', colLetter: effectiveCols.namaStaf },
            { key: 'jangkaWaktu', defaultLabel: 'JW', colLetter: effectiveCols.jangkaWaktu },
            { key: 'tanggalCair', defaultLabel: 'Tanggal Cair', colLetter: effectiveCols.tanggalCair },
            { key: 'jumlahPencairan', defaultLabel: 'Jumlah Pencairan', colLetter: effectiveCols.jumlahPencairan },
            { key: 'outstandingPokok', defaultLabel: 'Outstanding Pokok', colLetter: effectiveCols.outstandingPokok },
            { key: 'netDisburse', defaultLabel: 'Net Disburse', colLetter: effectiveCols.netDisburse },
            { key: 'poin', defaultLabel: 'Poin', colLetter: effectiveCols.poin },
            { key: 'jenisTopUp', defaultLabel: 'Jenis Top Up (Filter)', colLetter: effectiveCols.jenisTopUp },
          ]}
          getSaveTableCustomizationExtraConfig={(entry) => {
            if (!entry.useRangeMode && entry.customMapping) {
              const m = entry.customMapping;
              const hasAnyChange = (
                Object.keys(DEFAULT_PENCAIRAN_COLUMNS) as (keyof PencairanColumnsConfig)[]
              ).some((k) => m[k] && m[k] !== effectiveCols[k]);
              if (hasAnyChange) {
                return {
                  pencairanColumns: sanitizePencairanColumns({
                    ...effectiveCols,
                    ...(m.center ? { center: m.center } : {}),
                    ...(m.namaAnggota ? { namaAnggota: m.namaAnggota } : {}),
                    ...(m.jenisPinjaman ? { jenisPinjaman: m.jenisPinjaman } : {}),
                    ...(m.jenisTopUp ? { jenisTopUp: m.jenisTopUp } : {}),
                    ...(m.statusPinjaman ? { statusPinjaman: m.statusPinjaman } : {}),
                    ...(m.namaStaf ? { namaStaf: m.namaStaf } : {}),
                    ...(m.jangkaWaktu ? { jangkaWaktu: m.jangkaWaktu } : {}),
                    ...(m.tanggalCair ? { tanggalCair: m.tanggalCair } : {}),
                    ...(m.jumlahPencairan ? { jumlahPencairan: m.jumlahPencairan } : {}),
                    ...(m.outstandingPokok ? { outstandingPokok: m.outstandingPokok } : {}),
                    ...(m.netDisburse ? { netDisburse: m.netDisburse } : {}),
                    ...(m.poin ? { poin: m.poin } : {}),
                  }),
                };
              }
            }
            return undefined;
          }}
          getResetTableCustomizationExtraConfig={() => ({
            pencairanColumns: { ...DEFAULT_PENCAIRAN_COLUMNS },
          })}
        >
          <table className="w-full min-w-[780px] text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              <tr>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap sticky left-0 z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark min-w-[140px] max-w-[210px]">
                  {getCustomHeader('pencairan_daftar', 'namaAnggota', 'Nama Anggota')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'jenisPinjaman', 'Jenis Pinjaman')}
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="py-2.5 px-2 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'jangkaWaktu', 'JW')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'tanggalCair', 'Tanggal Cair')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'jumlahPencairan', 'Jumlah Pencairan')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'outstandingPokok', 'Outstanding Pokok')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'netDisburse', 'Net Disburse')}
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center w-14 whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'poin', 'Poin')}
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filtered.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-10 text-center text-slate-400">
                    {selectedDateIso ? (
                      <div className="flex flex-col items-center justify-center gap-2.5 px-4">
                        <p className="text-xs sm:text-sm text-slate-500 font-medium">
                          Data pencairan untuk tanggal{' '}
                          <strong className="text-slate-700">
                            {selectedDateLabel || selectedDateIso}
                          </strong>{' '}
                          belum tersedia / belum ada.
                        </p>
                        <button
                          type="button"
                          onClick={() => setSelectedDateIso('')}
                          className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full bg-teal-50 hover:bg-teal-100 text-[#0F5E5C] border border-teal-200 text-xs font-bold transition-colors cursor-pointer"
                        >
                          Tampilkan Semua Tanggal
                        </button>
                      </div>
                    ) : (
                      'Tidak ada data pencairan pada kategori ini.'
                    )}
                  </td>
                </tr>
              ) : (
                groupedByWeek.map((group) => (
                  <Fragment key={group.weekLabel}>
                    {showWeekHeaders && (
                      <tr className="bg-teal-50 border-y border-teal-100/90 text-[11px] font-bold text-[#0f5c63]">
                        <td colSpan={5} className="py-2 px-2.5">
                          <span className="sticky left-2.5 inline-flex items-center">
                            <span>{group.weekLabel}</span>
                            <span className="text-slate-500 font-semibold ml-2 tabular-nums">
                              · {group.items.length} Anggota
                            </span>
                          </span>
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                          {formatRupiah(group.sumJml)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono tabular-nums text-amber-800 whitespace-nowrap">
                          {formatRupiah(group.sumOs)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono tabular-nums text-[#0f5c63] whitespace-nowrap">
                          {formatRupiah(group.sumNet)}
                        </td>
                        <td className="py-2 px-2.5 text-center font-mono tabular-nums whitespace-nowrap">
                          {group.poinTotal}
                        </td>
                      </tr>
                    )}
                    {group.items.map((item, idx) => {
                      const jwNum = extractJwNumber(item.jangkaWaktu);
                      return (
                        <tr
                          key={`${group.weekLabel}_${item.center}_${item.namaAnggota}_${idx}`}
                          className="group hover:bg-teal-50/40 transition-colors"
                        >
                          <td className="py-2 px-2.5 sticky left-0 z-10 bg-white group-hover:bg-teal-50 border-r border-slate-200/80 sticky-col-shadow min-w-[140px] max-w-[210px] whitespace-normal break-words leading-snug">
                            <div className="font-bold text-slate-900">
                              {item.namaAnggota}
                            </div>
                            <div className="text-[11px] font-mono font-medium text-slate-500 mt-0.5">
                              {formatCtrLabel(item.center)}
                            </div>
                          </td>
                          <td className="py-2 px-2.5 text-slate-700 font-medium whitespace-nowrap">
                            <div className="leading-snug font-semibold text-slate-800">
                              {item.jenisPinjaman || '-'}
                            </div>
                            {item.jenisTopUp ? (
                              <div className="text-[11px] text-slate-500 font-normal leading-snug">
                                {item.jenisTopUp}
                              </div>
                            ) : null}
                          </td>
                          <td className="py-2 px-2.5 text-slate-700 font-medium whitespace-nowrap">
                            {item.namaStaf}
                          </td>
                          <td className="py-2 px-2 text-center whitespace-nowrap">
                            {jwNum ? (
                              <span className="inline-flex items-baseline gap-0.5">
                                <span className="font-mono font-bold tabular-nums text-slate-800">
                                  {jwNum}
                                </span>
                                <span className="text-[10px] font-medium text-slate-400">
                                  mg
                                </span>
                              </span>
                            ) : (
                              <span className="text-slate-400">-</span>
                            )}
                          </td>
                          <td className="py-2 px-2.5 text-center whitespace-nowrap">
                            <TwoLineDateCell value={item.rawTglCair} />
                          </td>
                          <td className="py-2 px-2.5 text-right whitespace-nowrap">
                            <div className="font-mono tabular-nums font-bold text-slate-900 leading-snug">
                              {formatRupiah(item.jmlPencairan)}
                            </div>
                            <div
                              className={`text-[11px] leading-snug mt-0.5 ${
                                item.isBatalRealisasi
                                  ? 'text-rose-600 font-bold'
                                  : 'text-slate-500 font-medium'
                              }`}
                            >
                              {item.statusPinjaman || '-'}
                            </div>
                          </td>
                          <td className="py-2 px-2.5 text-right font-mono tabular-nums font-semibold text-amber-700 whitespace-nowrap">
                            {formatRupiah(item.osPokok)}
                          </td>
                          <td
                            className={`py-2 px-2.5 text-right font-mono tabular-nums font-extrabold whitespace-nowrap ${
                              item.isBatalRealisasi
                                ? 'text-slate-400'
                                : 'text-[#0f5c63]'
                            }`}
                          >
                            {formatRupiah(item.netDisburse)}
                          </td>
                          <td className="py-2 px-2.5 text-center font-mono font-bold tabular-nums text-slate-700 whitespace-nowrap">
                            {item.poin || '-'}
                          </td>
                        </tr>
                      );
                    })}
                  </Fragment>
                ))
              )}
            </tbody>
            {filtered.length > 0 && (
              <tfoot className="bg-[#08383d] text-white font-extrabold border-t-2 border-cyan-700 sticky bottom-0 z-20">
                <tr>
                  <td className="py-3 px-2.5 text-left whitespace-nowrap sticky left-0 z-30 bg-[#08383d] border-r border-cyan-800/70 sticky-col-shadow-dark">
                    TOTAL ({filtered.length} Anggota)
                  </td>
                  <td colSpan={4} className="py-3 px-2.5" />
                  <td className="py-3 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                    {formatRupiah(sumJmlPencairan)}
                  </td>
                  <td className="py-3 px-2.5 text-right font-mono tabular-nums whitespace-nowrap">
                    {formatRupiah(sumOsPokok)}
                  </td>
                  <td className="py-3 px-2.5 text-right font-mono tabular-nums text-teal-300 whitespace-nowrap">
                    {formatRupiah(sumNetDisburse)}
                  </td>
                  <td className="py-3 px-2.5 text-center font-mono tabular-nums text-cyan-200 whitespace-nowrap">
                    {sumPoinLabel}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </TableFullscreenWrapper>
      </div>
    </section>
  );
}

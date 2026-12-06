import { Fragment, useEffect, useMemo, useState } from 'react';
import {
  Banknote,
  CheckCircle2,
  Coins,
  RotateCcw,
  Search,
  SlidersHorizontal,
  Wallet,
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
  formatExcelDateWithWeekday,
  formatNumberID,
  formatRupiah,
  getExcelDateMonthWeek,
  parseNumericValue,
  splitExcelDateWeekdayParts,
} from '../utils/formatters';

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
  tglCairParts: { weekday: string; dateText: string };
  tglCairFull: string;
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

export function PencairanView({
  sheets,
  profile,
  canEditColumns = false,
  pencairanColumns,
  onApplyPencairanColumns,
  onResetPencairanColumns,
}: PencairanViewProps) {
  const [filterType, setFilterType] = useState<PencairanFilter>('ALL');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const staffFilterName = sessionFilter.isStaffRestricted
    ? sessionFilter.displayName
    : null;
  const effectiveCanEditColumns =
    canEditColumns && sessionFilter.canEditBranchConfig;

  const effectiveCols = useMemo(
    () => sanitizePencairanColumns(pencairanColumns),
    [pencairanColumns]
  );
  const [draftCols, setDraftCols] =
    useState<PencairanColumnsConfig>(effectiveCols);

  useEffect(() => {
    setDraftCols(effectiveCols);
  }, [effectiveCols]);

  const handleColFieldChange = (
    key: keyof PencairanColumnsConfig,
    raw: string
  ) => {
    const clean = raw
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    setDraftCols((prev) => ({
      ...prev,
      [key]: clean,
    }));
  };

  const handleApplyCols = () => {
    const sanitized = sanitizePencairanColumns(draftCols);
    setDraftCols(sanitized);
    if (onApplyPencairanColumns) {
      onApplyPencairanColumns(sanitized);
    }
  };

  const handleResetCols = () => {
    const resetCfg = { ...DEFAULT_PENCAIRAN_COLUMNS };
    setDraftCols(resetCfg);
    if (onResetPencairanColumns) {
      onResetPencairanColumns();
    } else if (onApplyPencairanColumns) {
      onApplyPencairanColumns(resetCfg);
    }
  };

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
        tglCairParts: splitExcelDateWeekdayParts(rawTglCair),
        tglCairFull: formatExcelDateWithWeekday(rawTglCair),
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
    const categoryFiltered = mappedRows.filter((item) => {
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
        item.namaStaf.toLowerCase().includes(q) ||
        item.jangkaWaktu.toLowerCase().includes(q) ||
        item.tglCairFull.toLowerCase().includes(q) ||
        item.poin.toLowerCase().includes(q) ||
        item.weekLabel.toLowerCase().includes(q)
    );
  }, [mappedRows, filterType, searchQuery]);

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
        <div>
          <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
            Detail Pencairan
          </h1>
          {staffFilterName && (
            <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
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
              placeholder="Cari anggota / center / staf..."
              className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none min-h-[38px]"
            />
          </div>
        </div>

        {/* Bar Pengaturan Referensi Kolom Dinamis (Khusus Manajer, Asmen, MSA/FSA) */}
        {effectiveCanEditColumns && (
          <div className="rounded-xl border border-slate-200 bg-slate-50/80 p-3 sm:p-3.5 space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="inline-flex items-center gap-1.5 text-xs font-bold text-slate-800">
                <SlidersHorizontal className="w-3.5 h-3.5 text-[#0f5c63] shrink-0" />
                <span>Referensi Kolom DETAIL PENCAIRAN dan TPK</span>
              </div>
              <span className="text-[11px] font-semibold text-[#0f5c63] bg-white border border-teal-200/80 px-2 py-0.5 rounded-md tabular-nums">
                Ctr {effectiveCols.center} · Nama {effectiveCols.namaAnggota}{' '}
                · Jenis {effectiveCols.jenisPinjaman} · TopUp{' '}
                {effectiveCols.jenisTopUp} · Status{' '}
                {effectiveCols.statusPinjaman} · Staf {effectiveCols.namaStaf}{' '}
                · JW {effectiveCols.jangkaWaktu} · Cair{' '}
                {effectiveCols.tanggalCair} · Jml{' '}
                {effectiveCols.jumlahPencairan} · OS{' '}
                {effectiveCols.outstandingPokok} · Net{' '}
                {effectiveCols.netDisburse} · Poin {effectiveCols.poin}
              </span>
            </div>

            <div className="flex flex-wrap items-end gap-2.5">
              {(
                [
                  { key: 'center', label: 'Center', placeholder: 'A' },
                  {
                    key: 'namaAnggota',
                    label: 'Nama Anggota',
                    placeholder: 'F',
                  },
                  {
                    key: 'jenisPinjaman',
                    label: 'Jenis Pinjaman',
                    placeholder: 'I',
                  },
                  {
                    key: 'jenisTopUp',
                    label: 'Jenis Top Up',
                    placeholder: 'S',
                  },
                  {
                    key: 'statusPinjaman',
                    label: 'Status Pinjaman',
                    placeholder: 'L',
                  },
                  { key: 'namaStaf', label: 'Nama Staf', placeholder: 'J' },
                  {
                    key: 'jangkaWaktu',
                    label: 'Jangka Waktu',
                    placeholder: 'Q',
                  },
                  {
                    key: 'tanggalCair',
                    label: 'Tanggal Cair',
                    placeholder: 'H',
                  },
                  {
                    key: 'jumlahPencairan',
                    label: 'Jml Pencairan',
                    placeholder: 'T',
                  },
                  {
                    key: 'outstandingPokok',
                    label: 'OS Pokok',
                    placeholder: 'V',
                  },
                  {
                    key: 'netDisburse',
                    label: 'Net Disburse',
                    placeholder: 'W',
                  },
                  { key: 'poin', label: 'Poin', placeholder: 'AO' },
                ] as {
                  key: keyof PencairanColumnsConfig;
                  label: string;
                  placeholder: string;
                }[]
              ).map((field) => (
                <label key={field.key} className="flex flex-col gap-1">
                  <span className="text-[11px] font-semibold text-slate-600 whitespace-nowrap">
                    {field.label}
                  </span>
                  <input
                    type="text"
                    maxLength={3}
                    value={draftCols[field.key]}
                    onChange={(e) =>
                      handleColFieldChange(field.key, e.target.value)
                    }
                    placeholder={field.placeholder}
                    className="w-16 px-2 py-1.5 text-xs font-bold uppercase text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                  />
                </label>
              ))}

              <div className="flex items-center gap-2 sm:ml-auto pt-1 sm:pt-0">
                <button
                  type="button"
                  onClick={handleApplyCols}
                  className="px-3.5 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] text-white font-bold text-xs transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
                >
                  Terapkan
                </button>
                <button
                  type="button"
                  onClick={handleResetCols}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 font-bold text-xs transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Reset Default</span>
                </button>
              </div>
            </div>
          </div>
        )}

        <div className="table-scroll-x rounded-xl border border-slate-200 max-h-[520px]">
          <table className="w-full min-w-[920px] text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-10">
              <tr>
                <th className="py-2.5 px-2.5 font-bold text-center w-14 whitespace-nowrap">
                  Center
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Nama Anggota
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Jenis Pinjaman
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Status Pinjaman
                </th>
                <th className="py-2.5 px-2.5 font-bold whitespace-nowrap">
                  Nama Staf
                </th>
                <th className="py-2.5 px-2 font-bold text-center whitespace-nowrap">
                  Jangka Waktu
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center whitespace-nowrap">
                  Tanggal Cair
                </th>
                <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                  Jumlah Pencairan
                </th>
                <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                  Outstanding Pokok
                </th>
                <th className="py-2.5 px-2.5 font-bold text-right whitespace-nowrap">
                  Net Disburse
                </th>
                <th className="py-2.5 px-2.5 font-bold text-center w-14 whitespace-nowrap">
                  Poin
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filtered.length === 0 ? (
                <tr>
                  <td colSpan={11} className="py-10 text-center text-slate-400">
                    Tidak ada data pencairan pada kategori ini.
                  </td>
                </tr>
              ) : (
                groupedByWeek.map((group) => (
                  <Fragment key={group.weekLabel}>
                    {showWeekHeaders && (
                      <tr className="bg-teal-50/70 border-y border-teal-100/90 text-[11px] font-bold text-[#0f5c63]">
                        <td colSpan={7} className="py-2 px-2.5">
                          <span>{group.weekLabel}</span>
                          <span className="text-slate-500 font-semibold ml-2 tabular-nums">
                            · {group.items.length} Anggota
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
                    {group.items.map((item, idx) => (
                      <tr
                        key={`${group.weekLabel}_${item.center}_${item.namaAnggota}_${idx}`}
                        className="hover:bg-teal-50/40 transition-colors"
                      >
                        <td className="py-2 px-2.5 text-center font-mono font-bold tabular-nums text-slate-700 whitespace-nowrap">
                          {item.center}
                        </td>
                        <td className="py-2 px-2.5 font-bold text-slate-900">
                          {item.namaAnggota}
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
                        <td
                          className={`py-2 px-2.5 whitespace-nowrap ${
                            item.isBatalRealisasi
                              ? 'text-rose-600 font-bold'
                              : 'text-slate-700 font-medium'
                          }`}
                        >
                          {item.statusPinjaman || '-'}
                        </td>
                        <td className="py-2 px-2.5 text-slate-700 font-medium whitespace-nowrap">
                          {item.namaStaf}
                        </td>
                        <td className="py-2 px-2 text-center font-mono font-semibold tabular-nums text-slate-700 whitespace-nowrap">
                          {item.jangkaWaktu}
                        </td>
                        <td className="py-2 px-2.5 text-center whitespace-nowrap">
                          {item.tglCairParts.weekday ? (
                            <>
                              <div className="text-[11px] font-semibold text-teal-800 leading-tight">
                                {item.tglCairParts.weekday}
                              </div>
                              <div className="text-[11px] font-mono tabular-nums text-slate-600 leading-tight mt-0.5">
                                {item.tglCairParts.dateText}
                              </div>
                            </>
                          ) : (
                            <span className="font-mono tabular-nums text-slate-600">
                              {item.tglCairParts.dateText}
                            </span>
                          )}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono tabular-nums font-bold text-slate-900 whitespace-nowrap">
                          {formatRupiah(item.jmlPencairan)}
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
                    ))}
                  </Fragment>
                ))
              )}
            </tbody>
            {filtered.length > 0 && (
              <tfoot className="bg-[#08383d] text-white font-extrabold border-t-2 border-cyan-700 sticky bottom-0">
                <tr>
                  <td colSpan={7} className="py-3 px-2.5 text-left">
                    TOTAL ({filtered.length} Anggota)
                  </td>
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
        </div>
      </div>
    </section>
  );
}

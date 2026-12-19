import { Fragment, useMemo, useState } from 'react';
import {
  Banknote,
  CheckCircle2,
  Coins,
  Search,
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
  extractExcelDateIso,
  formatCtrLabel,
  formatIsoDateToDisplayLabel,
  formatNumberID,
  formatRupiah,
  formatTwoLineDateSearchText,
  isExcelDateMatchingIso,
  parseNumericValue,
} from '../utils/formatters';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { DisbursementDatePicker } from './DisbursementDatePicker';
import { TableFullscreenWrapper } from './TableFullscreenWrapper';
import { TwoLineDateCell } from './TwoLineDateCell';

const MS_PER_DAY = 24 * 60 * 60 * 1000;
const MS_PER_WEEK = 7 * MS_PER_DAY;

function parseIsoDateUtcParts(
  dateIso: string
): { year: number; month: number; day: number; utcMs: number } | null {
  const m = dateIso.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const year = parseInt(m[1], 10);
  const month = parseInt(m[2], 10);
  const day = parseInt(m[3], 10);
  if (
    !Number.isInteger(year) ||
    !Number.isInteger(month) ||
    !Number.isInteger(day) ||
    month < 1 ||
    month > 12 ||
    day < 1 ||
    day > 31
  ) {
    return null;
  }
  const daysInMonth = new Date(Date.UTC(year, month, 0)).getUTCDate();
  if (day > daysInMonth) return null;
  return { year, month, day, utcMs: Date.UTC(year, month - 1, day) };
}

/**
 * Timestamp UTC hari Senin pada blok kalender Senin–Jumat yang memuat `utcMs`.
 * (Senin=0, Selasa=1, ..., Jumat=4, Sabtu=5, Minggu=6)
 */
function getWeekMondayUtcMs(utcMs: number): number {
  const dow = new Date(utcMs).getUTCDay();
  const mondayBasedDow = (dow + 6) % 7;
  return utcMs - mondayBasedDow * MS_PER_DAY;
}

/**
 * Fallback jangkar Senin blok 1 bila bulan terkait belum memiliki tanggal pencairan:
 * diambil dari hari kerja pertama (Senin–Jumat) di bulan tersebut.
 */
function getCalendarFirstWeekdayAnchorMondayUtcMs(
  year: number,
  month: number
): number {
  const firstDayUtcMs = Date.UTC(year, month - 1, 1);
  const dow = new Date(firstDayUtcMs).getUTCDay();
  if (dow === 6) return Date.UTC(year, month - 1, 3); // Sabtu -> Senin tgl 3
  if (dow === 0) return Date.UTC(year, month - 1, 2); // Minggu -> Senin tgl 2
  return getWeekMondayUtcMs(firstDayUtcMs);
}

/**
 * Hitung nomor minggu (1, 2, 3, 4, 5, ...) mengikuti blok kalender Senin–Jumat:
 * Blok 1 dimulai dari tanggal pencairan paling awal di bulan aktif hingga Jumat terdekat,
 * lalu setiap hari Senin berikutnya membuka minggu baru hingga akhir bulan.
 */
function getBlockWeekNumber(
  dateUtcMs: number,
  anchorMondayUtcMs: number
): number {
  const weekMondayUtcMs = getWeekMondayUtcMs(dateUtcMs);
  const diffWeeks = Math.round(
    (weekMondayUtcMs - anchorMondayUtcMs) / MS_PER_WEEK
  );
  return Math.max(1, diffWeeks + 1);
}

function getMonthTotalBlockWeeks(
  year: number,
  month: number,
  anchorMondayUtcMs: number
): number {
  const lastDayUtcMs = Date.UTC(year, month, 0);
  return getBlockWeekNumber(lastDayUtcMs, anchorMondayUtcMs);
}

interface PencairanViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  canEditColumns?: boolean;
  pencairanColumns?: PencairanColumnsConfig;
  onApplyPencairanColumns?: (next: PencairanColumnsConfig) => void;
  onResetPencairanColumns?: () => void;
}

interface MappedPencairanRow {
  rowIndex: number;
  center: string;
  namaAnggota: string;
  jenisPinjaman: string;
  jenisTopUp: string;
  statusPinjaman: string;
  namaStaf: string;
  jangkaWaktu: string;
  rawTglCair: unknown;
  dateIso: string | null;
  monthKey: string;
  weekNumber: number | null;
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
  const [selectedWeek, setSelectedWeek] = useState<string>('ALL');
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

  const { mappedRows, monthAnchorMap, activeMonthTotalWeeks } = useMemo(() => {
    const rawRows = getSheetRowsCaseInsensitive(
      sheets,
      'DETAIL PENCAIRAN dan TPK'
    );

    // Pass 1: tentukan jangkar blok Minggu 1 (Senin dari tanggal pencairan paling awal)
    // per bulan dari seluruh baris valid cabang agar konsisten untuk semua peran/staf.
    const earliestUtcMsByMonth = new Map<string, number>();
    const monthCounts = new Map<string, number>();

    for (let rawIdx = 0; rawIdx < rawRows.length; rawIdx++) {
      const r = rawRows[rawIdx];
      const rawCols = Array.isArray(r._cols) ? r._cols : [];
      const rowJoined = rawCols
        .slice(0, 12)
        .map((v) => String(v ?? '').trim())
        .join(' ');
      const weekMarkerMatch = rowJoined.match(/\bMINGGU\s*(?:KE)?[-\s]*(\d+)\b/i);

      const {
        namaAnggota,
        statusPinjaman,
        rawTglCair,
        rawJumlahPencairan,
        rawOutstandingPokok,
        rawNetDisburse,
      } = getPencairanRowFields(r, effectiveCols);

      const jmlPencairan = parseNumericValue(rawJumlahPencairan);
      const osPokok = parseNumericValue(rawOutstandingPokok);
      const isBatalRealisasi =
        statusPinjaman.replace(/\s+/g, ' ').trim().toLowerCase() ===
        'batal realisasi';
      const netDisburse = isBatalRealisasi
        ? 0
        : parseNumericValue(rawNetDisburse);

      const isSectionMarkerRow =
        Boolean(weekMarkerMatch) &&
        (namaAnggota === '' ||
          /\bMINGGU\s*(?:KE)?[-\s]*\d+\b/i.test(namaAnggota) ||
          (jmlPencairan === 0 && osPokok === 0 && netDisburse === 0));

      if (isSectionMarkerRow || isSummaryRow(namaAnggota)) continue;

      const dateIso = extractExcelDateIso(rawTglCair);
      const parsedDate = dateIso ? parseIsoDateUtcParts(dateIso) : null;
      if (!parsedDate || !dateIso) continue;

      const monthKey = dateIso.slice(0, 7);
      monthCounts.set(monthKey, (monthCounts.get(monthKey) || 0) + 1);
      const prevEarliest = earliestUtcMsByMonth.get(monthKey);
      if (prevEarliest === undefined || parsedDate.utcMs < prevEarliest) {
        earliestUtcMsByMonth.set(monthKey, parsedDate.utcMs);
      }
    }

    const anchorMap = new Map<string, number>();
    for (const [monthKey, earliestUtcMs] of earliestUtcMsByMonth.entries()) {
      anchorMap.set(monthKey, getWeekMondayUtcMs(earliestUtcMs));
    }

    // Pass 2: petakan baris sesuai filter sesi staf & hitung blok minggu Senin–Jumat
    let currentSheetWeek: string | null = null;
    const out: MappedPencairanRow[] = [];

    for (let rawIdx = 0; rawIdx < rawRows.length; rawIdx++) {
      const r = rawRows[rawIdx];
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
        statusPinjaman.replace(/\s+/g, ' ').trim().toLowerCase() ===
        'batal realisasi';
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

      const dateIso = extractExcelDateIso(rawTglCair);
      const parsedDate = dateIso ? parseIsoDateUtcParts(dateIso) : null;
      const monthKey = dateIso ? dateIso.slice(0, 7) : '';

      // Blok kalender Senin–Jumat bulan aktif:
      // Blok 1 = tanggal pencairan paling awal di bulan tersebut s.d. Jumat terdekat (Minggu 1)
      // Setiap Senin berikutnya membuka minggu baru (Minggu 2, 3, 4, 5, dst.)
      let weekNumber: number | null = null;
      if (parsedDate && monthKey) {
        const anchorMondayUtcMs =
          anchorMap.get(monthKey) ??
          getCalendarFirstWeekdayAnchorMondayUtcMs(
            parsedDate.year,
            parsedDate.month
          );
        weekNumber = getBlockWeekNumber(parsedDate.utcMs, anchorMondayUtcMs);
      }
      if (weekNumber === null && currentSheetWeek) {
        const parsedOrder = parseWeekOrder(currentSheetWeek);
        if (parsedOrder >= 1 && parsedOrder <= 6) {
          weekNumber = parsedOrder;
        }
      }

      const weekLabel =
        weekNumber !== null
          ? `Minggu Ke-${weekNumber}`
          : currentSheetWeek || 'Lainnya';

      const weekOrder =
        weekNumber !== null ? weekNumber : parseWeekOrder(weekLabel);

      out.push({
        rowIndex: rawIdx,
        center,
        namaAnggota,
        jenisPinjaman,
        jenisTopUp,
        statusPinjaman,
        namaStaf,
        jangkaWaktu,
        rawTglCair,
        dateIso,
        monthKey,
        weekNumber,
        tglCairSearch: formatTwoLineDateSearchText(rawTglCair),
        jmlPencairan,
        osPokok,
        netDisburse,
        poin,
        isBatalRealisasi,
        weekLabel,
        weekOrder,
      });
    }

    // Urutkan tanggal pencairan secara kronologis pada bulan aktif
    out.sort((a, b) => {
      if (a.dateIso && b.dateIso) {
        const cmp = a.dateIso.localeCompare(b.dateIso);
        if (cmp !== 0) return cmp;
        return a.rowIndex - b.rowIndex;
      }
      if (a.dateIso && !b.dateIso) return -1;
      if (!a.dateIso && b.dateIso) return 1;
      if (a.weekOrder !== b.weekOrder) return a.weekOrder - b.weekOrder;
      return a.rowIndex - b.rowIndex;
    });

    // Tentukan jumlah blok minggu pada bulan aktif
    let dominantMonthKey = '';
    let dominantCount = -1;
    for (const [key, count] of monthCounts.entries()) {
      if (
        count > dominantCount ||
        (count === dominantCount && key.localeCompare(dominantMonthKey) > 0)
      ) {
        dominantMonthKey = key;
        dominantCount = count;
      }
    }

    let totalWeeks = 4;
    if (dominantMonthKey) {
      const m = dominantMonthKey.match(/^(\d{4})-(\d{2})$/);
      if (m) {
        const y = parseInt(m[1], 10);
        const mo = parseInt(m[2], 10);
        const anchor =
          anchorMap.get(dominantMonthKey) ??
          getCalendarFirstWeekdayAnchorMondayUtcMs(y, mo);
        totalWeeks = getMonthTotalBlockWeeks(y, mo, anchor);
      }
    } else {
      const now = new Date();
      const y = now.getFullYear();
      const mo = now.getMonth() + 1;
      totalWeeks = getMonthTotalBlockWeeks(
        y,
        mo,
        getCalendarFirstWeekdayAnchorMondayUtcMs(y, mo)
      );
    }

    return {
      mappedRows: out,
      monthAnchorMap: anchorMap,
      activeMonthTotalWeeks: totalWeeks,
    };
  }, [sheets, sessionFilter, effectiveCols]);

  const maxWeekNumber = useMemo(() => {
    let highest = Math.max(4, activeMonthTotalWeeks);
    for (const row of mappedRows) {
      if (row.weekNumber !== null && row.weekNumber > highest) {
        highest = row.weekNumber;
      }
    }
    return highest;
  }, [activeMonthTotalWeeks, mappedRows]);

  const weekOptions = useMemo(() => {
    const opts: Array<{ value: string; label: string }> = [
      { value: 'ALL', label: 'Semua Minggu' },
    ];
    for (let w = 1; w <= maxWeekNumber; w++) {
      opts.push({ value: String(w), label: `Minggu ${w}` });
    }
    return opts;
  }, [maxWeekNumber]);

  const effectiveWeek = useMemo(() => {
    if (selectedWeek === 'ALL') return 'ALL';
    return weekOptions.some((opt) => opt.value === selectedWeek)
      ? selectedWeek
      : 'ALL';
  }, [selectedWeek, weekOptions]);

  const handleWeekChange = (nextWeek: string) => {
    setSelectedWeek(nextWeek);
    if (nextWeek !== 'ALL' && selectedDateIso) {
      const parsed = parseIsoDateUtcParts(selectedDateIso);
      if (!parsed) {
        setSelectedDateIso('');
        return;
      }
      const mk = selectedDateIso.slice(0, 7);
      const anchor =
        monthAnchorMap.get(mk) ??
        getCalendarFirstWeekdayAnchorMondayUtcMs(parsed.year, parsed.month);
      if (getBlockWeekNumber(parsed.utcMs, anchor) !== parseInt(nextWeek, 10)) {
        setSelectedDateIso('');
      }
    }
  };

  const handleDatePickerChange = (nextDateIso: string) => {
    setSelectedDateIso(nextDateIso);
    if (nextDateIso) {
      setSelectedWeek('ALL');
    }
  };

  const filtered = useMemo(() => {
    const periodFiltered = mappedRows.filter((item) => {
      if (
        effectiveWeek !== 'ALL' &&
        item.weekNumber !== parseInt(effectiveWeek, 10)
      ) {
        return false;
      }
      if (
        selectedDateIso &&
        !isExcelDateMatchingIso(item.rawTglCair, selectedDateIso)
      ) {
        return false;
      }
      return true;
    });

    const categoryFiltered = periodFiltered.filter((item) => {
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
  }, [
    mappedRows,
    effectiveWeek,
    selectedDateIso,
    filterType,
    searchQuery,
  ]);

  const groupedByWeek = useMemo(() => {
    const map = new Map<
      string,
      { weekOrder: number; items: MappedPencairanRow[] }
    >();
    for (const item of filtered) {
      const entry = map.get(item.weekLabel);
      if (entry) {
        entry.items.push(item);
      } else {
        map.set(item.weekLabel, {
          weekOrder: item.weekOrder,
          items: [item],
        });
      }
    }
    const groups = Array.from(map.entries()).map(([weekLabel, entry]) => ({
      weekLabel,
      weekOrder: entry.weekOrder,
      items: entry.items,
      sumJml: entry.items.reduce((s, r) => s + r.jmlPencairan, 0),
      sumOs: entry.items.reduce((s, r) => s + r.osPokok, 0),
      sumNet: entry.items.reduce((s, r) => s + r.netDisburse, 0),
      poinTotal: formatPoinTotal(entry.items),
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

  const activeWeekLabel =
    effectiveWeek !== 'ALL' ? `Minggu ${effectiveWeek}` : '';
  const hasActivePeriodFilter = Boolean(
    effectiveWeek !== 'ALL' || selectedDateIso
  );

  const activePeriodLabel = [
    activeWeekLabel,
    selectedDateLabel ? `Tgl ${selectedDateLabel}` : '',
  ]
    .filter(Boolean)
    .join(' · ');

  const daftarHeadingSuffix = [labelMap[filterType], activePeriodLabel]
    .filter(Boolean)
    .join(' · ');

  const renderPeriodFilterControls = (variant: 'toolbar' | 'fullscreen') => {
    const isToolbar = variant === 'toolbar';
    const selectClass = (isActive: boolean) =>
      isToolbar
        ? `h-[28px] px-2 py-0.5 rounded-lg border text-[11px] font-bold shadow-2xs transition-colors cursor-pointer outline-none shrink-0 ${
            isActive
              ? 'bg-[#0f5c63] text-white border-[#0f5c63]'
              : 'bg-white hover:bg-teal-50 text-slate-700 hover:text-[#0f5c63] border-slate-200 hover:border-teal-300'
          }`
        : `h-[32px] px-2 sm:px-2.5 py-1 rounded-xl border text-[11px] sm:text-xs font-bold transition-colors cursor-pointer outline-none shrink-0 ${
            isActive
              ? 'bg-teal-50 text-[#08383d] border-teal-200'
              : 'bg-[#0f5c63] hover:bg-[#157078] border-cyan-600 text-white'
          }`;

    return (
      <>
        <select
          aria-label="Filter minggu pencairan"
          value={effectiveWeek}
          onChange={(e) => handleWeekChange(e.target.value)}
          className={selectClass(effectiveWeek !== 'ALL')}
          title="Filter berdasarkan siklus Minggu (Senin–Jumat)"
        >
          {weekOptions.map((opt) => (
            <option
              key={opt.value}
              value={opt.value}
              className="bg-white text-slate-800"
            >
              {opt.label}
            </option>
          ))}
        </select>

        <DisbursementDatePicker
          selectedDateIso={selectedDateIso}
          onChangeDate={handleDatePickerChange}
          variant={variant}
        />
      </>
    );
  };

  return (
    <section className="animate-view space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div className="w-full sm:w-auto space-y-0.5">
          <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
            Detail Pencairan
          </h1>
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
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-2.5 sm:gap-3">
        {/* Jumlah Realisasi */}
        <div className="min-w-0 bg-white px-3 py-2.5 sm:px-3.5 sm:py-3 rounded-xl border border-slate-200 border-l-4 border-l-teal-600 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-1.5">
          <div className="flex items-center justify-between gap-1.5">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-tight">
              Jumlah Realisasi
            </span>
            <div className="w-7 h-7 sm:w-8 sm:h-8 rounded-lg bg-teal-50 text-teal-600 flex items-center justify-center shrink-0">
              <CheckCircle2 className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
            </div>
          </div>
          <div className="text-lg sm:text-xl font-extrabold font-mono tabular-nums text-teal-700 leading-tight break-words">
            {formatNumberID(filtered.length)} Agt
          </div>
        </div>

        {/* Total Jumlah Pencairan */}
        <div className="min-w-0 bg-white px-3 py-2.5 sm:px-3.5 sm:py-3 rounded-xl border border-slate-200 border-l-4 border-l-sky-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-1.5">
          <div className="flex items-center justify-between gap-1.5">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-tight">
              Total Jumlah Pencairan
            </span>
            <div className="w-7 h-7 sm:w-8 sm:h-8 rounded-lg bg-sky-50 text-sky-600 flex items-center justify-center shrink-0">
              <Coins className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
            </div>
          </div>
          <div className="text-sm sm:text-lg font-extrabold font-mono tabular-nums text-sky-700 leading-tight break-words">
            {formatRupiah(sumJmlPencairan)}
          </div>
        </div>

        {/* Total OS Pokok */}
        <div className="min-w-0 bg-white px-3 py-2.5 sm:px-3.5 sm:py-3 rounded-xl border border-slate-200 border-l-4 border-l-amber-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-1.5">
          <div className="flex items-center justify-between gap-1.5">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-tight">
              Total OS Pokok
            </span>
            <div className="w-7 h-7 sm:w-8 sm:h-8 rounded-lg bg-amber-50 text-amber-600 flex items-center justify-center shrink-0">
              <Wallet className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
            </div>
          </div>
          <div className="text-sm sm:text-lg font-extrabold font-mono tabular-nums text-amber-700 leading-tight break-words">
            {formatRupiah(sumOsPokok)}
          </div>
        </div>

        {/* Total Net Disburse */}
        <div className="min-w-0 bg-white px-3 py-2.5 sm:px-3.5 sm:py-3 rounded-xl border border-slate-200 border-l-4 border-l-emerald-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-1.5">
          <div className="flex items-center justify-between gap-1.5">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-tight">
              Total Net Disburse
            </span>
            <div className="w-7 h-7 sm:w-8 sm:h-8 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
              <Banknote className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
            </div>
          </div>
          <div className="text-sm sm:text-lg font-extrabold font-mono tabular-nums text-emerald-700 leading-tight break-words">
            {formatRupiah(sumNetDisburse)}
          </div>
        </div>
      </div>

      {/* Tabel Daftar Pencairan */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
            Daftar Pencairan — {daftarHeadingSuffix} ({filtered.length})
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
          subtitle={
            activePeriodLabel
              ? `${filtered.length} anggota · ${activePeriodLabel}`
              : `${filtered.length} anggota · Kolom pertama & judul terkunci`
          }
          toolbarExtra={renderPeriodFilterControls('toolbar')}
          headerExtra={renderPeriodFilterControls('fullscreen')}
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
          <table className="w-full min-w-[980px] text-left border-collapse text-xs sm:text-[13px]">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              <tr>
                <th className="py-3 px-3 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap sticky left-0 z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark min-w-[152px] max-w-[220px]">
                  {getCustomHeader('pencairan_daftar', 'namaAnggota', 'Nama Anggota')}
                </th>
                <th className="py-3 px-3 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'jenisPinjaman', 'Jenis Pinjaman')}
                </th>
                <th className="py-3 px-3 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'namaStaf', 'Nama Staf')}
                </th>
                <th className="py-3 px-3 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[78px]">
                  {getCustomHeader('pencairan_daftar', 'jangkaWaktu', 'JW')}
                </th>
                <th className="py-3 px-3 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'tanggalCair', 'Tanggal Cair')}
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[164px]">
                  {getCustomHeader('pencairan_daftar', 'jumlahPencairan', 'Jumlah Pencairan')}
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[164px]">
                  {getCustomHeader('pencairan_daftar', 'outstandingPokok', 'Outstanding Pokok')}
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[164px]">
                  {getCustomHeader('pencairan_daftar', 'netDisburse', 'Net Disburse')}
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center min-w-[78px] whitespace-nowrap">
                  {getCustomHeader('pencairan_daftar', 'poin', 'Poin')}
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-800">
              {filtered.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-10 text-center text-slate-400">
                    {hasActivePeriodFilter ? (
                      <div className="flex flex-col items-center justify-center gap-2.5 px-4">
                        <p className="text-xs sm:text-sm text-slate-500 font-medium">
                          Data pencairan untuk periode{' '}
                          <strong className="text-slate-700">
                            {activePeriodLabel || selectedDateIso}
                          </strong>{' '}
                          belum tersedia / belum ada.
                        </p>
                        <button
                          type="button"
                          onClick={() => {
                            setSelectedWeek('ALL');
                            setSelectedDateIso('');
                          }}
                          className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full bg-teal-50 hover:bg-teal-100 text-[#0F5E5C] border border-teal-200 text-xs font-bold transition-colors cursor-pointer"
                        >
                          Tampilkan Semua Minggu
                        </button>
                      </div>
                    ) : mappedRows.length === 0 ? (
                      'Data belum tersedia'
                    ) : (
                      'Tidak ada data pencairan pada kategori ini.'
                    )}
                  </td>
                </tr>
              ) : (
                groupedByWeek.map((group) => (
                  <Fragment key={group.weekLabel}>
                    {showWeekHeaders && (
                      <tr className="bg-teal-50 border-y border-teal-100/90 text-xs font-bold text-[#0f5c63]">
                        <td colSpan={5} className="py-2.5 px-3 text-center">
                          <span className="sticky left-3 inline-flex items-center">
                            <span>{group.weekLabel}</span>
                            <span className="text-slate-500 font-semibold ml-2 tabular-nums">
                              · {group.items.length} Anggota
                            </span>
                          </span>
                        </td>
                        <td className="py-2.5 px-3.5 text-right text-[14.5px] sm:text-[15.5px] font-bold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                          {formatRupiah(group.sumJml)}
                        </td>
                        <td className="py-2.5 px-3.5 text-right text-[14.5px] sm:text-[15.5px] font-bold tabular-nums tracking-[-0.015em] text-amber-800 whitespace-nowrap">
                          {formatRupiah(group.sumOs)}
                        </td>
                        <td className="py-2.5 px-3.5 text-right text-[14.5px] sm:text-[15.5px] font-bold tabular-nums tracking-[-0.015em] text-[#0f5c63] whitespace-nowrap">
                          {formatRupiah(group.sumNet)}
                        </td>
                        <td className="py-2.5 px-3.5 text-center text-[14.5px] sm:text-[15.5px] font-bold tabular-nums tracking-[-0.015em] whitespace-nowrap">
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
                          <td className="py-3 px-3 text-center sticky left-0 z-10 bg-white group-hover:bg-teal-50 border-r border-slate-200/80 sticky-col-shadow min-w-[152px] max-w-[220px] whitespace-normal break-words leading-snug">
                            <div className="font-bold text-slate-900">
                              {item.namaAnggota}
                            </div>
                            <div className="text-[11px] font-semibold tabular-nums text-slate-500 mt-0.5">
                              {formatCtrLabel(item.center)}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-center text-slate-700 font-medium whitespace-nowrap">
                            <div className="leading-snug font-semibold text-slate-800">
                              {item.jenisPinjaman || '-'}
                            </div>
                            {item.jenisTopUp ? (
                              <div className="text-[11px] text-slate-500 font-normal leading-snug">
                                {item.jenisTopUp}
                              </div>
                            ) : null}
                          </td>
                          <td className="py-3 px-3 text-center text-slate-700 font-medium whitespace-nowrap">
                            {item.namaStaf}
                          </td>
                          <td className="py-3 px-3 text-center whitespace-nowrap">
                            {jwNum ? (
                              <span className="inline-flex items-baseline gap-0.5">
                                <span className="text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] text-slate-900">
                                  {jwNum}
                                </span>
                                <span className="text-[11px] font-medium text-slate-400">
                                  mg
                                </span>
                              </span>
                            ) : (
                              <span className="text-slate-400">-</span>
                            )}
                          </td>
                          <td className="py-3 px-3 text-center whitespace-nowrap">
                            <TwoLineDateCell value={item.rawTglCair} />
                          </td>
                          <td className="py-3 px-3.5 text-right whitespace-nowrap">
                            <div className="text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-slate-900 leading-snug">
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
                          <td className="py-3 px-3.5 text-right text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-amber-700 whitespace-nowrap">
                            {formatRupiah(item.osPokok)}
                          </td>
                          <td
                            className={`py-3 px-3.5 text-right text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-extrabold whitespace-nowrap ${
                              item.isBatalRealisasi
                                ? 'text-slate-400'
                                : 'text-[#0f5c63]'
                            }`}
                          >
                            {formatRupiah(item.netDisburse)}
                          </td>
                          <td className="py-3 px-3.5 text-center text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] text-slate-800 whitespace-nowrap">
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
                  <td className="py-3.5 px-3 text-center whitespace-nowrap sticky left-0 z-30 bg-[#08383d] border-r border-cyan-800/70 sticky-col-shadow-dark">
                    TOTAL ({filtered.length} Anggota)
                  </td>
                  <td colSpan={4} className="py-3.5 px-3" />
                  <td className="py-3.5 px-3.5 text-right text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                    {formatRupiah(sumJmlPencairan)}
                  </td>
                  <td className="py-3.5 px-3.5 text-right text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                    {formatRupiah(sumOsPokok)}
                  </td>
                  <td className="py-3.5 px-3.5 text-right text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] text-teal-300 whitespace-nowrap">
                    {formatRupiah(sumNetDisburse)}
                  </td>
                  <td className="py-3.5 px-3.5 text-center text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] text-cyan-200 whitespace-nowrap">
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

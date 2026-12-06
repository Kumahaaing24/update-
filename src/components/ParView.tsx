import { useEffect, useMemo, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  BarChart3,
  RotateCcw,
  Search,
  SlidersHorizontal,
  TrendingDown,
  TrendingUp,
  Users,
} from 'lucide-react';
import type {
  ExcelSheetsMap,
  ParColumnsConfig,
  UserProfile,
} from '../types/branch';
import {
  createGlobalStaffSessionFilter,
  DEFAULT_PAR_COLUMNS,
  getParRowFields,
  getSheetRowsCaseInsensitive,
  isSummaryRow,
  sanitizeParColumns,
} from '../utils/excelParser';
import {
  formatExcelDate,
  formatNumberID,
  formatRupiah,
  parseNumericValue,
} from '../utils/formatters';
import {
  buildWeeklyParTraffic,
  getCalendarWorkweekNumber,
  parseParTransactionDate,
} from '../utils/parTrafficAnalytics';
import { DetailParBulananSection } from './DetailParBulananSection';
import { WeeklyParTrafficChart } from './WeeklyParTrafficChart';

interface ParViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  canEditColumns?: boolean;
  parColumns?: ParColumnsConfig;
  onApplyParColumns?: (next: ParColumnsConfig) => void;
  onResetParColumns?: () => void;
}

export function ParView({
  sheets,
  profile,
  canEditColumns = false,
  parColumns,
  onApplyParColumns,
  onResetParColumns,
}: ParViewProps) {
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [selectedWeek, setSelectedWeek] = useState<string>('ALL');
  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const staffFilterName = sessionFilter.isStaffRestricted
    ? sessionFilter.displayName
    : null;
  const effectiveCanEditColumns =
    canEditColumns && sessionFilter.canEditBranchConfig;

  const effectiveParCols = useMemo(
    () => sanitizeParColumns(parColumns),
    [parColumns]
  );
  const [draftParCols, setDraftParCols] =
    useState<ParColumnsConfig>(effectiveParCols);

  useEffect(() => {
    setDraftParCols(effectiveParCols);
  }, [effectiveParCols]);

  const handleParColFieldChange = (
    key: keyof ParColumnsConfig,
    raw: string
  ) => {
    const clean = raw
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    setDraftParCols((prev) => ({
      ...prev,
      [key]: clean,
    }));
  };

  const handleApplyParCols = () => {
    const sanitized = sanitizeParColumns(draftParCols);
    setDraftParCols(sanitized);
    if (onApplyParColumns) {
      onApplyParColumns(sanitized);
    }
  };

  const handleResetParCols = () => {
    const resetCfg = { ...DEFAULT_PAR_COLUMNS };
    setDraftParCols(resetCfg);
    if (onResetParColumns) {
      onResetParColumns();
    } else if (onApplyParColumns) {
      onApplyParColumns(resetCfg);
    }
  };

  const mappedRows = useMemo(() => {
    const rawRows = getSheetRowsCaseInsensitive(sheets, 'DETAIL PAR');
    return rawRows
      .map((r) => {
        const {
          clientName,
          ctr,
          produk,
          rawTglCair,
          rawLoanAmt,
          rawTotalBalance,
          ketPar,
          meetingDay,
          officerName,
          poin,
          rawTanggal,
          alasanPar,
        } = getParRowFields(r, effectiveParCols);

        const parsedTxDate = parseParTransactionDate(rawTanggal);
        const weekKey = parsedTxDate
          ? `M${getCalendarWorkweekNumber(
              parsedTxDate.year,
              parsedTxDate.monthIndex,
              parsedTxDate.day
            )}`
          : null;

        return {
          clientName,
          ctr,
          produk,
          tglCair: formatExcelDate(rawTglCair),
          loanAmt: parseNumericValue(rawLoanAmt),
          totalBalance: parseNumericValue(rawTotalBalance),
          ketPar,
          meetingDay,
          officerName,
          poin,
          rawTanggal,
          alasanPar,
          weekKey,
        };
      })
      .filter(
        (item) =>
          !isSummaryRow(item.clientName) &&
          sessionFilter.matches(item.officerName)
      );
  }, [sheets, sessionFilter, effectiveParCols]);

  const weeklyTraffic = useMemo(
    () => buildWeeklyParTraffic(mappedRows),
    [mappedRows]
  );

  useEffect(() => {
    if (
      selectedWeek !== 'ALL' &&
      !weeklyTraffic.weeks.some((w) => w.weekKey === selectedWeek)
    ) {
      setSelectedWeek('ALL');
    }
  }, [selectedWeek, weeklyTraffic.weeks]);

  const filtered = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return mappedRows.filter((item) => {
      if (selectedWeek !== 'ALL' && item.weekKey !== selectedWeek) {
        return false;
      }
      if (!q) return true;
      return (
        item.clientName.toLowerCase().includes(q) ||
        item.ctr.toLowerCase().includes(q) ||
        item.produk.toLowerCase().includes(q) ||
        item.tglCair.toLowerCase().includes(q) ||
        item.ketPar.toLowerCase().includes(q) ||
        item.meetingDay.toLowerCase().includes(q) ||
        item.officerName.toLowerCase().includes(q) ||
        item.poin.toLowerCase().includes(q)
      );
    });
  }, [mappedRows, searchQuery, selectedWeek]);

  const stats = useMemo(() => {
    const sumLoan = filtered.reduce((s, r) => s + r.loanAmt, 0);
    const sumBalance = filtered.reduce((s, r) => s + r.totalBalance, 0);
    const naikRows = filtered.filter((r) =>
      r.ketPar.toUpperCase().includes('NAIK')
    );
    const turunRows = filtered.filter((r) =>
      r.ketPar.toUpperCase().includes('TURUN')
    );

    const agtNaikPar = naikRows.length;
    const ostNaikPar = naikRows.reduce((s, r) => s + r.totalBalance, 0);
    const agtTurunPar = turunRows.length;
    const ostTurunPar = turunRows.reduce((s, r) => s + r.totalBalance, 0);

    return {
      sumLoan,
      sumBalance,
      agtNaikPar,
      ostNaikPar,
      agtTurunPar,
      ostTurunPar,
      netAgtPar: agtNaikPar - agtTurunPar,
      netOstPar: sumBalance,
    };
  }, [filtered]);

  return (
    <section className="animate-view space-y-5">
      <div>
        <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
          Detail PAR (Portfolio at Risk)
        </h1>
        <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
          {staffFilterName
            ? `Daftar anggota PAR atas nama ${staffFilterName}`
            : 'Daftar anggota menunggak dan perubahan saldo PAR seluruh staf'}
        </p>
      </div>

      {/* Baris Atas: 2 Hero Card Net Agt PAR & Net Ost PAR */}
      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
        <div className="bg-teal-900 p-4 sm:p-5 rounded-xl text-white border border-teal-800 shadow-sm flex flex-col justify-between gap-2.5">
          <div className="flex items-start justify-between gap-2">
            <span className="text-xs font-semibold text-teal-200">
              Net Agt PAR
            </span>
            <div className="w-9 h-9 rounded-lg bg-teal-800/80 border border-teal-500/40 text-teal-200 flex items-center justify-center shrink-0">
              <Users className="w-[18px] h-[18px]" />
            </div>
          </div>
          <div>
            <div
              className={`text-2xl sm:text-3xl font-extrabold font-mono tabular-nums leading-tight ${
                stats.netAgtPar < 0
                  ? 'text-emerald-300'
                  : stats.netAgtPar > 0
                  ? 'text-rose-300'
                  : 'text-white'
              }`}
            >
              {stats.netAgtPar > 0 ? '+' : ''}
              {formatNumberID(stats.netAgtPar)}{' '}
              <span className="text-xs font-sans font-normal text-teal-200">
                Agt
              </span>
            </div>
            <div className="text-[11px] sm:text-xs text-teal-200/85 font-medium mt-1">
              Selisih anggota menunggak
            </div>
          </div>
        </div>

        <div className="bg-teal-900 p-4 sm:p-5 rounded-xl text-white border border-teal-800 shadow-sm flex flex-col justify-between gap-2.5">
          <div className="flex items-start justify-between gap-2">
            <span className="text-xs font-semibold text-teal-200">
              Net Ost PAR
            </span>
            <div className="w-9 h-9 rounded-lg bg-teal-800/80 border border-teal-500/40 text-teal-200 flex items-center justify-center shrink-0">
              <BarChart3 className="w-[18px] h-[18px]" />
            </div>
          </div>
          <div>
            <div
              className={`text-xl sm:text-2xl font-extrabold font-mono tabular-nums leading-tight break-words ${
                stats.netOstPar < 0
                  ? 'text-emerald-300'
                  : stats.netOstPar > 0
                  ? 'text-rose-300'
                  : 'text-white'
              }`}
            >
              {stats.netOstPar > 0 ? '+' : ''}
              {formatRupiah(stats.netOstPar)}
            </div>
            <div className="text-[11px] sm:text-xs text-teal-200/85 font-medium mt-1">
              Selisih saldo bermasalah
            </div>
          </div>
        </div>
      </div>

      {/* Baris Bawah: 4 Kartu Pergerakan PAR */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        {/* Agt Naik PAR */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-rose-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Agt Naik PAR
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
              <ArrowUp className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-rose-600 leading-tight break-words">
              {formatNumberID(stats.agtNaikPar)} Agt
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Kasus baru / naik
            </div>
          </div>
        </div>

        {/* Ost Naik PAR */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-rose-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Ost Naik PAR
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
              <TrendingUp className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-sm sm:text-lg lg:text-xl font-extrabold font-mono tabular-nums text-rose-600 leading-tight break-words">
              {stats.ostNaikPar > 0 ? '+' : ''}
              {formatRupiah(stats.ostNaikPar)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Penambahan saldo PAR
            </div>
          </div>
        </div>

        {/* Agt Turun PAR */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-emerald-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Agt Turun PAR
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
              <ArrowDown className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-emerald-600 leading-tight break-words">
              {formatNumberID(stats.agtTurunPar)} Agt
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Kasus selesai / lunas
            </div>
          </div>
        </div>

        {/* Ost Turun PAR */}
        <div className="bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-emerald-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Ost Turun PAR
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
              <TrendingDown className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div>
            <div className="text-sm sm:text-lg lg:text-xl font-extrabold font-mono tabular-nums text-emerald-600 leading-tight break-words">
              {formatRupiah(stats.ostTurunPar)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Pengurangan saldo PAR
            </div>
          </div>
        </div>
      </div>

      {/* Grafik Traffic PAR Mingguan (Kalender Kerja Senin–Jumat dari Kolom AV) */}
      <WeeklyParTrafficChart
        traffic={weeklyTraffic}
        selectedWeekKey={selectedWeek}
        onSelectWeekKey={setSelectedWeek}
      />

      {/* Tabel Kasus PAR */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
            Rincian Kasus PAR ({filtered.length})
          </h2>
          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari client / ctr / produk / officer..."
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
                <span>Referensi Kolom DETAIL PAR</span>
              </div>
              <span className="text-[11px] font-semibold text-[#0f5c63] bg-white border border-teal-200/80 px-2 py-0.5 rounded-md tabular-nums">
                Client {effectiveParCols.client} · Ctr {effectiveParCols.center}{' '}
                · Produk {effectiveParCols.produk} · Cair{' '}
                {effectiveParCols.tanggalCair} · Loan{' '}
                {effectiveParCols.loanAmount} · Bal{' '}
                {effectiveParCols.totalBalance} · Ket {effectiveParCols.ketPar}{' '}
                · Day {effectiveParCols.meetingDay} · Officer{' '}
                {effectiveParCols.officerName} · Poin {effectiveParCols.poin} ·
                Tgl {effectiveParCols.tanggal} · Alasan{' '}
                {effectiveParCols.alasanPar}
              </span>
            </div>

            <div className="flex flex-wrap items-end gap-2.5">
              {(
                [
                  { key: 'client', label: 'Client', placeholder: 'E' },
                  { key: 'center', label: 'Center', placeholder: 'C' },
                  { key: 'produk', label: 'Produk', placeholder: 'G' },
                  {
                    key: 'tanggalCair',
                    label: 'Tanggal Cair',
                    placeholder: 'K',
                  },
                  {
                    key: 'loanAmount',
                    label: 'Loan Amount',
                    placeholder: 'I',
                  },
                  {
                    key: 'totalBalance',
                    label: 'Total Balance',
                    placeholder: 'AI',
                  },
                  { key: 'ketPar', label: 'Ket PAR', placeholder: 'AJ' },
                  {
                    key: 'meetingDay',
                    label: 'Meeting Day',
                    placeholder: 'AK',
                  },
                  {
                    key: 'officerName',
                    label: 'Officer Name',
                    placeholder: 'AM',
                  },
                  { key: 'poin', label: 'Poin', placeholder: 'AS' },
                  { key: 'tanggal', label: 'Tanggal', placeholder: 'AV' },
                  { key: 'alasanPar', label: 'Alasan PAR', placeholder: 'AT' },
                ] as {
                  key: keyof ParColumnsConfig;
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
                    value={draftParCols[field.key]}
                    onChange={(e) =>
                      handleParColFieldChange(field.key, e.target.value)
                    }
                    placeholder={field.placeholder}
                    className="w-16 px-2 py-1.5 text-xs font-bold uppercase text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                  />
                </label>
              ))}

              <div className="flex items-center gap-2 sm:ml-auto pt-1 sm:pt-0">
                <button
                  type="button"
                  onClick={handleApplyParCols}
                  className="px-3.5 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] text-white font-bold text-xs transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
                >
                  Terapkan
                </button>
                <button
                  type="button"
                  onClick={handleResetParCols}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 font-bold text-xs transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Reset Default</span>
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Filter Minggu Transaksi Dinamis (Semua, M1, M2, M3, dst.) */}
        {weeklyTraffic.hasDatedRows && weeklyTraffic.weeks.length > 0 && (
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setSelectedWeek('ALL')}
              className={`px-3 py-1.5 rounded-lg text-xs font-bold border transition-colors cursor-pointer ${
                selectedWeek === 'ALL'
                  ? 'bg-[#0f5c63] text-white border-[#0f5c63]'
                  : 'bg-white text-slate-600 border-slate-200 hover:border-teal-300 hover:text-[#0f5c63]'
              }`}
            >
              Semua ({formatNumberID(mappedRows.length)})
            </button>
            {weeklyTraffic.weeks.map((wk) => {
              const isActive = selectedWeek === wk.weekKey;
              return (
                <button
                  key={wk.weekKey}
                  type="button"
                  onClick={() => setSelectedWeek(wk.weekKey)}
                  className={`px-3 py-1.5 rounded-lg text-xs font-bold border transition-colors cursor-pointer tabular-nums ${
                    isActive
                      ? 'bg-[#0f5c63] text-white border-[#0f5c63]'
                      : 'bg-white text-slate-600 border-slate-200 hover:border-teal-300 hover:text-[#0f5c63]'
                  }`}
                >
                  {wk.shortLabel}{' '}
                  <span className={isActive ? 'text-cyan-200 font-normal' : 'text-slate-400 font-normal'}>
                    ({wk.dateRangeLabel})
                  </span>
                  <span className="ml-1.5 opacity-85">
                    · {formatNumberID(wk.totalCases)}
                  </span>
                </button>
              );
            })}
          </div>
        )}

        <div className="table-scroll-x rounded-xl border border-slate-200 max-h-[500px]">
          <table className="w-full min-w-[820px] text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-10">
              <tr>
                <th className="py-3 px-3 font-bold whitespace-nowrap">
                  Client / Center
                </th>
                <th className="py-3 px-3 font-bold whitespace-nowrap">
                  Produk
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  Tanggal Cair
                </th>
                <th className="py-3 px-3 font-bold text-right whitespace-nowrap">
                  Loan Amount
                </th>
                <th className="py-3 px-3 font-bold text-right whitespace-nowrap">
                  Total Balance
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  Ket PAR
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  Meeting Day
                </th>
                <th className="py-3 px-3 font-bold whitespace-nowrap">
                  Officer Name
                </th>
                <th className="py-3 px-3 font-bold text-center whitespace-nowrap">
                  Poin
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filtered.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-10 text-center text-slate-400">
                    Tidak ada data PAR yang sesuai.
                  </td>
                </tr>
              ) : (
                filtered.map((item, idx) => {
                  const balColor =
                    item.totalBalance < 0
                      ? 'text-teal-700 font-extrabold'
                      : item.totalBalance > 0
                      ? 'text-rose-600 font-extrabold'
                      : 'text-slate-700 font-bold';
                  const balPrefix = item.totalBalance > 0 ? '+' : '';
                  const ketUpper = item.ketPar.toUpperCase();
                  const ketStyle =
                    ketUpper.includes('TURUN') || ketUpper.includes('BERKURANG')
                      ? 'text-teal-800 bg-teal-50 border-teal-200'
                      : ketUpper.includes('NAIK') || ketUpper.includes('BARU')
                      ? 'text-rose-700 bg-rose-50 border-rose-200'
                      : 'text-slate-700 bg-slate-50 border-slate-200';

                  return (
                    <tr
                      key={`${item.ctr}_${item.clientName}_${idx}`}
                      className="hover:bg-rose-50/30 transition-colors"
                    >
                      <td className="py-2.5 px-3">
                        <div className="font-bold text-slate-900">
                          {item.clientName}
                        </div>
                        <div className="text-[11px] font-mono text-teal-800">
                          Ctr {item.ctr}
                        </div>
                      </td>
                      <td className="py-2.5 px-3 text-slate-700 font-medium">
                        {item.produk}
                      </td>
                      <td className="py-2.5 px-3 text-center text-slate-600 whitespace-nowrap font-mono tabular-nums">
                        {item.tglCair}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums font-semibold text-slate-800 whitespace-nowrap">
                        {formatRupiah(item.loanAmt)}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right font-mono tabular-nums ${balColor} whitespace-nowrap`}
                      >
                        {balPrefix}
                        {formatRupiah(item.totalBalance)}
                      </td>
                      <td className="py-2.5 px-3 text-center whitespace-nowrap">
                        <span
                          className={`inline-block px-2 py-0.5 rounded-md border text-[11px] font-bold ${ketStyle}`}
                        >
                          {item.ketPar || '-'}
                        </span>
                      </td>
                      <td className="py-2.5 px-3 text-center text-slate-600 font-medium">
                        {item.meetingDay}
                      </td>
                      <td className="py-2.5 px-3 text-slate-800 font-semibold">
                        {item.officerName}
                      </td>
                      <td className="py-2.5 px-3 text-center font-mono font-bold tabular-nums text-slate-700 whitespace-nowrap">
                        {item.poin || '-'}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
            {filtered.length > 0 && (
              <tfoot className="bg-[#08383d] text-white font-extrabold border-t-2 border-cyan-700 sticky bottom-0">
                <tr>
                  <td colSpan={3} className="py-3 px-3 text-left">
                    TOTAL ({filtered.length} Kasus)
                  </td>
                  <td className="py-3 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                    {formatRupiah(stats.sumLoan)}
                  </td>
                  <td
                    className={`py-3 px-3 text-right font-mono tabular-nums whitespace-nowrap ${
                      stats.sumBalance < 0
                        ? 'text-teal-300'
                        : stats.sumBalance > 0
                        ? 'text-rose-300'
                        : 'text-white'
                    }`}
                  >
                    {stats.sumBalance > 0 ? '+' : ''}
                    {formatRupiah(stats.sumBalance)}
                  </td>
                  <td colSpan={4} className="py-3 px-3 text-center text-cyan-200">
                    —
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

      <DetailParBulananSection
        sheets={sheets}
        isStaffRestricted={sessionFilter.isStaffRestricted}
        staffFilterName={staffFilterName}
        staffFilterCandidates={
          sessionFilter.isStaffRestricted ? sessionFilter.candidates : null
        }
        staffFilterNik={sessionFilter.isStaffRestricted ? profile.nik : null}
      />
    </section>
  );
}

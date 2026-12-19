import { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  BarChart3,
  Search,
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
  formatCtrLabel,
  formatNumberID,
  formatRupiah,
  formatTwoLineDateSearchText,
  parseNumericValue,
} from '../utils/formatters';
import {
  buildWeeklyParTraffic,
  classifyParMovement,
  extractMasterWeekDefinitions,
  formatCanonicalParStaffName,
  hasValidParChangeRow,
  normalizeParStaffKey,
  parseParSignedAmount,
  parseParTransactionDate,
  resolveParTransactionWeekKey,
} from '../utils/parTrafficAnalytics';
import {
  extractDetailParRows,
  matchesCtapStaffFilter,
} from '../utils/detailParAnalytics';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { DetailParBulananSection } from './DetailParBulananSection';
import { TableFullscreenWrapper } from './TableFullscreenWrapper';
import { TwoLineDateCell } from './TwoLineDateCell';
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
  parColumns,
  onApplyParColumns,
  onResetParColumns,
}: ParViewProps) {
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [selectedWeek, setSelectedWeek] = useState<string>('ALL');
  const { getCustomHeader } = useTableCustomization();
  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const staffFilterName = sessionFilter.isStaffRestricted
    ? sessionFilter.displayName
    : null;

  const effectiveParCols = useMemo(
    () => sanitizeParColumns(parColumns),
    [parColumns]
  );

  const masterRows = useMemo(
    () => getSheetRowsCaseInsensitive(sheets, 'MASTER'),
    [sheets]
  );

  const masterWeekDefs = useMemo(
    () => extractMasterWeekDefinitions(masterRows),
    [masterRows]
  );

  const mappedRows = useMemo(() => {
    const rawRows = getSheetRowsCaseInsensitive(sheets, 'DETAIL PAR');
    // Peta nama kanonik case-insensitive agar "Dahlia" & "DAHLIA" tidak pernah terpisah
    const canonicalOfficerByKey = new Map<string, string>();
    const prepared = rawRows.map((r) => {
      const fields = getParRowFields(r, effectiveParCols);
      const staffKey = normalizeParStaffKey(fields.officerName);
      if (staffKey) {
        const formatted = formatCanonicalParStaffName(fields.officerName);
        const existing = canonicalOfficerByKey.get(staffKey);
        // Utamakan penulisan campuran/Title Case dibanding seluruh huruf kapital
        if (
          !existing ||
          (existing === existing.toUpperCase() &&
            formatted !== formatted.toUpperCase())
        ) {
          canonicalOfficerByKey.set(staffKey, formatted);
        }
      }
      return fields;
    });

    return prepared
      .filter((fields) => {
        if (
          isSummaryRow(fields.clientName) ||
          isSummaryRow(fields.officerName) ||
          isSummaryRow(fields.ketPar)
        ) {
          return false;
        }
        // Abaikan baris dengan nominal (Kolom AI) atau keterangan PAR (Kolom AJ) kosong
        if (!hasValidParChangeRow(fields.ketPar, fields.rawTotalBalance)) {
          return false;
        }
        return sessionFilter.matches(fields.officerName);
      })
      .map((fields) => {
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
        } = fields;

        const staffKey = normalizeParStaffKey(officerName);
        const normalizedOfficerName =
          (staffKey && canonicalOfficerByKey.get(staffKey)) ||
          formatCanonicalParStaffName(officerName);

        const parsedTxDate = parseParTransactionDate(rawTanggal);
        const weekKey = resolveParTransactionWeekKey(
          parsedTxDate,
          masterWeekDefs
        );

        return {
          clientName,
          ctr,
          produk,
          rawTglCair,
          tglCairSearch: formatTwoLineDateSearchText(rawTglCair),
          loanAmt: parseNumericValue(rawLoanAmt),
          totalBalance: parseParSignedAmount(
            rawTotalBalance,
            parseNumericValue(rawTotalBalance)
          ),
          rawTotalBalance,
          ketPar,
          meetingDay,
          officerName: normalizedOfficerName,
          poin,
          rawTanggal,
          alasanPar,
          weekKey,
        };
      });
  }, [sheets, sessionFilter, effectiveParCols, masterWeekDefs]);

  const weeklyTraffic = useMemo(
    () => buildWeeklyParTraffic(mappedRows, masterRows),
    [mappedRows, masterRows]
  );

  // Total posisi PAR aktual dari sheet CTAP kolom AF (TOTAL CLIENT) & AG (TOTAL OSTANDING)
  const ctapTotals = useMemo(() => {
    const rawCtap = extractDetailParRows(
      getSheetRowsCaseInsensitive(sheets, 'CTAP')
    );
    const scopedCtap = sessionFilter.isStaffRestricted
      ? rawCtap.filter((r) =>
          matchesCtapStaffFilter(
            r.namaStaf,
            sessionFilter.candidates,
            profile.nik
          )
        )
      : rawCtap;

    return {
      hasData: scopedCtap.length > 0,
      totalKlienPar: scopedCtap.reduce(
        (sum, r) => sum + (Number.isFinite(r.totalStatusClient) ? r.totalStatusClient : 0),
        0
      ),
      totalOutstandingPar: scopedCtap.reduce(
        (sum, r) => sum + (Number.isFinite(r.totalStatusOs) ? r.totalStatusOs : 0),
        0
      ),
    };
  }, [sheets, sessionFilter, profile.nik]);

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
        formatCtrLabel(item.ctr).toLowerCase().includes(q) ||
        item.produk.toLowerCase().includes(q) ||
        item.tglCairSearch.toLowerCase().includes(q) ||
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

    let agtNaikPar = 0;
    let ostNaikPar = 0;
    let agtTurunPar = 0;
    let ostTurunOnly = 0;
    let agtOsBerkurang = 0;
    let ostOsBerkurang = 0;
    let otherRowsCount = 0;
    let otherRowsBalance = 0;

    filtered.forEach((r) => {
      const movement = classifyParMovement(r.ketPar, r.totalBalance);
      if (movement === 'NAIK') {
        agtNaikPar += 1;
        ostNaikPar += r.totalBalance;
      } else if (movement === 'TURUN') {
        agtTurunPar += 1;
        ostTurunOnly += r.totalBalance;
      } else if (movement === 'OS_BERKURANG') {
        agtOsBerkurang += 1;
        ostOsBerkurang += r.totalBalance;
      } else {
        otherRowsCount += 1;
        otherRowsBalance += r.totalBalance;
      }
    });

    // Gabungan pengurangan saldo PAR: Turun PAR + OS Berkurang
    const ostTurunCombinedSigned = ostTurunOnly + ostOsBerkurang;
    const ostTurunPar =
      ostTurunCombinedSigned === 0
        ? 0
        : -Math.abs(ostTurunCombinedSigned);
    const ostTurunOnlyDisplay =
      ostTurunOnly === 0 ? 0 : -Math.abs(ostTurunOnly);
    const ostOsBerkurangDisplay =
      ostOsBerkurang === 0 ? 0 : -Math.abs(ostOsBerkurang);

    const netOstPar = sumBalance;
    const reconciledNetOst = ostNaikPar + ostTurunPar;
    const ostDiscrepancy = Math.round(netOstPar - reconciledNetOst);

    return {
      sumLoan,
      sumBalance,
      agtNaikPar,
      ostNaikPar,
      agtTurunPar,
      agtOsBerkurang,
      ostTurunOnly: ostTurunOnlyDisplay,
      ostOsBerkurang: ostOsBerkurangDisplay,
      ostTurunPar,
      otherRowsCount,
      otherRowsBalance,
      reconciledNetOst,
      ostDiscrepancy,
      netAgtPar: agtNaikPar - agtTurunPar,
      netOstPar,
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

      {/* Baris Atas: 2 Hero Card Net Klien PAR & Net Ost PAR */}
      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
        <div className="min-w-0 bg-teal-900 px-3.5 py-3 sm:px-4 sm:py-3.5 rounded-xl text-white border border-teal-800 shadow-sm flex flex-col justify-between gap-1.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-semibold text-teal-200">
              Net Klien PAR
            </span>
            <div className="w-7 h-7 sm:w-8 sm:h-8 rounded-lg bg-teal-800/80 border border-teal-500/40 text-teal-200 flex items-center justify-center shrink-0">
              <Users className="w-4 h-4" />
            </div>
          </div>
          <div className="min-w-0">
            <div
              className={`text-2xl sm:text-[26px] font-extrabold font-mono tabular-nums leading-tight ${
                stats.netAgtPar < 0
                  ? 'text-emerald-300'
                  : stats.netAgtPar > 0
                  ? 'text-rose-300'
                  : 'text-white'
              }`}
            >
              {stats.netAgtPar > 0 ? '+' : ''}
              {formatNumberID(stats.netAgtPar)}{' '}
              <span className="text-xs font-sans font-semibold text-teal-200">
                Klien
              </span>
            </div>
            <div className="mt-1.5 pt-1.5 border-t border-teal-800/80 flex items-center justify-between gap-2 text-[11px] sm:text-xs text-teal-200/90">
              <span>Total Klien PAR</span>
              <span className="font-mono font-semibold tabular-nums text-white">
                {ctapTotals.hasData
                  ? `${formatNumberID(ctapTotals.totalKlienPar)} Klien`
                  : '—'}
              </span>
            </div>
          </div>
        </div>

        <div className="min-w-0 bg-teal-900 px-3.5 py-3 sm:px-4 sm:py-3.5 rounded-xl text-white border border-teal-800 shadow-sm flex flex-col justify-between gap-1.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-semibold text-teal-200">
              Net Ost PAR
            </span>
            <div className="w-7 h-7 sm:w-8 sm:h-8 rounded-lg bg-teal-800/80 border border-teal-500/40 text-teal-200 flex items-center justify-center shrink-0">
              <BarChart3 className="w-4 h-4" />
            </div>
          </div>
          <div className="min-w-0">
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
            <div className="mt-1.5 pt-1.5 border-t border-teal-800/80 flex items-center justify-between gap-2 text-[11px] sm:text-xs text-teal-200/90">
              <span>Total Outstanding PAR</span>
              <span className="font-mono font-semibold tabular-nums text-white text-right">
                {ctapTotals.hasData
                  ? formatRupiah(ctapTotals.totalOutstandingPar)
                  : '—'}
              </span>
            </div>
            {filtered.length > 0 && stats.ostDiscrepancy !== 0 && (
              <div className="mt-1.5 rounded-lg bg-amber-400/15 border border-amber-300/40 px-2 py-1.5 text-[10.5px] text-amber-100 space-y-0.5">
                <div className="flex items-center gap-1.5 font-semibold text-amber-200">
                  <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                  <span>
                    Selisih vs (Naik + Turun PAR):{' '}
                    <span className="font-mono tabular-nums font-semibold">
                      {stats.ostDiscrepancy > 0 ? '+' : ''}
                      {formatRupiah(stats.ostDiscrepancy)}
                    </span>
                  </span>
                </div>
                <div className="text-[10px] text-amber-100/90 leading-snug">
                  Hitung Naik + Turun:{' '}
                  <span className="font-mono tabular-nums font-semibold">
                    {stats.reconciledNetOst > 0 ? '+' : ''}
                    {formatRupiah(stats.reconciledNetOst)}
                  </span>
                  {stats.otherRowsCount > 0
                    ? ` · ${formatNumberID(stats.otherRowsCount)} baris kategori lain (${formatRupiah(
                        stats.otherRowsBalance
                      )})`
                    : ' · Periksa tanda +/- nominal pada rincian'}
                </div>
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Baris Bawah: 4 Kartu Pergerakan PAR */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        {/* Agt Naik PAR */}
        <div className="min-w-0 bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-rose-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Agt Naik PAR
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
              <ArrowUp className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div className="min-w-0">
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-rose-600 leading-tight break-words">
              {formatNumberID(stats.agtNaikPar)} Agt
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Kasus baru / naik
            </div>
          </div>
        </div>

        {/* Ost Naik PAR */}
        <div className="min-w-0 bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-rose-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Ost Naik PAR
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
              <TrendingUp className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div className="min-w-0">
            <div className="text-sm sm:text-lg lg:text-xl font-extrabold font-mono tabular-nums text-rose-600 leading-tight break-words">
              {stats.ostNaikPar > 0 ? '+' : ''}
              {formatRupiah(stats.ostNaikPar)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Naik PAR
            </div>
          </div>
        </div>

        {/* Agt Turun PAR */}
        <div className="min-w-0 bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-emerald-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Agt Turun PAR
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
              <ArrowDown className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div className="min-w-0">
            <div className="text-lg sm:text-2xl font-extrabold font-mono tabular-nums text-emerald-600 leading-tight break-words">
              {formatNumberID(stats.agtTurunPar)} Agt
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Kasus selesai / lunas
            </div>
          </div>
        </div>

        {/* Ost Turun PAR (Gabungan Turun PAR + OS Berkurang) */}
        <div className="min-w-0 bg-white p-3.5 sm:p-4 rounded-xl border border-slate-200 border-l-4 border-l-emerald-500 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between gap-2">
          <div className="flex items-start justify-between gap-2">
            <span className="text-[11px] sm:text-xs font-semibold text-slate-500 leading-snug">
              Ost Turun PAR
            </span>
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
              <TrendingDown className="w-4 h-4 sm:w-[18px] sm:h-[18px]" />
            </div>
          </div>
          <div className="min-w-0">
            <div className="text-sm sm:text-lg lg:text-xl font-semibold font-mono tabular-nums text-emerald-600 leading-tight break-words">
              {formatRupiah(stats.ostTurunPar)}
            </div>
            <div className="text-[11px] text-slate-400 font-medium mt-1 leading-snug">
              Penurunan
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
              placeholder="Cari client / CTR / produk / officer..."
              className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none min-h-[38px]"
            />
          </div>
        </div>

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

        <TableFullscreenWrapper
          title="Rincian Kasus PAR"
          subtitle={`${filtered.length} kasus · Kolom pertama & judul terkunci`}
          maxHeightClass="max-h-[500px]"
          tableId="par_rincian"
          defaultSheet="DETAIL PAR"
          defaultStartCol="A"
          defaultEndCol="AV"
          builtinColumns={[
            { key: 'client', defaultLabel: 'Client / Center', colLetter: effectiveParCols.client },
            { key: 'center', defaultLabel: 'Center (Kolom Excel)', colLetter: effectiveParCols.center },
            { key: 'tanggalCair', defaultLabel: 'Tanggal Cair', colLetter: effectiveParCols.tanggalCair },
            { key: 'loanAmount', defaultLabel: 'Loan Amount', colLetter: effectiveParCols.loanAmount },
            { key: 'produk', defaultLabel: 'Produk (Kolom Excel)', colLetter: effectiveParCols.produk },
            { key: 'totalBalance', defaultLabel: 'Total Balance', colLetter: effectiveParCols.totalBalance },
            { key: 'ketPar', defaultLabel: 'Ket PAR (Kolom Excel)', colLetter: effectiveParCols.ketPar },
            { key: 'officerName', defaultLabel: 'Officer Name', colLetter: effectiveParCols.officerName },
            { key: 'meetingDay', defaultLabel: 'Meeting Day (Kolom Excel)', colLetter: effectiveParCols.meetingDay },
            { key: 'poin', defaultLabel: 'Poin', colLetter: effectiveParCols.poin },
            { key: 'tanggal', defaultLabel: 'Tanggal Transaksi (Latar)', colLetter: effectiveParCols.tanggal },
            { key: 'alasanPar', defaultLabel: 'Alasan PAR (Latar)', colLetter: effectiveParCols.alasanPar },
          ]}
          getSaveTableCustomizationExtraConfig={(entry) => {
            if (!entry.useRangeMode && entry.customMapping) {
              const m = entry.customMapping;
              const hasAnyChange = (
                Object.keys(DEFAULT_PAR_COLUMNS) as (keyof ParColumnsConfig)[]
              ).some((k) => m[k] && m[k] !== effectiveParCols[k]);
              if (hasAnyChange) {
                return {
                  parColumns: sanitizeParColumns({
                    ...effectiveParCols,
                    ...(m.client ? { client: m.client } : {}),
                    ...(m.center ? { center: m.center } : {}),
                    ...(m.produk ? { produk: m.produk } : {}),
                    ...(m.tanggalCair ? { tanggalCair: m.tanggalCair } : {}),
                    ...(m.loanAmount ? { loanAmount: m.loanAmount } : {}),
                    ...(m.totalBalance ? { totalBalance: m.totalBalance } : {}),
                    ...(m.ketPar ? { ketPar: m.ketPar } : {}),
                    ...(m.meetingDay ? { meetingDay: m.meetingDay } : {}),
                    ...(m.officerName ? { officerName: m.officerName } : {}),
                    ...(m.poin ? { poin: m.poin } : {}),
                    ...(m.tanggal ? { tanggal: m.tanggal } : {}),
                    ...(m.alasanPar ? { alasanPar: m.alasanPar } : {}),
                  }),
                };
              }
            }
            return undefined;
          }}
          getResetTableCustomizationExtraConfig={() => ({
            parColumns: { ...DEFAULT_PAR_COLUMNS },
          })}
        >
          <table className="w-full min-w-[700px] text-left border-collapse text-xs sm:text-[13px]">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              <tr>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap sticky left-0 z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark min-w-[168px]">
                  {getCustomHeader('par_rincian', 'client', 'Client / Center')}
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap">
                  {getCustomHeader('par_rincian', 'tanggalCair', 'Tanggal Cair')}
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[162px]">
                  {getCustomHeader('par_rincian', 'loanAmount', 'Loan Amount')}
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[170px]">
                  {getCustomHeader('par_rincian', 'totalBalance', 'Total Balance')}
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap">
                  {getCustomHeader('par_rincian', 'officerName', 'Officer Name')}
                </th>
                <th className="py-3 px-3.5 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap min-w-[82px]">
                  {getCustomHeader('par_rincian', 'poin', 'Poin')}
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-800">
              {filtered.length === 0 ? (
                <tr>
                  <td colSpan={6} className="py-10 text-center text-slate-400">
                    {mappedRows.length === 0
                      ? 'Data belum tersedia'
                      : 'Tidak ada data PAR yang sesuai.'}
                  </td>
                </tr>
              ) : (
                filtered.map((item, idx) => {
                  const balColor =
                    item.totalBalance < 0
                      ? 'text-teal-700 font-extrabold'
                      : item.totalBalance > 0
                      ? 'text-rose-600 font-extrabold'
                      : 'text-slate-700 font-semibold';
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
                      className="group hover:bg-rose-50/30 transition-colors"
                    >
                      <td className="py-3 px-3.5 text-center sticky left-0 z-10 bg-white group-hover:bg-rose-50 border-r border-slate-200/80 sticky-col-shadow">
                        <div className="font-bold text-slate-900">
                          {item.clientName}
                        </div>
                        <div className="text-[11px] font-semibold tabular-nums text-slate-500 mt-0.5">
                          {formatCtrLabel(item.ctr)}
                        </div>
                      </td>
                      <td className="py-3 px-3.5 text-center whitespace-nowrap">
                        <TwoLineDateCell value={item.rawTglCair} />
                      </td>
                      <td className="py-3 px-3.5 text-right whitespace-nowrap">
                        <div className="text-[15px] sm:text-base tabular-nums tracking-[-0.015em] font-bold text-slate-900 leading-snug">
                          {formatRupiah(item.loanAmt)}
                        </div>
                        <div className="text-[11px] font-medium text-slate-500 mt-0.5 leading-snug">
                          {item.produk || '-'}
                        </div>
                      </td>
                      <td className="py-3 px-3.5 text-right whitespace-nowrap">
                        <div
                          className={`text-[15px] sm:text-base tabular-nums tracking-[-0.015em] ${balColor} leading-snug`}
                        >
                          {balPrefix}
                          {formatRupiah(item.totalBalance)}
                        </div>
                        <div className="mt-1">
                          <span
                            className={`inline-block px-1.5 py-0.5 rounded border text-[10px] font-bold leading-none ${ketStyle}`}
                          >
                            {item.ketPar || '-'}
                          </span>
                        </div>
                      </td>
                      <td className="py-3 px-3.5 text-center whitespace-nowrap">
                        <div className="font-semibold text-slate-800 leading-snug">
                          {item.officerName}
                        </div>
                        <div className="text-[11px] font-medium text-slate-500 mt-0.5 leading-snug">
                          {item.meetingDay || '-'}
                        </div>
                      </td>
                      <td className="py-3 px-3.5 text-center text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] text-slate-900 whitespace-nowrap">
                        {item.poin || '-'}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
            {filtered.length > 0 && (
              <tfoot className="bg-[#08383d] text-white font-extrabold border-t-2 border-cyan-700 sticky bottom-0 z-20">
                <tr>
                  <td className="py-3.5 px-3.5 text-center whitespace-nowrap sticky left-0 z-30 bg-[#08383d] border-r border-cyan-800/70 sticky-col-shadow-dark">
                    TOTAL ({filtered.length} Kasus)
                  </td>
                  <td className="py-3.5 px-3.5" />
                  <td className="py-3.5 px-3.5 text-right text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap">
                    {formatRupiah(stats.sumLoan)}
                  </td>
                  <td
                    className={`py-3.5 px-3.5 text-right text-[15px] sm:text-base font-extrabold tabular-nums tracking-[-0.015em] whitespace-nowrap ${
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
                  <td colSpan={2} className="py-3.5 px-3.5 text-center text-cyan-200">
                    —
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </TableFullscreenWrapper>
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

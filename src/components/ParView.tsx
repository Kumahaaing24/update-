import { useMemo, useState } from 'react';
import type { ExcelSheetsMap, UserProfile } from '../types/branch';
import { getStaffAccessFilter, matchesStaffFilter } from '../utils/excelParser';
import {
  formatExcelDate,
  formatNumberID,
  formatRupiah,
  parseNumericValue,
} from '../utils/formatters';
import { DetailParBulananSection } from './DetailParBulananSection';

interface ParViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
}

export function ParView({ sheets, profile }: ParViewProps) {
  const [searchQuery, setSearchQuery] = useState<string>('');
  const staffFilterName = useMemo(() => getStaffAccessFilter(profile), [profile]);

  const mappedRows = useMemo(() => {
    const rawRows = sheets['DETAIL PAR'] || [];
    return rawRows
      .map((r) => {
        const cols = Array.isArray(r._cols) ? r._cols : [];
        const ctr = String(
          cols[2] !== undefined && cols[2] !== ''
            ? cols[2]
            : r['Center ID'] || '-'
        ).trim();
        const clientName = String(
          cols[4] !== undefined && cols[4] !== ''
            ? cols[4]
            : r['Client Name'] || ''
        ).trim();
        const produk = String(
          cols[6] !== undefined && cols[6] !== ''
            ? cols[6]
            : r['Product Name'] || '-'
        ).trim();
        const loanAmt = parseNumericValue(
          cols[8] !== undefined && cols[8] !== ''
            ? cols[8]
            : r['Loan Amount'] || 0
        );
        const rawTglCair =
          cols[10] !== undefined && cols[10] !== ''
            ? cols[10]
            : r['Disburse Date'] || r['Disburse\nDate'] || '';
        const totalBalance = parseNumericValue(
          cols[34] !== undefined && cols[34] !== ''
            ? cols[34]
            : r['Total Balance'] || 0
        );
        const ketPar = String(
          cols[35] !== undefined && cols[35] !== ''
            ? cols[35]
            : r['Ket PAR'] || r['KET PAR'] || '-'
        ).trim();
        const meetingDay = String(
          cols[36] !== undefined && cols[36] !== ''
            ? cols[36]
            : r['Meeting Day'] || r['MEETING DAY'] || '-'
        ).trim();
        const officerName = String(
          cols[38] !== undefined && cols[38] !== ''
            ? cols[38]
            : r['Officer Name'] || r['OFFICER NAME'] || r['Nama Staf'] || r['NAMA STAF'] || '-'
        ).trim();

        return {
          clientName,
          ctr,
          produk,
          tglCair: formatExcelDate(rawTglCair),
          loanAmt,
          totalBalance,
          ketPar,
          meetingDay,
          officerName,
        };
      })
      .filter(
        (item) =>
          item.clientName !== '' &&
          item.clientName.toUpperCase() !== 'TOTAL' &&
          matchesStaffFilter(item.officerName, staffFilterName)
      );
  }, [sheets, staffFilterName]);

  const filtered = useMemo(() => {
    const q = searchQuery.toLowerCase();
    return mappedRows.filter(
      (item) =>
        item.clientName.toLowerCase().includes(q) ||
        item.ctr.toLowerCase().includes(q) ||
        item.produk.toLowerCase().includes(q) ||
        item.ketPar.toLowerCase().includes(q) ||
        item.meetingDay.toLowerCase().includes(q) ||
        item.officerName.toLowerCase().includes(q)
    );
  }, [mappedRows, searchQuery]);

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

      {/* Net Agt & Net Ost Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
        <div className="bg-[#0f5c63] p-5 rounded-2xl text-white">
          <div className="text-xs font-semibold text-cyan-200">
            Net Agt PAR
          </div>
          <div
            className={`text-2xl font-extrabold font-mono tabular-nums mt-1.5 ${
              stats.netAgtPar < 0
                ? 'text-teal-300'
                : stats.netAgtPar > 0
                ? 'text-rose-300'
                : 'text-white'
            }`}
          >
            {stats.netAgtPar > 0 ? '+' : ''}
            {formatNumberID(stats.netAgtPar)}{' '}
            <span className="text-xs font-sans font-normal text-cyan-200">
              Agt
            </span>
          </div>
        </div>

        <div className="bg-[#0f5c63] p-5 rounded-2xl text-white">
          <div className="text-xs font-semibold text-cyan-200">
            Net Ost PAR
          </div>
          <div
            className={`text-2xl font-extrabold font-mono tabular-nums mt-1.5 ${
              stats.netOstPar < 0
                ? 'text-teal-300'
                : stats.netOstPar > 0
                ? 'text-rose-300'
                : 'text-white'
            }`}
          >
            {stats.netOstPar > 0 ? '+' : ''}
            {formatRupiah(stats.netOstPar)}
          </div>
        </div>
      </div>

      {/* 4 Breakdown Cards */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <div className="bg-white p-4 rounded-2xl border border-slate-200/80">
          <div className="text-xs text-slate-500">Agt Naik PAR</div>
          <div className="text-xl font-extrabold font-mono tabular-nums text-rose-600 mt-1">
            {formatNumberID(stats.agtNaikPar)} Agt
          </div>
        </div>
        <div className="bg-white p-4 rounded-2xl border border-slate-200/80">
          <div className="text-xs text-slate-500">Ost Naik PAR</div>
          <div className="text-lg font-extrabold font-mono tabular-nums text-rose-600 mt-1">
            {stats.ostNaikPar > 0 ? '+' : ''}
            {formatRupiah(stats.ostNaikPar)}
          </div>
        </div>
        <div className="bg-white p-4 rounded-2xl border border-slate-200/80">
          <div className="text-xs text-slate-500">Agt Turun PAR</div>
          <div className="text-xl font-extrabold font-mono tabular-nums text-teal-700 mt-1">
            {formatNumberID(stats.agtTurunPar)} Agt
          </div>
        </div>
        <div className="bg-white p-4 rounded-2xl border border-slate-200/80">
          <div className="text-xs text-slate-500">Ost Turun PAR</div>
          <div className="text-lg font-extrabold font-mono tabular-nums text-teal-700 mt-1">
            {formatRupiah(stats.ostTurunPar)}
          </div>
        </div>
      </div>

      {/* Tabel Kasus PAR */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
            Rincian Kasus PAR ({filtered.length})
          </h2>
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Cari client / ctr / produk / officer..."
            className="text-xs px-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none w-full sm:w-64 min-h-[38px]"
          />
        </div>

        <div className="table-scroll-x rounded-xl border border-slate-200 max-h-[500px]">
          <table className="w-full min-w-[740px] text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-10">
              <tr>
                <th className="py-3 px-3 font-bold">Client / Ctr</th>
                <th className="py-3 px-3 font-bold">Produk</th>
                <th className="py-3 px-3 font-bold text-center">Tgl Cair</th>
                <th className="py-3 px-3 font-bold text-right">Loan Amount</th>
                <th className="py-3 px-3 font-bold text-right">Total Balance</th>
                <th className="py-3 px-3 font-bold text-center">Ket PAR</th>
                <th className="py-3 px-3 font-bold text-center">Meeting Day</th>
                <th className="py-3 px-3 font-bold">Officer Name</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filtered.length === 0 ? (
                <tr>
                  <td colSpan={8} className="py-10 text-center text-slate-400">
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
                      <td className="py-2.5 px-3 text-center text-slate-600 whitespace-nowrap font-mono">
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
                  <td colSpan={3} className="py-3 px-3 text-center text-cyan-200">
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
        staffFilterName={staffFilterName}
      />
    </section>
  );
}

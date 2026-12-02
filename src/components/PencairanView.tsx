import { useMemo, useState } from 'react';
import type {
  ExcelSheetsMap,
  PencairanFilter,
  UserProfile,
} from '../types/branch';
import { getStaffAccessFilter, matchesStaffFilter } from '../utils/excelParser';
import {
  formatExcelDateWithWeekday,
  formatRupiah,
  parseNumericValue,
} from '../utils/formatters';

interface PencairanViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
}

export function PencairanView({ sheets, profile }: PencairanViewProps) {
  const [filterType, setFilterType] = useState<PencairanFilter>('ALL');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const staffFilterName = useMemo(() => getStaffAccessFilter(profile), [profile]);

  const mappedRows = useMemo(() => {
    const rawRows = sheets['DETAIL PENCAIRAN DAN TPK'] || [];
    return rawRows
      .map((r) => {
        const cols = Array.isArray(r._cols) ? r._cols : [];
        const center = String(
          cols[0] !== undefined && cols[0] !== ''
            ? cols[0]
            : r['CenterID'] || r['Center ID'] || '-'
        ).trim();
        const namaAnggota = String(
          cols[5] !== undefined && cols[5] !== ''
            ? cols[5]
            : r['Nama Anggota'] || ''
        ).trim();
        const namaStaf = String(
          cols[6] !== undefined && cols[6] !== ''
            ? cols[6]
            : r['Officer Name'] || r['OFFICER NAME'] || r['Nama Staf'] || r['NAMA STAF'] || '-'
        ).trim();
        const jwRaw =
          r['Jk_Waktu'] !== undefined && r['Jk_Waktu'] !== ''
            ? r['Jk_Waktu']
            : r['JW'] !== undefined && r['JW'] !== ''
            ? r['JW']
            : cols[16] !== undefined && cols[16] !== ''
            ? cols[16]
            : '-';
        const jw = String(jwRaw).trim() || '-';
        const rawTgl =
          cols[7] !== undefined && cols[7] !== ''
            ? cols[7]
            : r['Disburse Date'] || r['Disburse \nDate'] || '';
        const produkColI = String(
          cols[8] !== undefined && cols[8] !== ''
            ? cols[8]
            : r['Product Name'] || ''
        ).trim();
        const ketKhususColS = String(
          cols[18] !== undefined && cols[18] !== ''
            ? cols[18]
            : r['Jenis Top Up'] || ''
        ).trim();
        const statusPinjaman = String(
          cols[11] !== undefined && cols[11] !== ''
            ? cols[11]
            : r['Status Pinjaman'] ||
              r['STATUS PINJAMAN'] ||
              r['Status'] ||
              r['STATUS'] ||
              r['Status Pencairan'] ||
              ''
        )
          .replace(/\s+/g, ' ')
          .trim();
        const isBatalRealisasi =
          statusPinjaman.toLowerCase() === 'batal realisasi';

        const jmlPencairan = parseNumericValue(
          cols[19] !== undefined && cols[19] !== ''
            ? cols[19]
            : r['Jumlah Pencairan'] || r['Loan Amount'] || 0
        );
        const osPokok = parseNumericValue(
          cols[21] !== undefined && cols[21] !== ''
            ? cols[21]
            : r['OS Pokok'] || r['OS Pokok TPK'] || 0
        );
        const rawNetDisburse = parseNumericValue(
          cols[22] !== undefined && cols[22] !== ''
            ? cols[22]
            : r['Net Disburse'] || 0
        );
        const netDisburse = isBatalRealisasi ? 0 : rawNetDisburse;

        return {
          center,
          namaAnggota,
          namaStaf,
          jw,
          tglCair: formatExcelDateWithWeekday(rawTgl),
          produkColI,
          ketKhususColS,
          statusPinjaman,
          isBatalRealisasi,
          jmlPencairan,
          osPokok,
          netDisburse,
        };
      })
      .filter(
        (item) =>
          item.namaAnggota !== '' &&
          item.namaAnggota.toUpperCase() !== 'TOTAL' &&
          matchesStaffFilter(item.namaStaf, staffFilterName)
      );
  }, [sheets, staffFilterName]);

  const filtered = useMemo(() => {
    const categoryFiltered = mappedRows.filter((item) => {
      if (filterType === 'NON_UMUM') {
        const p = item.produkColI.toUpperCase();
        return p !== '' && p !== 'P.UMUM';
      }
      if (filterType === 'KHUSUS') {
        const k = item.ketKhususColS.toUpperCase();
        return k.includes('KHUSUS');
      }
      return true;
    });

    const q = searchQuery.toLowerCase();
    return categoryFiltered.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.produkColI.toLowerCase().includes(q) ||
        item.ketKhususColS.toLowerCase().includes(q) ||
        item.statusPinjaman.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q) ||
        item.jw.toLowerCase().includes(q)
    );
  }, [mappedRows, filterType, searchQuery]);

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
        <div className="bg-white p-4 rounded-2xl border border-slate-200/80">
          <div className="text-xs text-slate-500">Jumlah Realisasi</div>
          <div className="text-xl font-extrabold font-mono tabular-nums text-slate-900 mt-1">
            {filtered.length} Agt
          </div>
        </div>
        <div className="bg-white p-4 rounded-2xl border border-slate-200/80">
          <div className="text-xs text-slate-500">Total Jumlah Pencairan</div>
          <div className="text-lg font-extrabold font-mono tabular-nums text-[#0f5c63] mt-1">
            {formatRupiah(sumJmlPencairan)}
          </div>
        </div>
        <div className="bg-white p-4 rounded-2xl border border-slate-200/80">
          <div className="text-xs text-slate-500">Total OS Pokok</div>
          <div className="text-lg font-extrabold font-mono tabular-nums text-amber-700 mt-1">
            {formatRupiah(sumOsPokok)}
          </div>
        </div>
        <div className="bg-white p-4 rounded-2xl border border-slate-200/80">
          <div className="text-xs text-slate-500">Total Net Disburse</div>
          <div className="text-lg font-extrabold font-mono tabular-nums text-teal-700 mt-1">
            {formatRupiah(sumNetDisburse)}
          </div>
        </div>
      </div>

      {/* Tabel Pencairan */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
            Daftar Pencairan — {labelMap[filterType]} ({filtered.length})
          </h2>
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Cari anggota / center / staf..."
            className="text-xs px-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none w-full sm:w-64 min-h-[38px]"
          />
        </div>

        <div className="table-scroll-x rounded-xl border border-slate-200 max-h-[500px]">
          <table className="w-full min-w-[860px] text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-10">
              <tr>
                <th className="py-3 px-3 font-bold text-center w-16">Center</th>
                <th className="py-3 px-3 font-bold">Nama Anggota</th>
                <th className="py-3 px-3 font-bold">Jenis Pinjaman</th>
                <th className="py-3 px-3 font-bold">Status Pinjaman</th>
                <th className="py-3 px-3 font-bold">Nama Staf</th>
                <th className="py-3 px-2.5 font-bold text-center w-14">JW</th>
                <th className="py-3 px-3 font-bold text-center">Hari / Tgl Cair</th>
                <th className="py-3 px-3 font-bold text-right">Jumlah Pencairan</th>
                <th className="py-3 px-3 font-bold text-right">OS Pokok</th>
                <th className="py-3 px-3 font-bold text-right">Net Disburse</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filtered.length === 0 ? (
                <tr>
                  <td colSpan={10} className="py-10 text-center text-slate-400">
                    Tidak ada data pencairan pada kategori ini.
                  </td>
                </tr>
              ) : (
                filtered.map((item, idx) => (
                  <tr
                    key={`${item.center}_${item.namaAnggota}_${idx}`}
                    className="hover:bg-teal-50/40 transition-colors"
                  >
                    <td className="py-2.5 px-3 text-center font-mono font-bold text-slate-700">
                      {item.center}
                    </td>
                    <td className="py-2.5 px-3 font-bold text-slate-900">
                      {item.namaAnggota}
                    </td>
                    <td className="py-2.5 px-3 text-slate-700 font-medium whitespace-nowrap">
                      <div className="leading-snug">{item.produkColI || '-'}</div>
                      {item.ketKhususColS ? (
                        <div className="text-[11px] text-teal-700 font-semibold leading-snug">
                          {item.ketKhususColS}
                        </div>
                      ) : null}
                    </td>
                    <td
                      className={`py-2.5 px-3 whitespace-nowrap ${
                        item.isBatalRealisasi
                          ? 'text-rose-600 font-bold'
                          : 'text-slate-700 font-medium'
                      }`}
                    >
                      {item.statusPinjaman || '-'}
                    </td>
                    <td className="py-2.5 px-3 text-slate-700 font-medium">
                      {item.namaStaf}
                    </td>
                    <td className="py-2.5 px-2.5 text-center font-mono font-semibold text-slate-700">
                      {item.jw}
                    </td>
                    <td className="py-2.5 px-3 text-center text-slate-600 whitespace-nowrap font-mono">
                      {item.tglCair}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono tabular-nums font-bold text-slate-900 whitespace-nowrap">
                      {formatRupiah(item.jmlPencairan)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono tabular-nums font-semibold text-amber-700 whitespace-nowrap">
                      {formatRupiah(item.osPokok)}
                    </td>
                    <td
                      className={`py-2.5 px-3 text-right font-mono tabular-nums font-extrabold whitespace-nowrap ${
                        item.isBatalRealisasi ? 'text-slate-400' : 'text-[#0f5c63]'
                      }`}
                    >
                      {formatRupiah(item.netDisburse)}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
            {filtered.length > 0 && (
              <tfoot className="bg-[#08383d] text-white font-extrabold border-t-2 border-cyan-700 sticky bottom-0">
                <tr>
                  <td colSpan={7} className="py-3 px-3 text-left">
                    TOTAL ({filtered.length} Anggota)
                  </td>
                  <td className="py-3 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                    {formatRupiah(sumJmlPencairan)}
                  </td>
                  <td className="py-3 px-3 text-right font-mono tabular-nums whitespace-nowrap">
                    {formatRupiah(sumOsPokok)}
                  </td>
                  <td className="py-3 px-3 text-right font-mono tabular-nums text-teal-300 whitespace-nowrap">
                    {formatRupiah(sumNetDisburse)}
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

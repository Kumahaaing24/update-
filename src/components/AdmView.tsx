import { useMemo, useState } from 'react';
import { Search } from 'lucide-react';
import type {
  AdmChecklistMap,
  ExcelSheetsMap,
  UserProfile,
} from '../types/branch';
import { getStaffAccessFilter, matchesStaffFilter } from '../utils/excelParser';
import { formatExcelDateWithWeekday } from '../utils/formatters';

interface AdmViewProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  admChecklist: AdmChecklistMap;
  onToggleDone: (
    rowKey: string,
    isChecked: boolean,
    category: string,
    anggota: string,
    center: string,
    staffName: string,
    systemNote: string
  ) => void;
  onUpdateManualNote: (rowKey: string, note: string) => void;
}

const ID_WEEKDAYS = [
  'Minggu',
  'Senin',
  'Selasa',
  'Rabu',
  'Kamis',
  'Jumat',
  'Sabtu',
];

const ID_SHORT_MONTHS = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'Mei',
  'Jun',
  'Jul',
  'Agu',
  'Sep',
  'Okt',
  'Nov',
  'Des',
];

const ID_MONTH_MAP: Record<string, number> = {
  jan: 0,
  feb: 1,
  mar: 2,
  apr: 3,
  mei: 4,
  may: 4,
  jun: 5,
  jul: 6,
  agu: 7,
  aug: 7,
  sep: 8,
  okt: 9,
  oct: 9,
  nov: 10,
  des: 11,
  dec: 11,
};

function formatAdmDateWithWeekday(val: unknown): string {
  if (val === null || val === undefined || val === '') return '-';

  const formatParts = (year: number, monthIdx: number, day: number): string => {
    const dt = new Date(Date.UTC(year, monthIdx, day));
    if (Number.isNaN(dt.getTime())) return '-';
    const weekday = ID_WEEKDAYS[dt.getUTCDay()];
    const dd = String(dt.getUTCDate()).padStart(2, '0');
    const mmm = ID_SHORT_MONTHS[dt.getUTCMonth()];
    return `${weekday}, ${dd} ${mmm} ${dt.getUTCFullYear()}`;
  };

  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
    if (!Number.isNaN(dt.getTime())) {
      return formatParts(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate());
    }
  }

  const raw = String(val).replace(/\s+/g, ' ').trim();
  if (!raw || raw === '-') return '-';

  if (/^\d{5}$/.test(raw)) {
    const serial = parseInt(raw, 10);
    if (serial > 20000 && serial < 90000) {
      const dt = new Date(Math.round((serial - 25569) * 86400 * 1000));
      if (!Number.isNaN(dt.getTime())) {
        return formatParts(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate());
      }
    }
  }

  const hasWeekday = ID_WEEKDAYS.some((day) =>
    raw.toLowerCase().startsWith(`${day.toLowerCase()},`)
  );
  if (hasWeekday) return raw;

  const textMatch = raw.match(/^(\d{1,2})\s+([A-Za-z]{3,})\s+(\d{4})$/);
  if (textMatch) {
    const dayNum = parseInt(textMatch[1], 10);
    const monIdx = ID_MONTH_MAP[textMatch[2].slice(0, 3).toLowerCase()];
    const yearNum = parseInt(textMatch[3], 10);
    if (monIdx !== undefined && !Number.isNaN(dayNum) && !Number.isNaN(yearNum)) {
      return formatParts(yearNum, monIdx, dayNum);
    }
  }

  const slashMatch = raw.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (slashMatch) {
    const dayNum = parseInt(slashMatch[1], 10);
    const monNum = parseInt(slashMatch[2], 10) - 1;
    const yearNum = parseInt(slashMatch[3], 10);
    if (monNum >= 0 && monNum <= 11 && !Number.isNaN(dayNum) && !Number.isNaN(yearNum)) {
      return formatParts(yearNum, monNum, dayNum);
    }
  }

  const isoMatch = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoMatch) {
    const yearNum = parseInt(isoMatch[1], 10);
    const monNum = parseInt(isoMatch[2], 10) - 1;
    const dayNum = parseInt(isoMatch[3], 10);
    if (monNum >= 0 && monNum <= 11) {
      return formatParts(yearNum, monNum, dayNum);
    }
  }

  const parsed = new Date(raw);
  if (!Number.isNaN(parsed.getTime()) && raw.length >= 8) {
    return formatParts(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
  }

  return raw;
}

export function AdmView({
  sheets,
  profile,
  admChecklist,
  onToggleDone,
  onUpdateManualNote,
}: AdmViewProps) {
  const [admStaffFilter, setAdmStaffFilter] = useState<string>('ALL');
  const [admCategoryFilter, setAdmCategoryFilter] = useState<string>('ALL');
  const [admSearchQuery, setAdmSearchQuery] = useState<string>('');
  const [searchMon, setSearchMon] = useState<string>('');
  const staffFilterName = useMemo(() => getStaffAccessFilter(profile), [profile]);

  const validAdm = useMemo(() => {
    const admRows = sheets['ADM'] || [];
    return admRows
      .map((r, idx) => {
        const cols = Array.isArray(r._cols) ? r._cols : [];
        const namaStaf = String(
          cols[1] !== undefined && cols[1] !== ''
            ? cols[1]
            : r['NAMA STAF '] || r['NAMA STAF'] || r['Nama Staf'] || ''
        ).trim();
        const namaAnggota = String(
          cols[2] !== undefined && cols[2] !== ''
            ? cols[2]
            : r['NAMA ANGGOTA '] || r['NAMA ANGGOTA'] || ''
        ).trim();
        const center = String(
          cols[3] !== undefined && cols[3] !== ''
            ? cols[3]
            : r['CENTER'] || '-'
        ).trim();
        const rawTgl =
          cols[4] !== undefined && cols[4] !== ''
            ? cols[4]
            : r['TANGGAL'] || '';
        const keterangan = String(
          cols[5] !== undefined && cols[5] !== ''
            ? cols[5]
            : r['KETERANAN'] || r['KETERANGAN'] || '-'
        ).trim();
        const rowKey = `ADM_${idx}_${namaAnggota}_${center}`.replace(
          /[^a-zA-Z0-9_]/g,
          '_'
        );
        const checkState = admChecklist[rowKey] || { done: false, note: '' };

        return {
          rowKey,
          namaAnggota,
          center,
          hariTgl: formatAdmDateWithWeekday(rawTgl),
          keterangan,
          namaStaf,
          done: Boolean(checkState.done),
          manualNote: checkState.note || '',
        };
      })
      .filter(
        (item) =>
          item.namaStaf !== '' &&
          item.namaAnggota !== '' &&
          matchesStaffFilter(item.namaStaf, staffFilterName)
      );
  }, [sheets, admChecklist, staffFilterName]);

  const admStaffOptions = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    validAdm.forEach((item) => {
      const upper = item.namaStaf.toUpperCase();
      if (!seen.has(upper)) {
        seen.add(upper);
        list.push(item.namaStaf);
      }
    });
    return list;
  }, [validAdm]);

  const admCategoryOptions = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    validAdm.forEach((item) => {
      const clean = item.keterangan.trim();
      const upper = clean.toUpperCase();
      if (clean && clean !== '-' && !seen.has(upper)) {
        seen.add(upper);
        list.push(clean);
      }
    });
    return list;
  }, [validAdm]);

  const filteredAdm = useMemo(() => {
    const q = admSearchQuery.trim().toLowerCase();
    return validAdm.filter((item) => {
      if (
        admStaffFilter !== 'ALL' &&
        item.namaStaf.toUpperCase() !== admStaffFilter.toUpperCase()
      ) {
        return false;
      }
      if (admCategoryFilter === 'STATUS_BELUM' && item.done) {
        return false;
      }
      if (admCategoryFilter === 'STATUS_SELESAI' && !item.done) {
        return false;
      }
      if (
        admCategoryFilter.startsWith('CAT:') &&
        item.keterangan.toUpperCase() !==
          admCategoryFilter.slice(4).toUpperCase()
      ) {
        return false;
      }
      if (q) {
        const hit =
          item.namaAnggota.toLowerCase().includes(q) ||
          item.center.toLowerCase().includes(q) ||
          item.keterangan.toLowerCase().includes(q) ||
          item.namaStaf.toLowerCase().includes(q) ||
          item.hariTgl.toLowerCase().includes(q) ||
          item.manualNote.toLowerCase().includes(q);
        if (!hit) return false;
      }
      return true;
    });
  }, [validAdm, admStaffFilter, admCategoryFilter, admSearchQuery]);

  const filteredMon = useMemo(() => {
    const monRows = sheets['DETAIL MONITORING'] || [];
    const mapped = monRows
      .map((r, idx) => {
        const cols = Array.isArray(r._cols) ? r._cols : [];
        const center = String(
          cols[5] !== undefined && cols[5] !== ''
            ? cols[5]
            : r['Ctr.'] || r['Ctr'] || '-'
        ).trim();
        const namaAnggota = String(
          cols[4] !== undefined && cols[4] !== ''
            ? cols[4]
            : r['Nama Anggota'] || ''
        ).trim();
        const rawTglCair =
          cols[7] !== undefined && cols[7] !== ''
            ? cols[7]
            : r['Tgl. Pencairan'] || '';
        const hari = String(
          cols[14] !== undefined && cols[14] !== ''
            ? cols[14]
            : r['HARI MINGGON'] || '-'
        ).trim();
        const namaStaf = String(
          cols[13] !== undefined && cols[13] !== ''
            ? cols[13]
            : r['Nama Staf'] || r['NAMA STAF'] || r['Officer Name'] || '-'
        ).trim();
        const rowKey = `MON_${idx}_${namaAnggota}_${center}`.replace(
          /[^a-zA-Z0-9_]/g,
          '_'
        );
        const checkState = admChecklist[rowKey] || { done: false, note: '' };

        return {
          rowKey,
          center,
          namaAnggota,
          tglCair: formatExcelDateWithWeekday(rawTglCair),
          hari: hari.startsWith('=') ? '-' : hari,
          namaStaf,
          done: Boolean(checkState.done),
          manualNote: checkState.note || '',
        };
      })
      .filter(
        (item) =>
          item.namaAnggota !== '' &&
          item.namaAnggota.toUpperCase() !== 'TOTAL' &&
          matchesStaffFilter(item.namaStaf, staffFilterName)
      );

    const q = searchMon.toLowerCase();
    return mapped.filter(
      (item) =>
        item.namaAnggota.toLowerCase().includes(q) ||
        item.center.toLowerCase().includes(q) ||
        item.hari.toLowerCase().includes(q) ||
        item.namaStaf.toLowerCase().includes(q)
    );
  }, [sheets, admChecklist, searchMon, staffFilterName]);

  const doneAdmCount = filteredAdm.filter((i) => i.done).length;

  return (
    <section className="animate-view space-y-5">
      <div>
        <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
          Detail Administrasi &amp; Monitoring
        </h1>
        {staffFilterName && (
          <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
            Detail kekurangan yang harus dilengkapi oleh staf atas nama{' '}
            {staffFilterName}
          </p>
        )}
      </div>

      {/* Tabel 1: Detail Kekurangan ADM */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
            Detail Kekurangan ADM
          </h2>
          <span className="text-xs font-mono font-bold text-amber-800">
            {doneAdmCount}/{filteredAdm.length} selesai
          </span>
        </div>

        {/* Kontrol Filter Data Kekurangan ADM */}
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
          <div>
            <label
              htmlFor="adm-staff-filter"
              className="block text-[11px] font-bold text-slate-600 mb-1"
            >
              Nama Staf
            </label>
            <select
              id="adm-staff-filter"
              value={admStaffFilter}
              onChange={(e) => setAdmStaffFilter(e.target.value)}
              className="w-full text-xs font-semibold px-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none bg-white text-slate-800 min-h-[38px]"
            >
              <option value="ALL">Semua Staf</option>
              {admStaffOptions.map((st) => (
                <option key={st} value={st}>
                  {st}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label
              htmlFor="adm-category-filter"
              className="block text-[11px] font-bold text-slate-600 mb-1"
            >
              Kategori / Status ADM
            </label>
            <select
              id="adm-category-filter"
              value={admCategoryFilter}
              onChange={(e) => setAdmCategoryFilter(e.target.value)}
              className="w-full text-xs font-semibold px-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none bg-white text-slate-800 min-h-[38px]"
            >
              <option value="ALL">Semua Kategori &amp; Status</option>
              <optgroup label="Status Penyelesaian">
                <option value="STATUS_BELUM">Status: Belum Selesai</option>
                <option value="STATUS_SELESAI">Status: Selesai</option>
              </optgroup>
              {admCategoryOptions.length > 0 && (
                <optgroup label="Jenis Kekurangan ADM">
                  {admCategoryOptions.map((cat) => (
                    <option key={cat} value={`CAT:${cat}`}>
                      {cat}
                    </option>
                  ))}
                </optgroup>
              )}
            </select>
          </div>

          <div>
            <label
              htmlFor="adm-search-input"
              className="block text-[11px] font-bold text-slate-600 mb-1"
            >
              Pencarian Cepat
            </label>
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                id="adm-search-input"
                type="text"
                value={admSearchQuery}
                onChange={(e) => setAdmSearchQuery(e.target.value)}
                placeholder="Cari anggota / majelis / jenis kekurangan..."
                className="w-full text-xs pl-8 pr-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none min-h-[38px]"
              />
            </div>
          </div>
        </div>

        <div className="table-scroll-x rounded-xl border border-slate-200">
          <table className="w-full min-w-[760px] text-left border-collapse text-xs">
            <thead className="bg-amber-600 text-white">
              <tr>
                <th className="py-3 px-4 font-bold">Nama Anggota</th>
                <th className="py-3 px-4 font-bold text-center">Center</th>
                <th className="py-3 px-4 font-bold text-center">Hari / Tgl</th>
                <th className="py-3 px-4 font-bold">Keterangan</th>
                <th className="py-3 px-4 font-bold">Nama Staf</th>
                <th className="py-3 px-4 font-bold">Keterangan Manual</th>
                <th className="py-3 px-4 font-bold text-center">Status</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredAdm.length === 0 ? (
                <tr>
                  <td colSpan={7} className="py-8 text-center text-slate-400">
                    {validAdm.length === 0
                      ? 'Tidak ada kekurangan administrasi tercatat.'
                      : 'Tidak ada data kekurangan ADM yang sesuai filter.'}
                  </td>
                </tr>
              ) : (
                filteredAdm.map((item) => (
                  <tr
                    key={item.rowKey}
                    className={
                      item.done
                        ? 'bg-teal-50/60 transition-colors'
                        : 'hover:bg-amber-50/40 transition-colors'
                    }
                  >
                    <td
                      className={`py-2.5 px-4 font-bold ${
                        item.done ? 'line-through text-slate-400' : 'text-slate-900'
                      }`}
                    >
                      {item.namaAnggota}
                    </td>
                    <td className="py-2.5 px-4 text-center font-mono">
                      {item.center}
                    </td>
                    <td className="py-2.5 px-4 text-center whitespace-nowrap font-mono">
                      {item.hariTgl}
                    </td>
                    <td className="py-2.5 px-4">
                      <span
                        className={`inline-block px-2 py-0.5 rounded-md font-semibold ${
                          item.done
                            ? 'bg-teal-100 text-teal-800'
                            : 'bg-amber-100 text-amber-800'
                        }`}
                      >
                        {item.keterangan}
                      </span>
                    </td>
                    <td className="py-2.5 px-4 font-semibold text-slate-800">
                      {item.namaStaf}
                    </td>
                    <td className="py-2 px-3">
                      <input
                        type="text"
                        value={item.manualNote}
                        onChange={(e) =>
                          onUpdateManualNote(item.rowKey, e.target.value)
                        }
                        placeholder="Catatan manual..."
                        className="w-full min-w-[140px] text-xs px-2.5 py-1.5 rounded-lg border border-slate-200 bg-white focus:border-teal-700 outline-none"
                      />
                    </td>
                    <td className="py-2.5 px-4 text-center">
                      <label className="inline-flex items-center justify-center gap-1.5 cursor-pointer select-none">
                        <input
                          type="checkbox"
                          checked={item.done}
                          onChange={(e) =>
                            onToggleDone(
                              item.rowKey,
                              e.target.checked,
                              'Kekurangan Adm',
                              item.namaAnggota,
                              item.center,
                              item.namaStaf,
                              item.keterangan
                            )
                          }
                          className="w-4 h-4 accent-teal-700 rounded cursor-pointer"
                        />
                        <span
                          className={`text-xs font-bold ${
                            item.done ? 'text-teal-700' : 'text-slate-500'
                          }`}
                        >
                          {item.done ? 'Selesai' : 'Belum'}
                        </span>
                      </label>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Tabel 2: Monitoring */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
            Monitoring
          </h2>
          <input
            type="text"
            value={searchMon}
            onChange={(e) => setSearchMon(e.target.value)}
            placeholder="Cari anggota / center / hari / staf..."
            className="text-xs px-3 py-2 rounded-xl border border-slate-200 focus:border-teal-700 outline-none w-full sm:w-64 min-h-[38px]"
          />
        </div>

        <div className="table-scroll-x rounded-xl border border-slate-200 max-h-[440px]">
          <table className="w-full min-w-[760px] text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-10">
              <tr>
                <th className="py-3 px-4 font-bold text-center">Center</th>
                <th className="py-3 px-4 font-bold">Nama Anggota</th>
                <th className="py-3 px-4 font-bold text-center">Tgl Cair</th>
                <th className="py-3 px-4 font-bold text-center">Hari</th>
                <th className="py-3 px-4 font-bold">Nama Staf</th>
                <th className="py-3 px-4 font-bold">Keterangan Manual</th>
                <th className="py-3 px-4 font-bold text-center">Status</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-700">
              {filteredMon.length === 0 ? (
                <tr>
                  <td colSpan={7} className="py-8 text-center text-slate-400">
                    Belum ada data monitoring.
                  </td>
                </tr>
              ) : (
                filteredMon.map((item) => (
                  <tr
                    key={item.rowKey}
                    className={
                      item.done
                        ? 'bg-teal-50/60 transition-colors'
                        : 'hover:bg-teal-50/40 transition-colors'
                    }
                  >
                    <td className="py-2.5 px-4 text-center font-mono font-bold text-slate-700">
                      {item.center}
                    </td>
                    <td
                      className={`py-2.5 px-4 font-bold ${
                        item.done ? 'line-through text-slate-400' : 'text-slate-900'
                      }`}
                    >
                      {item.namaAnggota}
                    </td>
                    <td className="py-2.5 px-4 text-center whitespace-nowrap font-mono">
                      {item.tglCair}
                    </td>
                    <td className="py-2.5 px-4 text-center">
                      <span className="inline-block px-2 py-0.5 rounded-md bg-teal-50 text-teal-800 font-semibold">
                        {item.hari || '-'}
                      </span>
                    </td>
                    <td className="py-2.5 px-4 font-semibold text-slate-800">
                      {item.namaStaf}
                    </td>
                    <td className="py-2 px-3">
                      <input
                        type="text"
                        value={item.manualNote}
                        onChange={(e) =>
                          onUpdateManualNote(item.rowKey, e.target.value)
                        }
                        placeholder="Catatan manual..."
                        className="w-full min-w-[140px] text-xs px-2.5 py-1.5 rounded-lg border border-slate-200 bg-white focus:border-teal-700 outline-none"
                      />
                    </td>
                    <td className="py-2.5 px-4 text-center">
                      <label className="inline-flex items-center justify-center gap-1.5 cursor-pointer select-none">
                        <input
                          type="checkbox"
                          checked={item.done}
                          onChange={(e) =>
                            onToggleDone(
                              item.rowKey,
                              e.target.checked,
                              'Monitoring',
                              item.namaAnggota,
                              item.center,
                              item.namaStaf,
                              `Tgl Cair ${item.tglCair} (${item.hari})`
                            )
                          }
                          className="w-4 h-4 accent-teal-700 rounded cursor-pointer"
                        />
                        <span
                          className={`text-xs font-bold ${
                            item.done ? 'text-teal-700' : 'text-slate-500'
                          }`}
                        >
                          {item.done ? 'Selesai' : 'Belum'}
                        </span>
                      </label>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </section>
  );
}

import React, { useMemo, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Copy,
} from 'lucide-react';
import type {
  SortDirection,
  SukarelaFilterState,
  SukarelaFindingItem,
  SukarelaSortField,
} from '../types/report';
import {
  buildSukarelaRecapText,
  formatCompactHariTanggal,
  formatRupiah,
  formatShortKelompok,
} from '../utils/formatters';

interface SukarelaFindingsViewProps {
  allItems: SukarelaFindingItem[];
  onUpdateKeterangan: (id: string, value: string) => void;
}

const PAGE_SIZE = 50;

const INITIAL_SUKARELA_FILTERS: SukarelaFilterState = {
  search: '',
  namaStaf: 'Semua',
  noCenter: 'Semua',
  alasan: 'Semua',
};

export const SukarelaFindingsView: React.FC<SukarelaFindingsViewProps> = ({
  allItems,
  onUpdateKeterangan,
}) => {
  const [filters, setFilters] = useState<SukarelaFilterState>(INITIAL_SUKARELA_FILTERS);
  const [sortField, setSortField] = useState<SukarelaSortField>('jumlahPengambilan');
  const [sortDirection, setSortDirection] = useState<SortDirection>('desc');
  const [page, setPage] = useState(1);
  const [copied, setCopied] = useState(false);

  const filteredItems = useMemo(() => {
    const filtered = allItems.filter((item) => {
      if (
        filters.alasan === 'Pengambilan melebihi angsuran' &&
        item.keteranganOtomatis !== 'Pengambilan melebihi angsuran'
      ) {
        return false;
      }
      if (filters.alasan === 'Cukup angsuran' && item.keteranganOtomatis !== 'Cukup angsuran') {
        return false;
      }
      if (filters.alasan === '> Rp 150.000' && !item.overLimit150k) {
        return false;
      }
      return true;
    });

    return [...filtered].sort((a, b) => {
      let cmp = 0;
      switch (sortField) {
        case 'jumlahPengambilan':
          cmp = a.jumlahPengambilan - b.jumlahPengambilan;
          break;
        case 'totalDebet':
          cmp = a.totalDebet - b.totalDebet;
          break;
        case 'noCenter':
          cmp = a.noCenter.localeCompare(b.noCenter, 'id', { numeric: true });
          break;
        case 'hariTanggal':
          cmp = a.hariTanggal.localeCompare(b.hariTanggal, 'id');
          break;
        case 'namaNasabah':
          cmp = a.namaNasabah.localeCompare(b.namaNasabah, 'id');
          break;
        case 'namaStaf':
          cmp = a.namaStaf.localeCompare(b.namaStaf, 'id');
          break;
        case 'alasan':
          cmp = a.alasan.localeCompare(b.alasan, 'id');
          break;
      }
      return sortDirection === 'asc' ? cmp : -cmp;
    });
  }, [allItems, filters, sortField, sortDirection]);

  const totalPages = Math.max(1, Math.ceil(filteredItems.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);

  const paginatedItems = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredItems.slice(start, start + PAGE_SIZE);
  }, [filteredItems, safePage]);

  React.useEffect(() => {
    setPage(1);
  }, [filteredItems.length, sortField, sortDirection]);

  const handleSortChange = (field: SukarelaSortField) => {
    if (sortField === field) {
      setSortDirection((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortField(field);
      setSortDirection(
        field === 'jumlahPengambilan' || field === 'totalDebet' ? 'desc' : 'asc'
      );
    }
  };

  const renderSortIcon = (field: SukarelaSortField) => {
    if (sortField !== field) {
      return <ArrowUpDown className="w-3.5 h-3.5 text-white/60" strokeWidth={1.75} />;
    }
    return sortDirection === 'asc' ? (
      <ArrowUp className="w-3.5 h-3.5 text-white" strokeWidth={2.25} />
    ) : (
      <ArrowDown className="w-3.5 h-3.5 text-white" strokeWidth={2.25} />
    );
  };

  const hasActiveFilters = filters.alasan !== 'Semua';

  const handleCopyRecap = async () => {
    if (filteredItems.length === 0) return;
    const text = buildSukarelaRecapText(filteredItems);
    try {
      await navigator.clipboard.writeText(text);
      setCopied(true);
      setTimeout(() => setCopied(false), 2200);
    } catch {
      const textarea = document.createElement('textarea');
      textarea.value = text;
      textarea.style.position = 'fixed';
      textarea.style.opacity = '0';
      document.body.appendChild(textarea);
      textarea.select();
      document.execCommand('copy');
      document.body.removeChild(textarea);
      setCopied(true);
      setTimeout(() => setCopied(false), 2200);
    }
  };

  const getShortWithdrawalRemark = (item: SukarelaFindingItem) =>
    item.overTotalDebet ? 'Pengambilan melebihi angsuran' : 'Cukup angsuran';

  if (allItems.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-8 text-center">
        <div className="w-11 h-11 rounded-xl bg-teal-50 text-teal-700 flex items-center justify-center mx-auto mb-3">
          <CheckCircle2 className="w-5 h-5" strokeWidth={1.75} />
        </div>
        <h3 className="text-base font-semibold text-slate-900">
          Tidak Ada Temuan Sampling Tabungan
        </h3>
        <p className="text-sm text-slate-500 mt-1 max-w-lg mx-auto">
          Tidak ditemukan penarikan Simpanan Sukarela (<span className="font-semibold text-slate-700 tabular-nums">WITHD &gt; 0</span>) yang melebihi Rp 150.000 maupun melebihi Total Debet (Loans + Wajib + Hari Raya).
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-2 sm:space-y-2.5">
      {/* Combined Status Filter + Count + Salin Rekap Tabungan Row */}
      <section
        aria-label="Filter Status dan Aksi Sampling Tabungan"
        className="bg-white border border-slate-200 rounded-xl p-1.5 sm:px-3 sm:py-2 space-y-1.5 sm:space-y-0"
      >
        <div className="grid grid-cols-2 sm:flex sm:flex-wrap sm:items-center gap-1.5 sm:gap-2">
          <div className="min-w-0 sm:w-56">
            <label htmlFor="filter-sukarela-alasan" className="sr-only">
              Filter Status Sampling Tabungan
            </label>
            <select
              id="filter-sukarela-alasan"
              aria-label="Filter Status Sampling Tabungan"
              value={filters.alasan}
              onChange={(e) =>
                setFilters({
                  ...filters,
                  alasan: e.target.value as SukarelaFilterState['alasan'],
                })
              }
              className="w-full min-h-[32px] sm:min-h-[34px] px-2 sm:px-2.5 py-1 text-[11px] sm:text-xs font-medium bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
            >
              <option value="Semua">Semua Status</option>
              <option value="Pengambilan melebihi angsuran">Pengambilan melebihi angsuran</option>
              <option value="Cukup angsuran">Cukup angsuran</option>
              <option value="> Rp 150.000">Penarikan &gt; Rp 150.000</option>
            </select>
          </div>

          <div className="hidden sm:flex items-center gap-2 text-xs text-slate-500">
            <span className="whitespace-nowrap">
              <strong className="font-bold tabular-nums text-slate-900">
                {filteredItems.length}
              </strong>
              /<strong className="font-bold tabular-nums text-slate-700">{allItems.length}</strong>{' '}
              temuan
            </span>
            {hasActiveFilters && (
              <button
                type="button"
                onClick={() => setFilters(INITIAL_SUKARELA_FILTERS)}
                className="px-1.5 py-0.5 text-[11px] font-semibold text-teal-700 hover:bg-teal-50 rounded transition-colors whitespace-nowrap"
              >
                Reset
              </button>
            )}
          </div>

          <button
            type="button"
            disabled={filteredItems.length === 0}
            onClick={handleCopyRecap}
            title={`Salin Rekap Tabungan (${filteredItems.length})`}
            className="w-full sm:w-auto sm:ml-auto min-w-0 min-h-[32px] sm:min-h-[34px] px-2 sm:px-3 py-1 text-[11px] sm:text-xs font-semibold rounded-lg border border-teal-600 text-teal-700 bg-white hover:bg-teal-50 disabled:opacity-40 disabled:pointer-events-none transition-colors inline-flex items-center justify-center gap-1 sm:gap-1.5 whitespace-nowrap"
          >
            {copied ? (
              <>
                <Check className="w-3.5 h-3.5 text-teal-700 shrink-0" strokeWidth={2} />
                <span className="truncate">Tersalin</span>
              </>
            ) : (
              <>
                <Copy className="w-3.5 h-3.5 shrink-0" strokeWidth={1.85} />
                <span className="truncate">Salin Rekap ({filteredItems.length})</span>
              </>
            )}
          </button>
        </div>

        <div className="flex sm:hidden items-center justify-between gap-2 pt-1 border-t border-slate-100 text-[11px] text-slate-500">
          <span>
            <strong className="font-bold tabular-nums text-slate-900">
              {filteredItems.length}
            </strong>
            /<strong className="font-bold tabular-nums text-slate-700">{allItems.length}</strong>{' '}
            temuan sukarela
          </span>
          {hasActiveFilters && (
            <button
              type="button"
              onClick={() => setFilters(INITIAL_SUKARELA_FILTERS)}
              className="px-1.5 py-0.5 text-[11px] font-semibold text-teal-700 hover:bg-teal-50 rounded transition-colors whitespace-nowrap"
            >
              Reset
            </button>
          )}
        </div>
      </section>

      {filteredItems.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-xl p-6 text-center">
          <h3 className="text-sm sm:text-base font-semibold text-slate-900">
            Tidak Ada Data yang Cocok dengan Filter
          </h3>
          <p className="text-xs sm:text-sm text-slate-500 mt-1">
            Ubah kata kunci pencarian atau pilih opsi filter lain untuk menampilkan temuan.
          </p>
        </div>
      ) : (
        <section aria-label="Tabel Sampling Tabungan Simpanan Sukarela" className="space-y-1.5 sm:space-y-2">
          {/* Subtle Top Info Bar above Desktop Table */}
          <div className="hidden md:flex items-center justify-between px-0.5">
            <p className="text-xs text-teal-800/80 font-medium">
              Geser ke samping · Kolom pertama &amp; judul terkunci
            </p>
          </div>

          {/* Desktop Table */}
          <div className="hidden md:block bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
            <div className="overflow-auto max-h-[76vh]">
              <table className="w-full text-left border-separate border-spacing-0">
                <thead>
                  <tr className="bg-[#0F5C5C] text-xs font-semibold text-white">
                    <th className="sticky top-0 left-0 z-30 w-[184px] min-w-[184px] max-w-[184px] bg-[#0F5C5C] border-b border-r border-white/10 py-3 pl-3.5 pr-2.5 text-left whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('namaNasabah')}
                        className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                      >
                        Nama Anggota
                        {renderSortIcon('namaNasabah')}
                      </button>
                    </th>
                    <th className="sticky top-0 left-[184px] z-30 w-[92px] min-w-[92px] bg-[#0F5C5C] border-b border-r border-white/15 shadow-[4px_0_8px_-4px_rgba(15,23,42,0.28)] py-3 px-2.5 text-center whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('noCenter')}
                        className="inline-flex items-center justify-center gap-1 text-white hover:text-teal-100 transition-colors mx-auto"
                      >
                        No Center
                        {renderSortIcon('noCenter')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2.5 text-left whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('hariTanggal')}
                        className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                      >
                        Hari / Tanggal
                        {renderSortIcon('hariTanggal')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2.5 text-left whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('namaStaf')}
                        className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                      >
                        Nama Staf
                        {renderSortIcon('namaStaf')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-3 text-right whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('totalDebet')}
                        className="inline-flex items-center justify-end gap-1 text-white hover:text-teal-100 transition-colors ml-auto"
                      >
                        Jumlah Debet
                        {renderSortIcon('totalDebet')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-3 text-right whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('jumlahPengambilan')}
                        className="inline-flex items-center justify-end gap-1 text-white hover:text-teal-100 transition-colors ml-auto"
                      >
                        Jumlah Pengambilan
                        {renderSortIcon('jumlahPengambilan')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-white/10 py-3 px-2.5 text-left whitespace-nowrap min-w-[170px] w-[195px]">
                      Keterangan Manual
                    </th>
                  </tr>
                </thead>
                <tbody className="text-sm bg-white">
                  {paginatedItems.map((item) => {
                    const { hari, tanggal } = formatCompactHariTanggal(item.hariTanggal);
                    const shortKelompok = formatShortKelompok(item.kelompok);
                    return (
                    <tr key={item.id} className="group bg-white hover:bg-teal-50/30 transition-colors">
                      <td className="sticky left-0 z-10 w-[184px] min-w-[184px] max-w-[184px] bg-white group-hover:bg-[#f4fbfa] border-b border-slate-100 py-2.5 pl-3.5 pr-2.5 align-middle transition-colors">
                        <div className="font-bold uppercase text-slate-900 break-words leading-snug text-[13px]">
                          {item.namaNasabah}
                        </div>
                        {item.noId && (
                          <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 leading-snug">
                            ID {item.noId}
                          </div>
                        )}
                        {shortKelompok && (
                          <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 leading-snug">
                            {shortKelompok}
                          </div>
                        )}
                      </td>
                      <td className="sticky left-[184px] z-10 w-[92px] min-w-[92px] bg-white group-hover:bg-[#f4fbfa] border-b border-slate-100 border-r border-r-slate-200 shadow-[4px_0_6px_-4px_rgba(15,23,42,0.10)] py-2.5 px-2.5 text-center align-middle whitespace-nowrap transition-colors">
                        <span className="tabular-nums font-semibold text-slate-800 text-[13px]">
                          {item.noCenter}
                        </span>
                      </td>
                      <td className="border-b border-slate-100 py-2.5 px-2.5 align-middle whitespace-nowrap">
                        {tanggal ? (
                          <div className="leading-snug">
                            <div className="text-xs font-bold text-teal-700">{hari}</div>
                            <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5">
                              {tanggal}
                            </div>
                          </div>
                        ) : (
                          <span className="text-xs font-bold text-teal-700">{hari}</span>
                        )}
                      </td>
                      <td className="border-b border-slate-100 py-2.5 px-2.5 align-middle text-slate-800 font-medium whitespace-nowrap text-[13px]">
                        {item.namaStaf}
                      </td>
                      <td className="border-b border-slate-100 py-2.5 px-3 align-middle text-right whitespace-nowrap">
                        <div className="tabular-nums font-bold text-slate-900 leading-snug text-[15px] tracking-tight">
                          Total: {formatRupiah(item.totalDebet)}
                        </div>
                        <div className="text-[11px] font-medium tabular-nums text-slate-500 mt-0.5 leading-snug">
                          ANG {formatRupiah(item.loansDept)}
                        </div>
                        <div className="text-[11px] font-medium tabular-nums text-slate-500 mt-0.5 leading-snug">
                          W {formatRupiah(item.wajibDept)} · HR {formatRupiah(item.hariRayaDept)}
                        </div>
                      </td>
                      <td className="border-b border-slate-100 py-2.5 px-3 align-middle text-right whitespace-nowrap">
                        <div className="tabular-nums font-extrabold text-red-700 text-[15px] tracking-tight">
                          {formatRupiah(item.jumlahPengambilan)}
                        </div>
                        <div
                          className={`text-[11px] font-semibold mt-0.5 ${
                            item.overTotalDebet ? 'text-red-600' : 'text-teal-700'
                          }`}
                        >
                          {getShortWithdrawalRemark(item)}
                        </div>
                      </td>
                      <td className="border-b border-slate-100 py-2.5 px-2.5 align-middle">
                        <input
                          type="text"
                          value={item.keterangan}
                          onChange={(e) => onUpdateKeterangan(item.id, e.target.value)}
                          placeholder="Catatan..."
                          aria-label={`Keterangan manual pengambilan sukarela untuk ${item.namaNasabah}`}
                          className="w-full min-h-[36px] px-2.5 py-1 text-xs bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
                        />
                      </td>
                    </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          {/* Mobile Cards */}
          <div className="md:hidden space-y-2">
            {paginatedItems.map((item) => {
              const { hari, tanggal } = formatCompactHariTanggal(item.hariTanggal);
              const shortKelompok = formatShortKelompok(item.kelompok);
              return (
                <article
                  key={item.id}
                  className="bg-white border border-slate-200 rounded-xl p-2.5 space-y-1.5"
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="min-w-0">
                      <h3 className="text-[13px] font-bold uppercase text-slate-900 break-words leading-snug">
                        {item.namaNasabah}
                      </h3>
                      <div className="mt-0.5 flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-[11px] font-medium text-slate-500 leading-snug">
                        {item.noId && (
                          <span className="tabular-nums whitespace-nowrap">
                            ID {item.noId}
                          </span>
                        )}
                        {shortKelompok && (
                          <span className="tabular-nums whitespace-nowrap">
                            {shortKelompok}
                          </span>
                        )}
                        <span className="font-medium text-slate-700 whitespace-nowrap">{item.namaStaf}</span>
                        {tanggal && (
                          <span className="whitespace-nowrap">
                            <span className="font-bold text-teal-700">{hari}</span>{' '}
                            <span className="tabular-nums text-slate-500">{tanggal}</span>
                          </span>
                        )}
                      </div>
                    </div>

                    <span className="shrink-0 px-2 py-0.5 rounded-md bg-slate-100 text-slate-800 tabular-nums text-[11px] font-semibold whitespace-nowrap">
                      Ctr {item.noCenter}
                    </span>
                  </div>

                  <div className="grid grid-cols-2 gap-1.5 pt-1.5 border-t border-slate-100">
                    <div className="bg-slate-50 border border-slate-200/70 rounded-lg px-2 py-1.5">
                      <span className="block text-[10px] font-semibold text-slate-500 leading-tight">
                        Jumlah Debet
                      </span>
                      <span className="block text-[13px] font-bold tabular-nums tracking-tight text-slate-900 mt-0.5 leading-snug whitespace-nowrap">
                        {formatRupiah(item.totalDebet)}
                      </span>
                      <span className="block text-[10px] font-medium tabular-nums text-slate-500 mt-0.5 leading-snug whitespace-nowrap">
                        ANG {formatRupiah(item.loansDept)}
                      </span>
                      <div className="flex flex-wrap items-center gap-x-1.5 text-[10px] font-medium tabular-nums text-slate-500 leading-snug">
                        <span className="whitespace-nowrap">W {formatRupiah(item.wajibDept)}</span>
                        <span className="whitespace-nowrap">
                          HR {formatRupiah(item.hariRayaDept)}
                        </span>
                      </div>
                    </div>

                    <div className="bg-red-50/60 border border-red-100 rounded-lg px-2 py-1.5">
                      <span className="block text-[10px] font-semibold text-red-700 leading-tight">
                        Pengambilan
                      </span>
                      <span className="block text-[14px] font-extrabold tabular-nums tracking-tight text-red-700 mt-0.5 leading-snug whitespace-nowrap">
                        {formatRupiah(item.jumlahPengambilan)}
                      </span>
                      <span
                        className={`block text-[10px] font-semibold mt-0.5 leading-snug ${
                          item.overTotalDebet ? 'text-red-600' : 'text-teal-700'
                        }`}
                      >
                        {getShortWithdrawalRemark(item)}
                      </span>
                    </div>
                  </div>

                  <input
                    id={`suk-ket-${item.id}`}
                    type="text"
                    value={item.keterangan}
                    onChange={(e) => onUpdateKeterangan(item.id, e.target.value)}
                    placeholder="Keterangan manual..."
                    aria-label={`Keterangan manual pengambilan sukarela untuk ${item.namaNasabah}`}
                    className="w-full min-h-[32px] px-2 py-1 text-xs bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
                  />
                </article>
              );
            })}
          </div>

          {/* Pagination */}
          {totalPages > 1 && (
            <div className="bg-white border border-slate-200 rounded-xl px-3 sm:px-4 py-2.5 sm:py-3 flex flex-wrap items-center justify-between gap-2 sm:gap-3 text-[11px] sm:text-xs text-slate-600">
              <span className="tabular-nums font-medium">
                Halaman {safePage} dari {totalPages} ({filteredItems.length} baris)
              </span>
              <div className="flex items-center gap-1.5 sm:gap-2">
                <button
                  type="button"
                  disabled={safePage <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="min-h-[34px] sm:min-h-[40px] px-2.5 sm:px-3 py-1 sm:py-1.5 border border-slate-200 rounded-lg font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 disabled:pointer-events-none inline-flex items-center gap-1"
                >
                  <ChevronLeft className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
                  Sebelumnya
                </button>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="min-h-[34px] sm:min-h-[40px] px-2.5 sm:px-3 py-1 sm:py-1.5 border border-slate-200 rounded-lg font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 disabled:pointer-events-none inline-flex items-center gap-1"
                >
                  Berikutnya
                  <ChevronRight className="w-3.5 h-3.5 sm:w-4 sm:h-4" />
                </button>
              </div>
            </div>
          )}
        </section>
      )}
    </div>
  );
};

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
  FileSpreadsheet,
} from 'lucide-react';
import type {
  CenterNolPendapatanItem,
  CenterNolSortField,
  SortDirection,
} from '../types/report';
import {
  buildCenterNolRecapText,
  exportCenterNolToExcel,
} from '../utils/centerNolPendapatan';
import { formatCompactHariTanggal } from '../utils/formatters';

interface CenterNolPendapatanViewProps {
  allItems: CenterNolPendapatanItem[];
  transactionDateLabel?: string;
}

const PAGE_SIZE = 50;

const DAY_ORDER: Record<string, number> = {
  Senin: 1,
  Selasa: 2,
  Rabu: 3,
  Kamis: 4,
  Jumat: 5,
  Sabtu: 6,
  Minggu: 7,
};

export const CenterNolPendapatanView: React.FC<CenterNolPendapatanViewProps> = ({
  allItems,
  transactionDateLabel = '',
}) => {
  const [hariFilter, setHariFilter] = useState<string>('Semua');
  const [sortField, setSortField] = useState<CenterNolSortField>('noCenter');
  const [sortDirection, setSortDirection] = useState<SortDirection>('asc');
  const [page, setPage] = useState(1);
  const [copied, setCopied] = useState(false);

  const availableDays = useMemo(() => {
    const days = new Set<string>();
    for (const item of allItems) {
      if (item.hariMinggon && item.hariMinggon !== '-') {
        days.add(item.hariMinggon);
      }
    }
    return Array.from(days).sort((a, b) => (DAY_ORDER[a] ?? 99) - (DAY_ORDER[b] ?? 99));
  }, [allItems]);

  const filteredItems = useMemo(() => {
    const filtered = allItems.filter((item) => {
      if (hariFilter !== 'Semua' && item.hariMinggon !== hariFilter) {
        return false;
      }
      return true;
    });

    return [...filtered].sort((a, b) => {
      let cmp = 0;
      switch (sortField) {
        case 'namaStaf':
          cmp = (a.namaStaf || '').localeCompare(b.namaStaf || '', 'id');
          break;
        case 'jumlahAnggota':
          cmp = a.jumlahAnggota - b.jumlahAnggota;
          break;
        case 'noCenter':
          cmp = a.noCenter.localeCompare(b.noCenter, 'id', { numeric: true });
          break;
        case 'hariMinggon':
          cmp =
            (DAY_ORDER[a.hariMinggon] ?? 99) - (DAY_ORDER[b.hariMinggon] ?? 99) ||
            a.hariMinggon.localeCompare(b.hariMinggon, 'id');
          break;
      }
      return sortDirection === 'asc' ? cmp : -cmp;
    });
  }, [allItems, hariFilter, sortField, sortDirection]);

  const totalFilteredAnggota = useMemo(
    () => filteredItems.reduce((sum, item) => sum + item.jumlahAnggota, 0),
    [filteredItems]
  );

  const totalPages = Math.max(1, Math.ceil(filteredItems.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);

  const paginatedItems = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredItems.slice(start, start + PAGE_SIZE);
  }, [filteredItems, safePage]);

  React.useEffect(() => {
    setPage(1);
  }, [filteredItems.length, sortField, sortDirection]);

  const handleSortChange = (field: CenterNolSortField) => {
    if (sortField === field) {
      setSortDirection((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortField(field);
      setSortDirection(field === 'jumlahAnggota' ? 'desc' : 'asc');
    }
  };

  const renderSortIcon = (field: CenterNolSortField) => {
    if (sortField !== field) {
      return <ArrowUpDown className="w-3.5 h-3.5 text-white/60" strokeWidth={1.75} />;
    }
    return sortDirection === 'asc' ? (
      <ArrowUp className="w-3.5 h-3.5 text-white" strokeWidth={2.25} />
    ) : (
      <ArrowDown className="w-3.5 h-3.5 text-white" strokeWidth={2.25} />
    );
  };

  const handleCopyRecap = async () => {
    if (filteredItems.length === 0) return;
    const text = buildCenterNolRecapText(filteredItems);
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

  const hasActiveFilters = hariFilter !== 'Semua';

  if (allItems.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-8 text-center">
        <div className="w-11 h-11 rounded-xl bg-teal-50 text-teal-700 flex items-center justify-center mx-auto mb-3">
          <CheckCircle2 className="w-5 h-5" strokeWidth={1.75} />
        </div>
        <h3 className="text-base font-semibold text-slate-900">
          Tidak Ada Center Nol Pendapatan
        </h3>
        <p className="text-sm text-slate-500 mt-1 max-w-lg mx-auto">
          Seluruh center pada file Pendapatan memiliki aktivitas setoran (<span className="font-semibold text-slate-700 tabular-nums">DEPT &gt; 0</span>) pada komponen Pinjaman maupun Simpanan.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-2 sm:space-y-2.5">
      {/* Combined Hari Minggon Filter + Count + Salin Rekap + Download Excel Row */}
      <section
        aria-label="Filter Hari Minggon dan Aksi Center Nol Pendapatan"
        className="bg-white border border-slate-200 rounded-xl p-1.5 sm:px-3 sm:py-2 space-y-1.5 sm:space-y-0"
      >
        <div className="grid grid-cols-[minmax(0,0.85fr)_minmax(0,1.1fr)_minmax(0,1fr)] sm:flex sm:flex-wrap sm:items-center gap-1.5 sm:gap-2">
          <div className="min-w-0 sm:w-40">
            <label htmlFor="filter-center-nol-hari" className="sr-only">
              Filter Hari Minggon
            </label>
            <select
              id="filter-center-nol-hari"
              aria-label="Filter Hari Minggon"
              value={hariFilter}
              onChange={(e) => setHariFilter(e.target.value)}
              className="w-full min-h-[32px] sm:min-h-[34px] px-1.5 sm:px-2.5 py-1 text-[11px] sm:text-xs font-medium bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
            >
              <option value="Semua">Semua</option>
              {availableDays.map((day) => (
                <option key={day} value={day}>
                  {day}
                </option>
              ))}
            </select>
          </div>

          <div className="hidden sm:flex items-center gap-2 text-xs text-slate-500">
            <span className="whitespace-nowrap">
              <strong className="font-bold tabular-nums text-slate-900">
                {filteredItems.length}
              </strong>
              /<strong className="font-bold tabular-nums text-slate-700">{allItems.length}</strong>{' '}
              center (
              <strong className="font-bold tabular-nums text-slate-900">
                {totalFilteredAnggota}
              </strong>{' '}
              AGT)
            </span>
            {hasActiveFilters && (
              <button
                type="button"
                onClick={() => setHariFilter('Semua')}
                className="px-1.5 py-0.5 text-[11px] font-semibold text-teal-700 hover:bg-teal-50 rounded transition-colors whitespace-nowrap"
              >
                Reset
              </button>
            )}
          </div>

          <div className="contents sm:flex sm:items-center sm:gap-1.5 sm:ml-auto">
            <button
              type="button"
              disabled={filteredItems.length === 0}
              onClick={handleCopyRecap}
              title={`Salin Rekap Center Nol Pendapatan (${filteredItems.length})`}
              className="w-full sm:w-auto min-w-0 min-h-[32px] sm:min-h-[34px] px-1.5 sm:px-3 py-1 text-[11px] sm:text-xs font-semibold rounded-lg border border-teal-600 text-teal-700 bg-white hover:bg-teal-50 disabled:opacity-40 disabled:pointer-events-none transition-colors inline-flex items-center justify-center gap-1 sm:gap-1.5 whitespace-nowrap"
            >
              {copied ? (
                <>
                  <Check className="w-3.5 h-3.5 text-teal-700 shrink-0" strokeWidth={2} />
                  <span className="truncate">Tersalin</span>
                </>
              ) : (
                <>
                  <Copy className="hidden sm:block w-3.5 h-3.5 shrink-0" strokeWidth={1.85} />
                  <span className="truncate">Salin Rekap ({filteredItems.length})</span>
                </>
              )}
            </button>

            <button
              type="button"
              disabled={filteredItems.length === 0}
              onClick={() => exportCenterNolToExcel(filteredItems, transactionDateLabel)}
              title="Download Daftar Center Nol Pendapatan (.xlsx)"
              className="w-full sm:w-auto min-w-0 min-h-[32px] sm:min-h-[34px] px-1.5 sm:px-3 py-1 text-[11px] sm:text-xs font-semibold rounded-lg border border-teal-700 bg-teal-50 hover:bg-teal-100 text-teal-800 disabled:opacity-40 disabled:pointer-events-none transition-colors inline-flex items-center justify-center gap-1 sm:gap-1.5 whitespace-nowrap"
            >
              <FileSpreadsheet className="hidden sm:block w-3.5 h-3.5 shrink-0" strokeWidth={1.85} />
              <span className="sm:hidden truncate">Excel (.xlsx)</span>
              <span className="hidden sm:inline">Download Excel (.xlsx)</span>
            </button>
          </div>
        </div>

        <div className="flex sm:hidden items-center justify-between gap-2 pt-1 border-t border-slate-100 text-[11px] text-slate-500">
          <span>
            <strong className="font-bold tabular-nums text-slate-900">
              {filteredItems.length}
            </strong>
            /<strong className="font-bold tabular-nums text-slate-700">{allItems.length}</strong>{' '}
            center (
            <strong className="font-bold tabular-nums text-slate-900">
              {totalFilteredAnggota}
            </strong>{' '}
            AGT)
          </span>
          {hasActiveFilters && (
            <button
              type="button"
              onClick={() => setHariFilter('Semua')}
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
            Tidak Ada Center yang Cocok dengan Filter
          </h3>
          <p className="text-xs sm:text-sm text-slate-500 mt-1">
            Pilih opsi hari minggon lain untuk menampilkan daftar center nol pendapatan.
          </p>
        </div>
      ) : (
        <section aria-label="Tabel Laporan Center Nol Pendapatan" className="space-y-1.5 sm:space-y-2">
          {/* Subtle Top Info Bar above Desktop Table */}
          <div className="hidden md:flex items-center justify-between px-0.5">
            <p className="text-xs text-teal-800/80 font-medium">
              Geser ke samping · Kolom pertama &amp; judul terkunci
            </p>
          </div>

          {/* Desktop Table: 4 Ordered Columns */}
          <div className="hidden md:block bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
            <div className="overflow-auto max-h-[76vh]">
              <table className="w-full text-left border-separate border-spacing-0">
                <thead>
                  <tr className="bg-[#0F5C5C] text-xs font-semibold text-white">
                    <th className="sticky top-0 left-0 z-30 min-w-[220px] bg-[#0F5C5C] border-b border-r border-white/15 shadow-[4px_0_8px_-4px_rgba(15,23,42,0.28)] py-3 pl-4 pr-3 text-left whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('namaStaf')}
                        className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                      >
                        Nama Staf
                        {renderSortIcon('namaStaf')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-4 text-center whitespace-nowrap w-[180px]">
                      <button
                        type="button"
                        onClick={() => handleSortChange('jumlahAnggota')}
                        className="inline-flex items-center justify-center gap-1 text-white hover:text-teal-100 transition-colors mx-auto"
                      >
                        Jumlah Anggota
                        {renderSortIcon('jumlahAnggota')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-4 text-center whitespace-nowrap w-[180px]">
                      <button
                        type="button"
                        onClick={() => handleSortChange('noCenter')}
                        className="inline-flex items-center justify-center gap-1 text-white hover:text-teal-100 transition-colors mx-auto"
                      >
                        Nomor Center
                        {renderSortIcon('noCenter')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-white/10 py-3 px-4 text-left whitespace-nowrap w-[200px]">
                      <button
                        type="button"
                        onClick={() => handleSortChange('hariMinggon')}
                        className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                      >
                        Hari Minggon
                        {renderSortIcon('hariMinggon')}
                      </button>
                    </th>
                  </tr>
                </thead>
                <tbody className="text-sm bg-white">
                  {paginatedItems.map((item) => {
                    const cleanStaf = (item.namaStaf || '').trim();
                    const hasStaf = Boolean(cleanStaf && cleanStaf !== '-');
                    const { tanggal } = formatCompactHariTanggal(item.hariTanggal);

                    return (
                      <tr
                        key={item.id}
                        className="group bg-white hover:bg-teal-50/30 transition-colors"
                      >
                        <td className="sticky left-0 z-10 bg-white group-hover:bg-[#f4fbfa] border-b border-slate-100 border-r border-r-slate-200 shadow-[4px_0_6px_-4px_rgba(15,23,42,0.10)] py-2.5 pl-4 pr-3 text-left align-middle transition-colors">
                          {hasStaf ? (
                            <div className="font-bold uppercase text-slate-900 text-[13px] leading-snug break-words">
                              {cleanStaf}
                            </div>
                          ) : (
                            <span className="text-slate-400 text-[13px]">—</span>
                          )}
                        </td>
                        <td className="border-b border-slate-100 py-2.5 px-4 text-center align-middle whitespace-nowrap">
                          <span className="text-[15px] font-extrabold tabular-nums tracking-tight text-red-700">
                            {item.jumlahAnggota}
                          </span>
                          <span className="ml-1 text-[11px] font-medium text-slate-500">
                            anggota
                          </span>
                        </td>
                        <td className="border-b border-slate-100 py-2.5 px-4 text-center align-middle whitespace-nowrap">
                          <div className="text-[14px] font-bold tabular-nums text-slate-900 leading-snug">
                            {item.noCenter}
                          </div>
                          {item.namaCenter && item.namaCenter !== '-' && (
                            <div className="text-[11px] font-medium text-slate-500 mt-0.5 leading-snug">
                              {item.namaCenter}
                            </div>
                          )}
                        </td>
                        <td className="border-b border-slate-100 py-2.5 px-4 text-left align-middle whitespace-nowrap">
                          <div className="text-xs font-bold text-teal-700 leading-snug">
                            {item.hariMinggon && item.hariMinggon !== '-' ? item.hariMinggon : '—'}
                          </div>
                          {tanggal && (
                            <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 leading-snug">
                              {tanggal}
                            </div>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          {/* Mobile Compact Card List */}
          <div className="md:hidden space-y-2">
            {paginatedItems.map((item) => {
              const cleanStaf = (item.namaStaf || '').trim();
              const hasStaf = Boolean(cleanStaf && cleanStaf !== '-');
              const { tanggal } = formatCompactHariTanggal(item.hariTanggal);
              const hasCenterName = Boolean(item.namaCenter && item.namaCenter !== '-');

              return (
                <article
                  key={item.id}
                  className="bg-white border border-slate-200 border-l-[3px] border-l-[#0F5C5C] rounded-xl px-2.5 py-2 space-y-1.5 shadow-[0_1px_2px_rgba(15,23,42,0.03)]"
                >
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <span className="shrink-0 px-2 py-0.5 rounded-md bg-[#0F5C5C] text-white tabular-nums text-[11px] font-bold whitespace-nowrap">
                        Ctr {item.noCenter}
                      </span>
                      <h3 className="text-xs font-bold uppercase text-slate-900 truncate leading-tight">
                        {hasStaf ? cleanStaf : '—'}
                      </h3>
                    </div>

                    <span className="shrink-0 px-2 py-0.5 rounded-md bg-red-50 border border-red-200 text-red-700 tabular-nums text-xs font-extrabold whitespace-nowrap">
                      {item.jumlahAnggota} AGT
                    </span>
                  </div>

                  <div className="flex items-center justify-between gap-2 pt-1.5 border-t border-slate-100 text-[11px] leading-tight">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <span className="text-slate-500 font-medium shrink-0">Minggon:</span>
                      <span className="font-bold text-teal-700 shrink-0">
                        {item.hariMinggon && item.hariMinggon !== '-' ? item.hariMinggon : '—'}
                      </span>
                      {tanggal && (
                        <span className="text-[10px] font-medium text-slate-500 tabular-nums truncate">
                          · {tanggal}
                        </span>
                      )}
                    </div>

                    {hasCenterName && (
                      <span className="text-[10px] font-medium text-slate-500 truncate max-w-[42%] text-right">
                        {item.namaCenter}
                      </span>
                    )}
                  </div>
                </article>
              );
            })}
          </div>

          {/* Pagination */}
          {totalPages > 1 && (
            <div className="bg-white border border-slate-200 rounded-xl px-3 sm:px-4 py-2.5 sm:py-3 flex flex-wrap items-center justify-between gap-2 sm:gap-3 text-[11px] sm:text-xs text-slate-600">
              <span className="tabular-nums font-medium">
                Halaman {safePage} dari {totalPages} ({filteredItems.length} center)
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

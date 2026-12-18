import React, { useMemo, useState } from 'react';
import {
  AlertCircle,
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
  HariRayaFindingItem,
  HariRayaSortField,
  HariRayaStatusFilter,
  SortDirection,
} from '../types/report';
import { formatRupiah, formatShortKelompok } from '../utils/formatters';
import { buildHariRayaRecapText } from '../utils/hariRaya';

interface HariRayaFindingsViewProps {
  allItems: HariRayaFindingItem[];
  onUpdateKeterangan: (id: string, value: string) => void;
}

const PAGE_SIZE = 50;

export const HariRayaFindingsView: React.FC<HariRayaFindingsViewProps> = ({
  allItems,
  onUpdateKeterangan,
}) => {
  const [statusFilter, setStatusFilter] = useState<HariRayaStatusFilter>('Semua');
  const [sortField, setSortField] = useState<HariRayaSortField>('noCenter');
  const [sortDirection, setSortDirection] = useState<SortDirection>('asc');
  const [page, setPage] = useState(1);
  const [copied, setCopied] = useState(false);

  const filteredItems = useMemo(() => {
    const filtered = allItems.filter((item) => {
      if (statusFilter === 'Tidak nabung hari raya' && !item.tidakNabung) {
        return false;
      }
      if (statusFilter === 'Mengambil simpanan hari raya' && !item.mengambil) {
        return false;
      }
      return true;
    });

    return [...filtered].sort((a, b) => {
      let cmp = 0;
      switch (sortField) {
        case 'namaNasabah':
          cmp = a.namaNasabah.localeCompare(b.namaNasabah, 'id');
          break;
        case 'noCenter':
          cmp = a.noCenter.localeCompare(b.noCenter, 'id', { numeric: true });
          break;
        case 'hariRayaBalance':
          cmp = a.hariRayaBalance - b.hariRayaBalance;
          break;
        case 'keteranganHariRaya':
          cmp = a.keteranganHariRaya.localeCompare(b.keteranganHariRaya, 'id');
          break;
        case 'namaStaf':
          cmp = (a.namaStaf || '').localeCompare(b.namaStaf || '', 'id');
          break;
        case 'nominalDiambil':
          cmp = a.hariRayaWithd - b.hariRayaWithd;
          break;
      }
      return sortDirection === 'asc' ? cmp : -cmp;
    });
  }, [allItems, statusFilter, sortField, sortDirection]);

  const totalPages = Math.max(1, Math.ceil(filteredItems.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);

  const paginatedItems = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filteredItems.slice(start, start + PAGE_SIZE);
  }, [filteredItems, safePage]);

  React.useEffect(() => {
    setPage(1);
  }, [filteredItems.length, sortField, sortDirection]);

  const handleSortChange = (field: HariRayaSortField) => {
    if (sortField === field) {
      setSortDirection((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortField(field);
      setSortDirection(field === 'nominalDiambil' || field === 'hariRayaBalance' ? 'desc' : 'asc');
    }
  };

  const renderSortIcon = (field: HariRayaSortField) => {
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
    const text = buildHariRayaRecapText(filteredItems);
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

  const hasActiveFilters = statusFilter !== 'Semua';

  if (allItems.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-8 text-center">
        <div className="w-11 h-11 rounded-xl bg-teal-50 text-teal-700 flex items-center justify-center mx-auto mb-3">
          <CheckCircle2 className="w-5 h-5" strokeWidth={1.75} />
        </div>
        <h3 className="text-base font-semibold text-slate-900">
          Tidak Ada Temuan Sampling Hari Raya
        </h3>
        <p className="text-sm text-slate-500 mt-1 max-w-lg mx-auto">
          Tidak ditemukan penabung Simpanan Hari Raya (<span className="font-semibold text-slate-700 tabular-nums">BALANCE &gt; 0</span>) yang tidak menabung (<span className="font-semibold text-slate-700 tabular-nums">DEPT = 0</span>) maupun melakukan pengambilan (<span className="font-semibold text-slate-700 tabular-nums">WITHD &gt; 0</span>).
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-2 sm:space-y-2.5">
      {/* Combined Status Filter + Count + Salin Rekap Hari Raya Row */}
      <section
        aria-label="Filter Status dan Aksi Sampling Hari Raya"
        className="bg-white border border-slate-200 rounded-xl p-1.5 sm:px-3 sm:py-2 space-y-1.5 sm:space-y-0"
      >
        <div className="grid grid-cols-2 sm:flex sm:flex-wrap sm:items-center gap-1.5 sm:gap-2">
          <div className="min-w-0 sm:w-56">
            <label htmlFor="filter-hariraya-status" className="sr-only">
              Filter Status Sampling Hari Raya
            </label>
            <select
              id="filter-hariraya-status"
              aria-label="Filter Status Sampling Hari Raya"
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value as HariRayaStatusFilter)}
              className="w-full min-h-[32px] sm:min-h-[34px] px-2 sm:px-2.5 py-1 text-[11px] sm:text-xs font-medium bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
            >
              <option value="Semua">Semua Status</option>
              <option value="Tidak nabung hari raya">Tidak nabung hari raya</option>
              <option value="Mengambil simpanan hari raya">Mengambil simpanan hari raya</option>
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
                onClick={() => setStatusFilter('Semua')}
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
            title={`Salin Rekap Hari Raya (${filteredItems.length})`}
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
            temuan hari raya
          </span>
          {hasActiveFilters && (
            <button
              type="button"
              onClick={() => setStatusFilter('Semua')}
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
            Pilih opsi status lain untuk menampilkan temuan sampling hari raya.
          </p>
        </div>
      ) : (
        <section aria-label="Tabel Sampling Hari Raya" className="space-y-1.5 sm:space-y-2">
          {/* Subtle Top Info Bar above Desktop Table */}
          <div className="hidden md:flex items-center justify-between px-0.5">
            <p className="text-xs text-teal-800/80 font-medium">
              Geser ke samping · Kolom pertama &amp; judul terkunci
            </p>
          </div>

          {/* Desktop Table: 7 Precisely Aligned Columns */}
          <div className="hidden md:block bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
            <div className="overflow-auto max-h-[76vh]">
              <table className="w-full text-left border-separate border-spacing-0">
                <thead>
                  <tr className="bg-[#0F5C5C] text-xs font-semibold text-white">
                    <th className="sticky top-0 left-0 z-30 w-[184px] min-w-[176px] max-w-[200px] bg-[#0F5C5C] border-b border-r border-white/10 py-3 pl-3.5 pr-2.5 text-left whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('namaNasabah')}
                        className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                      >
                        Anggota
                        {renderSortIcon('namaNasabah')}
                      </button>
                    </th>
                    <th className="sticky top-0 left-[184px] z-30 w-[76px] min-w-[76px] bg-[#0F5C5C] border-b border-r border-white/15 shadow-[4px_0_8px_-4px_rgba(15,23,42,0.28)] py-3 px-2.5 text-center whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('noCenter')}
                        className="inline-flex items-center justify-center gap-1 text-white hover:text-teal-100 transition-colors mx-auto"
                      >
                        Center
                        {renderSortIcon('noCenter')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-3 text-right whitespace-nowrap w-[124px]">
                      <button
                        type="button"
                        onClick={() => handleSortChange('hariRayaBalance')}
                        className="inline-flex items-center justify-end gap-1 text-white hover:text-teal-100 transition-colors ml-auto"
                      >
                        Saldo
                        {renderSortIcon('hariRayaBalance')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2.5 text-left whitespace-nowrap min-w-[205px]">
                      <button
                        type="button"
                        onClick={() => handleSortChange('keteranganHariRaya')}
                        className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                      >
                        Keterangan Hari Raya
                        {renderSortIcon('keteranganHariRaya')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2.5 text-left whitespace-nowrap w-[136px] min-w-[120px]">
                      <button
                        type="button"
                        onClick={() => handleSortChange('namaStaf')}
                        className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                      >
                        Nama Staf
                        {renderSortIcon('namaStaf')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-3 text-right whitespace-nowrap w-[128px]">
                      <button
                        type="button"
                        onClick={() => handleSortChange('nominalDiambil')}
                        className="inline-flex items-center justify-end gap-1 text-white hover:text-teal-100 transition-colors ml-auto"
                      >
                        Nominal Diambil
                        {renderSortIcon('nominalDiambil')}
                      </button>
                    </th>
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-white/10 py-3 px-2.5 text-left whitespace-nowrap min-w-[168px] w-[200px]">
                      Keterangan Manual
                    </th>
                  </tr>
                </thead>
                <tbody className="text-sm bg-white">
                  {paginatedItems.map((item) => {
                    const shortKelompok = formatShortKelompok(item.kelompok);
                    const subMeta = [item.noId ? `ID ${item.noId}` : '', shortKelompok]
                      .filter(Boolean)
                      .join(' · ');
                    const cleanStaf = (item.namaStaf || '').trim();
                    const hasStaf = Boolean(cleanStaf && cleanStaf !== '-');

                    return (
                      <tr key={item.id} className="group bg-white hover:bg-teal-50/30 transition-colors">
                        <td className="sticky left-0 z-10 w-[184px] min-w-[176px] max-w-[200px] bg-white group-hover:bg-[#f4fbfa] border-b border-slate-100 py-2.5 pl-3.5 pr-2.5 text-left align-middle transition-colors">
                          <div className="font-bold uppercase text-slate-900 break-words leading-snug text-[13px]">
                            {item.namaNasabah}
                          </div>
                          {subMeta && (
                            <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 leading-snug">
                              {subMeta}
                            </div>
                          )}
                        </td>
                        <td className="sticky left-[184px] z-10 w-[76px] min-w-[76px] bg-white group-hover:bg-[#f4fbfa] border-b border-slate-100 border-r border-r-slate-200 shadow-[4px_0_6px_-4px_rgba(15,23,42,0.10)] py-2.5 px-2.5 text-center align-middle whitespace-nowrap transition-colors">
                          <span className="tabular-nums font-semibold text-slate-800 text-[13px]">
                            {item.noCenter}
                          </span>
                        </td>
                        <td className="border-b border-slate-100 py-2.5 px-3 text-right align-middle whitespace-nowrap">
                          <span className="tabular-nums font-bold text-teal-700 text-[15px] tracking-tight">
                            {formatRupiah(item.hariRayaBalance)}
                          </span>
                        </td>
                        <td className="border-b border-slate-100 py-2.5 px-2.5 text-left align-middle">
                          <div className="flex flex-col items-start gap-1">
                            {item.tidakNabung && (
                              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-xs font-semibold bg-amber-50 text-amber-800 border border-amber-200 whitespace-nowrap">
                                <AlertCircle className="w-3 h-3 shrink-0" strokeWidth={2} />
                                Tidak nabung hari raya
                              </span>
                            )}
                            {item.mengambil && (
                              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-xs font-semibold bg-red-50 text-red-700 border border-red-200 whitespace-nowrap">
                                <AlertCircle className="w-3 h-3 shrink-0" strokeWidth={2} />
                                Mengambil simpanan hari raya
                              </span>
                            )}
                            {item.adaTransfer && (
                              <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-xs font-semibold bg-teal-50 text-teal-700 border border-teal-200 whitespace-nowrap">
                                <CheckCircle2 className="w-3 h-3 shrink-0" strokeWidth={2} />
                                Ada transfer
                              </span>
                            )}
                          </div>
                        </td>
                        <td className="border-b border-slate-100 py-2.5 px-2.5 text-left align-middle max-w-[165px]">
                          {hasStaf ? (
                            <span className="text-[13px] font-medium text-slate-800 break-words leading-snug">
                              {cleanStaf}
                            </span>
                          ) : (
                            <span className="text-slate-400 text-[13px]">—</span>
                          )}
                        </td>
                        <td className="border-b border-slate-100 py-2.5 px-3 text-right align-middle whitespace-nowrap">
                          {item.mengambil ? (
                            <span className="tabular-nums font-extrabold text-red-700 text-[15px] tracking-tight">
                              {formatRupiah(item.hariRayaWithd)}
                            </span>
                          ) : (
                            <span className="tabular-nums text-slate-400 text-[14px]">
                              —
                            </span>
                          )}
                        </td>
                        <td className="border-b border-slate-100 py-2.5 px-2.5 text-left align-middle">
                          <input
                            type="text"
                            value={item.keterangan}
                            onChange={(e) => onUpdateKeterangan(item.id, e.target.value)}
                            placeholder="Catatan..."
                            aria-label={`Keterangan manual hari raya untuk ${item.namaNasabah}`}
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

          {/* Mobile Compact Card List */}
          <div className="md:hidden space-y-2">
            {paginatedItems.map((item) => {
              const shortKelompok = formatShortKelompok(item.kelompok);
              const subMeta = [item.noId ? `ID ${item.noId}` : '', shortKelompok]
                .filter(Boolean)
                .join(' · ');
              const cleanStaf = (item.namaStaf || '').trim();
              const stafDisplay = cleanStaf && cleanStaf !== '-' ? cleanStaf : '—';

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
                        {subMeta && (
                          <span className="tabular-nums whitespace-nowrap">
                            {subMeta}
                          </span>
                        )}
                        <span className="text-slate-500">
                          Staf:{' '}
                          <span className="font-semibold text-slate-800">{stafDisplay}</span>
                        </span>
                      </div>
                    </div>

                    <span className="shrink-0 px-2 py-0.5 rounded-md bg-slate-100 text-slate-800 tabular-nums text-[11px] font-semibold whitespace-nowrap">
                      Ctr {item.noCenter}
                    </span>
                  </div>

                  {/* Compact 2-Column Saldo & Nominal Diambil Grid */}
                  <div className="grid grid-cols-2 gap-1.5 pt-1.5 border-t border-slate-100">
                    <div className="bg-teal-50/50 border border-teal-200/70 rounded-lg px-2 py-1">
                      <span className="block text-[10px] font-semibold text-teal-800/80 leading-tight">
                        Saldo
                      </span>
                      <span className="block text-[14px] font-bold tabular-nums tracking-tight text-teal-700 mt-0.5 leading-snug whitespace-nowrap">
                        {formatRupiah(item.hariRayaBalance)}
                      </span>
                    </div>

                    <div
                      className={`rounded-lg px-2 py-1 border ${
                        item.mengambil
                          ? 'bg-red-50/60 border-red-200/80'
                          : 'bg-slate-50 border-slate-200/70'
                      }`}
                    >
                      <span
                        className={`block text-[10px] font-semibold leading-tight ${
                          item.mengambil ? 'text-red-700' : 'text-slate-500'
                        }`}
                      >
                        Nominal Diambil
                      </span>
                      {item.mengambil ? (
                        <span className="block text-[14px] font-extrabold tabular-nums tracking-tight text-red-700 mt-0.5 leading-snug whitespace-nowrap">
                          {formatRupiah(item.hariRayaWithd)}
                        </span>
                      ) : (
                        <span className="block text-[13px] tabular-nums text-slate-400 mt-0.5 leading-snug">
                          —
                        </span>
                      )}
                    </div>
                  </div>

                  {/* Vertically Stacked Status Badges (Ada transfer at bottom) */}
                  <div className="flex flex-col items-start gap-1">
                    {item.tidakNabung && (
                      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-semibold bg-amber-50 text-amber-800 border border-amber-200">
                        <AlertCircle className="w-3 h-3 shrink-0" strokeWidth={2} />
                        Tidak nabung hari raya
                      </span>
                    )}
                    {item.mengambil && (
                      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-semibold bg-red-50 text-red-700 border border-red-200">
                        <AlertCircle className="w-3 h-3 shrink-0" strokeWidth={2} />
                        Mengambil simpanan hari raya
                      </span>
                    )}
                    {item.adaTransfer && (
                      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-semibold bg-teal-50 text-teal-700 border border-teal-200">
                        <CheckCircle2 className="w-3 h-3 shrink-0" strokeWidth={2} />
                        Ada transfer
                      </span>
                    )}
                  </div>

                  {/* Manual Note Input */}
                  <input
                    id={`hr-ket-${item.id}`}
                    type="text"
                    value={item.keterangan}
                    onChange={(e) => onUpdateKeterangan(item.id, e.target.value)}
                    placeholder="Keterangan manual..."
                    aria-label={`Keterangan manual hari raya untuk ${item.namaNasabah}`}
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

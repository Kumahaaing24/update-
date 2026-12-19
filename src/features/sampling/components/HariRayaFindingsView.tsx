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
  PendapatanSavingsRow,
  SortDirection,
} from '../types/report';
import {
  formatRupiah,
  normalizeCenter,
  normalizeMemberId,
} from '../utils/formatters';
import { buildHariRayaRecapText } from '../utils/hariRaya';

interface HariRayaFindingsViewProps {
  allItems: HariRayaFindingItem[];
  savingsRows?: PendapatanSavingsRow[];
  onUpdateKeterangan: (id: string, value: string) => void;
}

const PAGE_SIZE = 50;

function formatHariRayaKelompok(rawKelompok: string): string {
  const trimmed = (rawKelompok || '').trim();
  if (!trimmed || trimmed === '-') return '';
  const stripped = trimmed
    .replace(/^(?:KELOMPOK|KLPK|KLP|K)\.?\s*[-:]?\s*/i, '')
    .trim();
  return stripped ? `K ${stripped}` : '';
}

function formatHariRayaCenter(rawCenter: string): string {
  const trimmed = (rawCenter || '').trim();
  if (!trimmed || trimmed === '-') return '';
  const stripped = trimmed.replace(/^(?:CENTER|CTR)\.?\s*[-:]?\s*/i, '').trim();
  return stripped ? `CTR ${stripped}` : '';
}

function formatKelompokCenterLine(rawKelompok: string, rawCenter: string): string {
  const parts = [formatHariRayaKelompok(rawKelompok), formatHariRayaCenter(rawCenter)].filter(
    Boolean
  );
  return parts.join(' - ');
}

export const HariRayaFindingsView: React.FC<HariRayaFindingsViewProps> = ({
  allItems,
  savingsRows = [],
  onUpdateKeterangan,
}) => {
  const [statusFilter, setStatusFilter] = useState<HariRayaStatusFilter>('Semua');
  const [sortField, setSortField] = useState<HariRayaSortField>('noCenter');
  const [sortDirection, setSortDirection] = useState<SortDirection>('asc');
  const [page, setPage] = useState(1);
  const [copied, setCopied] = useState(false);

  const reviewBalanceLookup = useMemo(() => {
    const byFileCenterId = new Map<string, { balance: number; withd: number }>();
    const byCenterId = new Map<string, { balance: number; withd: number }>();

    for (const row of savingsRows) {
      const normCenter = row.normCenter || normalizeCenter(row.noCenter || '');
      const normId = row.normId || normalizeMemberId(row.noId || '');
      if (!normCenter || !normId) continue;

      const bal = Math.max(0, Number(row.hariRayaBalance) || 0);
      const withd = Math.abs(Number(row.hariRayaWithd) || 0);
      const fileKey = `${row.fileId}::${normCenter}::${normId}`;
      const existing = byFileCenterId.get(fileKey);
      if (existing) {
        existing.balance = Math.max(existing.balance, bal);
        existing.withd += withd;
      } else {
        byFileCenterId.set(fileKey, { balance: bal, withd });
      }
    }

    for (const [fileKey, entry] of byFileCenterId.entries()) {
      const sepIdx = fileKey.indexOf('::');
      const centerIdKey = sepIdx >= 0 ? fileKey.slice(sepIdx + 2) : fileKey;
      if (!byCenterId.has(centerIdKey)) {
        byCenterId.set(centerIdKey, entry);
      }
    }

    return { byFileCenterId, byCenterId };
  }, [savingsRows]);

  const getSisaSaldoHariRaya = (item: HariRayaFindingItem): number | null => {
    if (savingsRows.length === 0) return null;
    const normCenter = normalizeCenter(item.noCenter || '');
    const normId = normalizeMemberId(item.noId || '');
    if (!normCenter || !normId) return null;

    const matched =
      reviewBalanceLookup.byFileCenterId.get(`${item.fileId}::${normCenter}::${normId}`) ??
      reviewBalanceLookup.byCenterId.get(`${normCenter}::${normId}`);
    if (!matched || !Number.isFinite(matched.balance) || matched.balance <= 0) {
      return null;
    }
    const safeWithd = Number.isFinite(matched.withd) ? matched.withd : 0;
    return Math.max(0, matched.balance - safeWithd);
  };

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

          {/* Desktop Table: 5 Precisely Aligned Columns */}
          <div className="hidden md:block bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
            <div className="overflow-auto max-h-[76vh]">
              <table className="w-full text-left border-separate border-spacing-0">
                <thead>
                  <tr className="bg-[#0F5C5C] text-xs font-semibold text-white">
                    <th className="sticky top-0 left-0 z-30 w-[196px] min-w-[196px] max-w-[196px] bg-[#0F5C5C] border-b border-r border-white/15 shadow-[4px_0_8px_-4px_rgba(15,23,42,0.28)] py-3 pl-3.5 pr-2.5 text-left whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => handleSortChange('namaNasabah')}
                        className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                      >
                        Nama Anggota
                        {renderSortIcon('namaNasabah')}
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
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-3 text-right whitespace-nowrap min-w-[152px]">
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
                    <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-white/10 py-3 px-2.5 text-left whitespace-nowrap min-w-[168px] w-[200px]">
                      Keterangan Manual
                    </th>
                  </tr>
                </thead>
                <tbody className="text-sm bg-white">
                  {paginatedItems.map((item) => {
                    const kelompokCenterLine = formatKelompokCenterLine(
                      item.kelompok,
                      item.noCenter
                    );
                    const cleanStaf = (item.namaStaf || '').trim();
                    const hasStaf = Boolean(cleanStaf && cleanStaf !== '-');
                    const sisaSaldo = getSisaSaldoHariRaya(item);
                    const hasPengambilan = item.hariRayaWithd > 0;

                    return (
                      <tr key={item.id} className="group bg-white hover:bg-teal-50/30 transition-colors">
                        <td className="sticky left-0 z-10 w-[196px] min-w-[196px] max-w-[196px] bg-white group-hover:bg-[#f4fbfa] border-b border-slate-100 border-r border-r-slate-200 shadow-[4px_0_6px_-4px_rgba(15,23,42,0.10)] py-2.5 pl-3.5 pr-2.5 text-left align-middle transition-colors">
                          <div className="font-bold uppercase text-slate-900 break-words leading-snug text-[13px]">
                            {item.namaNasabah}
                          </div>
                          {item.noId && (
                            <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 leading-snug">
                              ID {item.noId}
                            </div>
                          )}
                          {kelompokCenterLine && (
                            <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 leading-snug">
                              {kelompokCenterLine}
                            </div>
                          )}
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
                          <div className="tabular-nums font-bold text-teal-700 text-[15px] tracking-tight leading-snug">
                            {formatRupiah(item.hariRayaBalance)}
                          </div>
                          {hasPengambilan ? (
                            <>
                              <div className="text-[11px] font-bold tabular-nums text-red-700 mt-0.5 leading-snug">
                                Ambil: {formatRupiah(item.hariRayaWithd)}
                              </div>
                              <div className="text-[11px] font-medium tabular-nums text-slate-500 mt-0.5 leading-snug">
                                Sisa Saldo: {sisaSaldo !== null ? formatRupiah(sisaSaldo) : '-'}
                              </div>
                            </>
                          ) : (
                            <div className="text-[11px] font-medium tabular-nums text-slate-400 mt-0.5 leading-snug">
                              —
                            </div>
                          )}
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
              const kelompokCenterLine = formatKelompokCenterLine(item.kelompok, item.noCenter);
              const cleanStaf = (item.namaStaf || '').trim();
              const stafDisplay = cleanStaf && cleanStaf !== '-' ? cleanStaf : '—';
              const sisaSaldo = getSisaSaldoHariRaya(item);
              const hasPengambilan = item.hariRayaWithd > 0;

              return (
                <article
                  key={item.id}
                  className="bg-white border border-slate-200 rounded-xl p-2.5 space-y-1.5"
                >
                  <div className="min-w-0">
                    <h3 className="text-[13px] font-bold uppercase text-slate-900 break-words leading-snug">
                      {item.namaNasabah}
                    </h3>
                    {item.noId && (
                      <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 leading-snug">
                        ID {item.noId}
                      </div>
                    )}
                    {kelompokCenterLine && (
                      <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 leading-snug">
                        {kelompokCenterLine}
                      </div>
                    )}
                    <div className="mt-0.5 text-[11px] font-medium text-slate-500 leading-snug">
                      Staf: <span className="font-semibold text-slate-800">{stafDisplay}</span>
                    </div>
                  </div>

                  {/* Unified Saldo Block (Saldo, Pengambilan, Sisa Saldo) */}
                  <div className="pt-1.5 border-t border-slate-100">
                    <div className="bg-teal-50/50 border border-teal-200/70 rounded-lg px-2.5 py-1.5">
                      <span className="block text-[10px] font-semibold text-teal-800/80 leading-tight">
                        Saldo
                      </span>
                      <span className="block text-[14px] font-bold tabular-nums tracking-tight text-teal-700 mt-0.5 leading-snug whitespace-nowrap">
                        {formatRupiah(item.hariRayaBalance)}
                      </span>
                      {hasPengambilan ? (
                        <>
                          <span className="block text-[11px] font-bold tabular-nums text-red-700 mt-0.5 leading-snug whitespace-nowrap">
                            Ambil: {formatRupiah(item.hariRayaWithd)}
                          </span>
                          <span className="block text-[10px] font-medium tabular-nums text-slate-600 mt-0.5 leading-snug whitespace-nowrap">
                            Sisa Saldo: {sisaSaldo !== null ? formatRupiah(sisaSaldo) : '-'}
                          </span>
                        </>
                      ) : (
                        <span className="block text-[11px] font-medium tabular-nums text-slate-400 mt-0.5 leading-snug">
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

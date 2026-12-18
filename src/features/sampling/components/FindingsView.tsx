import React, { useMemo, useState } from 'react';
import {
  AlertCircle,
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Clock,
  Trash2,
  TrendingDown,
} from 'lucide-react';
import type { FindingItem, SortDirection, SortField } from '../types/report';
import {
  formatCompactHariTanggal,
  formatFindingLoanIdentity,
  formatRupiah,
  formatShortKelompok,
} from '../utils/formatters';

interface FindingsViewProps {
  items: FindingItem[];
  totalFindingsCount: number;
  sortField: SortField;
  sortDirection: SortDirection;
  onSortChange: (field: SortField) => void;
  onUpdateKeterangan: (id: string, value: string) => void;
  onUpdateRtl: (id: string, value: string) => void;
  checkedTransfers: Record<string, boolean>;
  onToggleTransfer: (id: string) => void;
  checkedDobelAngsuran: Record<string, boolean>;
  onToggleDobelAngsuran: (id: string) => void;
  onDeleteManualResolution?: (id: string) => void;
}

const PAGE_SIZE = 50;

function getKonteksBadgeClass(konteks?: string): string {
  if (konteks === 'Pelunasan') {
    return 'bg-emerald-50 text-emerald-800 border-emerald-200';
  }
  if (konteks === 'Anggota Keluar') {
    return 'bg-amber-50 text-amber-800 border-amber-200';
  }
  return 'bg-teal-50 text-teal-800 border-teal-200';
}

export const FindingsView: React.FC<FindingsViewProps> = ({
  items,
  totalFindingsCount,
  sortField,
  sortDirection,
  onSortChange,
  onUpdateKeterangan,
  onUpdateRtl,
  checkedTransfers,
  onToggleTransfer,
  checkedDobelAngsuran,
  onToggleDobelAngsuran,
  onDeleteManualResolution,
}) => {
  const [page, setPage] = useState(1);

  const totalPages = Math.max(1, Math.ceil(items.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);

  const paginatedItems = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return items.slice(start, start + PAGE_SIZE);
  }, [items, safePage]);

  React.useEffect(() => {
    setPage(1);
  }, [items.length, sortField, sortDirection]);

  const renderSortIcon = (field: SortField) => {
    if (sortField !== field) {
      return <ArrowUpDown className="w-3.5 h-3.5 text-white/60" strokeWidth={1.75} />;
    }
    return sortDirection === 'asc' ? (
      <ArrowUp className="w-3.5 h-3.5 text-white" strokeWidth={2.25} />
    ) : (
      <ArrowDown className="w-3.5 h-3.5 text-white" strokeWidth={2.25} />
    );
  };

  if (totalFindingsCount === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-8 text-center">
        <div className="w-11 h-11 rounded-xl bg-teal-50 text-teal-700 flex items-center justify-center mx-auto mb-3">
          <CheckCircle2 className="w-5 h-5" strokeWidth={1.75} />
        </div>
        <h3 className="text-base font-semibold text-slate-900">
          Tidak Ada Kasus Naik PAR, OS Berkurang, atau Turun PAR
        </h3>
        <p className="text-sm text-slate-500 mt-1 max-w-md mx-auto">
          Tidak ditemukan nasabah yang memenuhi kriteria Naik PAR, OS Berkurang, maupun Turun PAR pada laporan yang diproses.
        </p>
      </div>
    );
  }

  if (items.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-8 text-center">
        <h3 className="text-base font-semibold text-slate-900">
          Tidak Ada Data yang Cocok dengan Filter
        </h3>
        <p className="text-sm text-slate-500 mt-1">
          Ubah kata kunci pencarian atau pilih opsi filter lain untuk menampilkan temuan.
        </p>
      </div>
    );
  }

  return (
    <section aria-label="Daftar Hasil Deteksi" className="space-y-1.5 sm:space-y-2">
      {/* Subtle Top Info Bar above Desktop Table */}
      <div className="hidden md:flex items-center justify-between px-0.5">
        <p className="text-xs text-teal-800/80 font-medium">
          Geser ke samping · Kolom pertama &amp; judul terkunci
        </p>
      </div>

      {/* Desktop High-Density Data Table */}
      <div className="hidden md:block bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
        <div className="overflow-auto max-h-[76vh]">
          <table className="w-full text-left border-separate border-spacing-0">
            <thead>
              <tr className="bg-[#0F5C5C] text-xs font-semibold text-white">
                <th className="sticky top-0 left-0 z-30 w-[184px] min-w-[184px] max-w-[184px] bg-[#0F5C5C] border-b border-r border-white/10 py-3 pl-3.5 pr-2.5 text-left whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => onSortChange('namaNasabah')}
                    className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                  >
                    Nama Nasabah
                    {renderSortIcon('namaNasabah')}
                  </button>
                </th>
                <th className="sticky top-0 left-[184px] z-30 w-[92px] min-w-[92px] bg-[#0F5C5C] border-b border-r border-white/15 shadow-[4px_0_8px_-4px_rgba(15,23,42,0.28)] py-3 px-2.5 text-center whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => onSortChange('noCenter')}
                    className="inline-flex items-center justify-center gap-1 text-white hover:text-teal-100 transition-colors mx-auto"
                  >
                    No Center
                    {renderSortIcon('noCenter')}
                  </button>
                </th>
                <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2.5 text-left whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => onSortChange('hariTanggal')}
                    className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                  >
                    Hari / Tanggal
                    {renderSortIcon('hariTanggal')}
                  </button>
                </th>
                <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2.5 text-left whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => onSortChange('namaStaf')}
                    className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                  >
                    Nama Staf
                    {renderSortIcon('namaStaf')}
                  </button>
                </th>
                <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2.5 text-left whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => onSortChange('status')}
                    className="inline-flex items-center gap-1 text-white hover:text-teal-100 transition-colors"
                  >
                    Status
                    {renderSortIcon('status')}
                  </button>
                </th>
                <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-3 text-right whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => onSortChange('jumlahOs')}
                    className="inline-flex items-center justify-end gap-1 text-white hover:text-teal-100 transition-colors ml-auto"
                  >
                    Jumlah OS
                    {renderSortIcon('jumlahOs')}
                  </button>
                </th>
                <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2 text-center whitespace-nowrap">
                  Transfer
                </th>
                <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2 text-center leading-tight w-[80px]">
                  Dobel Angsuran
                </th>
                <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-r border-white/10 py-3 px-2.5 text-left whitespace-nowrap min-w-[155px] w-[165px]">
                  Keterangan Manual
                </th>
                <th className="sticky top-0 z-20 bg-[#0F5C5C] border-b border-white/10 py-3 px-2.5 text-left leading-tight min-w-[155px] w-[165px]">
                  RTL (Rencana Tindak Lanjut)
                </th>
              </tr>
            </thead>
            <tbody className="text-sm bg-white">
              {paginatedItems.map((item) => {
                const isNaikPar = item.status === 'Naik PAR';
                const isTurunPar = item.status === 'Turun PAR';
                const isTransferChecked = Boolean(checkedTransfers[item.id]);
                const isDobelChecked = Boolean(checkedDobelAngsuran[item.id]);
                const { hari, tanggal } = formatCompactHariTanggal(item.hariTanggal);
                const shortKelompok = formatShortKelompok(item.kelompok);
                const isMultiLoan = Boolean(item.totalMemberLoans && item.totalMemberLoans > 1);
                const loanIdentity = formatFindingLoanIdentity(item);
                const idJenisParts = [
                  item.noId ? `ID ${item.noId}` : '',
                  !isMultiLoan ? item.jenis || '' : '',
                ].filter(Boolean);
                const stickyBgClass = isTransferChecked
                  ? 'bg-[#effbfa] group-hover:bg-[#e2f7f5]'
                  : isDobelChecked
                    ? 'bg-[#effbf5] group-hover:bg-[#e1f7ec]'
                    : 'bg-white group-hover:bg-[#f4fbfa]';
                return (
                  <tr
                    key={item.id}
                    className={`group transition-colors ${
                      isTransferChecked
                        ? 'bg-teal-50/40 hover:bg-teal-50/75'
                        : isDobelChecked
                          ? 'bg-emerald-50/40 hover:bg-emerald-50/75'
                          : 'bg-white hover:bg-teal-50/30'
                    }`}
                  >
                    <td
                      className={`sticky left-0 z-10 w-[184px] min-w-[184px] max-w-[184px] border-b border-slate-100 py-2.5 pl-3.5 pr-2.5 align-middle transition-colors ${stickyBgClass}`}
                    >
                      <div className="font-bold uppercase text-slate-900 break-words leading-snug text-[13px]">
                        {item.namaNasabah}
                      </div>
                      {idJenisParts.length > 0 ? (
                        <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 break-words leading-snug">
                          {idJenisParts.join(' · ')}
                        </div>
                      ) : item.isManualResolution ? (
                        <div className="text-[11px] text-teal-700 font-semibold mt-0.5 leading-snug">
                          Input Manual
                        </div>
                      ) : null}
                      {isMultiLoan && loanIdentity && (
                        <div className="mt-1">
                          <span className="inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold tabular-nums bg-slate-100 text-slate-700 border border-slate-200 leading-tight">
                            {loanIdentity}
                          </span>
                        </div>
                      )}
                      {shortKelompok && (
                        <div className="text-[11px] font-medium text-slate-500 tabular-nums mt-0.5 break-words leading-snug">
                          {shortKelompok}
                        </div>
                      )}
                    </td>
                    <td
                      className={`sticky left-[184px] z-10 w-[92px] min-w-[92px] border-b border-slate-100 border-r border-r-slate-200 shadow-[4px_0_6px_-4px_rgba(15,23,42,0.10)] py-2.5 px-2.5 text-center align-middle whitespace-nowrap transition-colors ${stickyBgClass}`}
                    >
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
                    <td className="border-b border-slate-100 py-2.5 px-2.5 align-middle whitespace-nowrap">
                      <span
                        className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-xs font-semibold border ${
                          isNaikPar
                            ? 'bg-red-50 text-red-700 border-red-200'
                            : isTurunPar
                              ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                              : 'bg-teal-50 text-teal-700 border-teal-200'
                        }`}
                      >
                        {isNaikPar ? (
                          <AlertCircle className="w-3.5 h-3.5 shrink-0" strokeWidth={2} />
                        ) : (
                          <TrendingDown className="w-3.5 h-3.5 shrink-0" strokeWidth={2} />
                        )}
                        {item.status}
                      </span>
                      {item.konteks && (
                        <div className="mt-1">
                          <span
                            className={`inline-flex items-center px-1.5 py-0.5 rounded-md text-[11px] font-semibold border ${getKonteksBadgeClass(item.konteks)}`}
                          >
                            {item.konteks}
                          </span>
                        </div>
                      )}
                      {item.isManualResolution && onDeleteManualResolution && (
                        <div className="mt-1">
                          <button
                            type="button"
                            onClick={() => onDeleteManualResolution(item.id)}
                            aria-label={`Hapus penyelesaian manual ${item.namaNasabah}`}
                            className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-md text-[11px] font-semibold bg-red-50 hover:bg-red-100 text-red-700 border border-red-200 transition-colors"
                          >
                            <Trash2 className="w-3 h-3 shrink-0" strokeWidth={1.9} />
                            Hapus
                          </button>
                        </div>
                      )}
                      {item.verifikasiDetail && (
                        <div
                          className={`mt-1 flex items-center gap-1 text-[11px] font-medium ${
                            item.verifikasiDetail === 'Terverifikasi Detail'
                              ? 'text-teal-700'
                              : 'text-amber-700'
                          }`}
                        >
                          {item.verifikasiDetail === 'Terverifikasi Detail' ? (
                            <CheckCircle2 className="w-3 h-3 shrink-0" strokeWidth={2} />
                          ) : (
                            <Clock className="w-3 h-3 shrink-0" strokeWidth={2} />
                          )}
                          <span>{item.verifikasiDetail}</span>
                        </div>
                      )}
                      {isTransferChecked && (
                        <div className="mt-1">
                          <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-md text-[11px] font-semibold bg-teal-50 text-teal-700 border border-teal-200">
                            <CheckCircle2 className="w-3 h-3 shrink-0" strokeWidth={2} />
                            Terverifikasi Transfer
                          </span>
                        </div>
                      )}
                    </td>
                    <td className="border-b border-slate-100 py-2.5 px-3 align-middle text-right whitespace-nowrap">
                      <span
                        className={`tabular-nums font-extrabold text-[15px] tracking-tight ${
                          isNaikPar && !isTransferChecked ? 'text-red-700' : 'text-teal-700'
                        }`}
                      >
                        {formatRupiah(item.jumlahOs)}
                      </span>
                    </td>
                    <td className="border-b border-slate-100 py-2.5 px-2 align-middle text-center whitespace-nowrap">
                      {item.isManualResolution ? (
                        <span className="text-slate-300 select-none" aria-hidden="true">
                          —
                        </span>
                      ) : (
                        <label className="inline-flex items-center justify-center min-h-[36px] min-w-[36px] cursor-pointer rounded-lg hover:bg-teal-50/70 transition-colors">
                          <input
                            type="checkbox"
                            checked={isTransferChecked}
                            onChange={() => onToggleTransfer(item.id)}
                            aria-label={`Tandai Transfer untuk ${item.namaNasabah}`}
                            className="w-4 h-4 rounded border-slate-300 text-teal-600 accent-teal-600 focus:ring-2 focus:ring-teal-600/20 cursor-pointer"
                          />
                        </label>
                      )}
                    </td>
                    <td className="border-b border-slate-100 py-2.5 px-2 align-middle text-center whitespace-nowrap">
                      {item.canToggleDobelAngsuran ? (
                        <label className="inline-flex items-center justify-center min-h-[36px] min-w-[36px] cursor-pointer rounded-lg hover:bg-emerald-50/80 transition-colors">
                          <input
                            type="checkbox"
                            checked={isDobelChecked}
                            onChange={() => onToggleDobelAngsuran(item.id)}
                            aria-label={`Tandai Dobel Angsuran (Turun PAR) untuk ${item.namaNasabah}`}
                            className="w-4 h-4 rounded border-slate-300 text-emerald-600 accent-emerald-600 focus:ring-2 focus:ring-emerald-600/20 cursor-pointer"
                          />
                        </label>
                      ) : (
                        <span className="text-slate-300 select-none" aria-hidden="true">
                          —
                        </span>
                      )}
                    </td>
                    <td className="border-b border-slate-100 py-2.5 px-2.5 align-middle">
                      <input
                        type="text"
                        value={item.keterangan}
                        onChange={(e) => onUpdateKeterangan(item.id, e.target.value)}
                        placeholder="Catatan..."
                        aria-label={`Keterangan manual untuk ${item.namaNasabah}`}
                        className="w-full min-h-[36px] px-2.5 py-1 text-xs bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
                      />
                    </td>
                    <td className="border-b border-slate-100 py-2.5 px-2.5 align-middle">
                      <input
                        type="text"
                        value={item.rtl}
                        onChange={(e) => onUpdateRtl(item.id, e.target.value)}
                        placeholder="Rencana tindak lanjut..."
                        aria-label={`RTL (Rencana Tindak Lanjut) untuk ${item.namaNasabah}`}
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

      {/* Mobile Touch-Friendly Card List */}
      <div className="md:hidden space-y-2">
        {paginatedItems.map((item) => {
          const isNaikPar = item.status === 'Naik PAR';
          const isTurunPar = item.status === 'Turun PAR';
          const isTransferChecked = Boolean(checkedTransfers[item.id]);
          const isDobelChecked = Boolean(checkedDobelAngsuran[item.id]);
          const { hari, tanggal } = formatCompactHariTanggal(item.hariTanggal);
          const shortKelompok = formatShortKelompok(item.kelompok);
          const isMultiLoan = Boolean(item.totalMemberLoans && item.totalMemberLoans > 1);
          const loanIdentity = formatFindingLoanIdentity(item);
          const idJenisText = [item.noId ? `ID ${item.noId}` : '', !isMultiLoan ? item.jenis : '']
            .filter(Boolean)
            .join(' · ');
          return (
            <article
              key={item.id}
              className={`border rounded-xl p-2.5 space-y-1.5 transition-colors ${
                isTransferChecked
                  ? 'bg-teal-50/40 border-teal-200'
                  : isDobelChecked
                    ? 'bg-emerald-50/40 border-emerald-200'
                    : 'bg-white border-slate-200'
              }`}
            >
              <div className="flex items-start justify-between gap-2">
                <div className="min-w-0">
                  <h3 className="text-[13px] font-bold uppercase text-slate-900 break-words leading-snug">
                    {item.namaNasabah}
                  </h3>
                  <div className="mt-0.5 flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-[11px] font-medium text-slate-500 leading-snug">
                    {idJenisText && (
                      <span className="tabular-nums whitespace-nowrap">
                        {idJenisText}
                      </span>
                    )}
                    {isMultiLoan && loanIdentity && (
                      <span className="inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold tabular-nums bg-slate-100 text-slate-700 border border-slate-200 whitespace-nowrap">
                        {loanIdentity}
                      </span>
                    )}
                    {item.noCenter && item.noCenter !== '-' && (
                      <span className="tabular-nums font-semibold text-slate-800 whitespace-nowrap">
                        Ctr {item.noCenter}
                      </span>
                    )}
                    {shortKelompok && (
                      <span className="tabular-nums whitespace-nowrap">
                        {shortKelompok}
                      </span>
                    )}
                    <span className="font-medium text-slate-700 whitespace-nowrap">{item.namaStaf}</span>
                  </div>
                </div>

                <div className="flex flex-col items-end shrink-0">
                  <span
                    className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded-md text-[11px] font-semibold border whitespace-nowrap ${
                      isNaikPar
                        ? 'bg-red-50 text-red-700 border-red-200'
                        : isTurunPar
                          ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                          : 'bg-teal-50 text-teal-700 border-teal-200'
                    }`}
                  >
                    {isNaikPar ? (
                      <AlertCircle className="w-3 h-3 shrink-0" strokeWidth={2} />
                    ) : (
                      <TrendingDown className="w-3 h-3 shrink-0" strokeWidth={2} />
                    )}
                    {item.status}
                  </span>
                  {item.konteks && (
                    <span
                      className={`mt-0.5 inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-semibold border ${getKonteksBadgeClass(item.konteks)}`}
                    >
                      {item.konteks}
                    </span>
                  )}
                  {item.verifikasiDetail && (
                    <span
                      className={`mt-0.5 inline-flex items-center gap-1 text-[10px] font-medium ${
                        item.verifikasiDetail === 'Terverifikasi Detail'
                          ? 'text-teal-700'
                          : 'text-amber-700'
                      }`}
                    >
                      {item.verifikasiDetail === 'Terverifikasi Detail' ? (
                        <CheckCircle2 className="w-3 h-3 shrink-0" strokeWidth={2} />
                      ) : (
                        <Clock className="w-3 h-3 shrink-0" strokeWidth={2} />
                      )}
                      {item.verifikasiDetail}
                    </span>
                  )}
                  {isTransferChecked && (
                    <span className="mt-0.5 inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-semibold bg-teal-50 text-teal-700 border border-teal-200">
                      <CheckCircle2 className="w-3 h-3 shrink-0" strokeWidth={2} />
                      Terverifikasi Transfer
                    </span>
                  )}
                </div>
              </div>

              <div className="flex items-center justify-between gap-2 pt-1.5 border-t border-slate-100">
                <div className="leading-snug">
                  {tanggal ? (
                    <div className="flex items-baseline gap-1.5">
                      <span className="text-xs font-bold text-teal-700">{hari}</span>
                      <span className="text-[11px] font-medium text-slate-500 tabular-nums">{tanggal}</span>
                    </div>
                  ) : (
                    <span className="text-xs font-bold text-teal-700">{hari}</span>
                  )}
                </div>
                <span
                  className={`text-[15px] font-extrabold tabular-nums tracking-tight shrink-0 whitespace-nowrap ${
                    isNaikPar && !isTransferChecked ? 'text-red-700' : 'text-teal-700'
                  }`}
                >
                  {formatRupiah(item.jumlahOs)}
                </span>
              </div>

              {item.isManualResolution ? (
                onDeleteManualResolution && (
                  <div className="flex justify-end">
                    <button
                      type="button"
                      onClick={() => onDeleteManualResolution(item.id)}
                      aria-label={`Hapus penyelesaian manual ${item.namaNasabah}`}
                      className="min-h-[32px] px-2.5 py-1 text-[11px] font-semibold bg-red-50 hover:bg-red-100 text-red-700 border border-red-200 rounded-lg inline-flex items-center justify-center gap-1.5 transition-colors"
                    >
                      <Trash2 className="w-3.5 h-3.5 shrink-0" strokeWidth={1.85} />
                      Hapus Penyelesaian Manual
                    </button>
                  </div>
                )
              ) : (
                <div
                  className={
                    item.canToggleDobelAngsuran ? 'grid grid-cols-2 gap-1.5' : 'flex flex-col'
                  }
                >
                  <label className="flex items-center justify-between gap-2 min-h-[32px] px-2 py-1 rounded-lg border border-slate-200 bg-slate-50/80 hover:bg-teal-50/50 cursor-pointer transition-colors">
                    <span className="text-[11px] font-semibold text-slate-700 leading-tight">
                      Verifikasi Transfer
                    </span>
                    <input
                      type="checkbox"
                      checked={isTransferChecked}
                      onChange={() => onToggleTransfer(item.id)}
                      className="w-4 h-4 shrink-0 rounded border-slate-300 text-teal-600 accent-teal-600 cursor-pointer"
                    />
                  </label>

                  {item.canToggleDobelAngsuran && (
                    <label className="flex items-center justify-between gap-2 min-h-[32px] px-2 py-1 rounded-lg border border-emerald-200/80 bg-emerald-50/40 hover:bg-emerald-50/80 cursor-pointer transition-colors">
                      <span className="text-[11px] font-semibold text-emerald-900 leading-tight">
                        Dobel Angsuran
                      </span>
                      <input
                        type="checkbox"
                        checked={isDobelChecked}
                        onChange={() => onToggleDobelAngsuran(item.id)}
                        className="w-4 h-4 shrink-0 rounded border-emerald-300 text-emerald-600 accent-emerald-600 cursor-pointer"
                      />
                    </label>
                  )}
                </div>
              )}

              <div className="grid grid-cols-2 gap-1.5">
                <input
                  id={`ket-${item.id}`}
                  type="text"
                  value={item.keterangan}
                  onChange={(e) => onUpdateKeterangan(item.id, e.target.value)}
                  placeholder="Keterangan..."
                  aria-label={`Keterangan manual untuk ${item.namaNasabah}`}
                  className="w-full min-h-[32px] px-2 py-1 text-xs bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
                />

                <input
                  id={`rtl-${item.id}`}
                  type="text"
                  value={item.rtl}
                  onChange={(e) => onUpdateRtl(item.id, e.target.value)}
                  placeholder="RTL..."
                  aria-label={`RTL (Rencana Tindak Lanjut) untuk ${item.namaNasabah}`}
                  className="w-full min-h-[32px] px-2 py-1 text-xs bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
                />
              </div>
            </article>
          );
        })}
      </div>

      {/* Pagination Bar */}
      {totalPages > 1 && (
        <div className="bg-white border border-slate-200 rounded-xl px-3 sm:px-4 py-2.5 sm:py-3 flex flex-wrap items-center justify-between gap-2 sm:gap-3 text-[11px] sm:text-xs text-slate-600">
          <span className="tabular-nums font-medium">
            Halaman {safePage} dari {totalPages} ({items.length} baris)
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
  );
};

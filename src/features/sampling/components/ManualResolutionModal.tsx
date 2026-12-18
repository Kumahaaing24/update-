import React, { useEffect, useRef, useState } from 'react';
import { PlusCircle, Trash2, X } from 'lucide-react';
import type { ManualParResolution } from '../types/report';
import { formatRupiah } from '../utils/formatters';

interface ManualResolutionModalProps {
  open: boolean;
  isConfirmOpen?: boolean;
  staffSuggestions: string[];
  existingItems: ManualParResolution[];
  onSave: (entry: {
    namaAnggota: string;
    namaStaf: string;
    jumlahOs: number;
    keterangan: string;
  }) => void;
  onRequestDelete: (item: ManualParResolution) => void;
  onClose: () => void;
}

function formatNumericInput(raw: string): string {
  const digits = raw.replace(/\D/g, '');
  if (!digits) return '';
  const numeric = parseInt(digits, 10);
  if (Number.isNaN(numeric) || numeric === 0) return '';
  return numeric.toLocaleString('id-ID');
}

function parseNumericInput(formatted: string): number {
  const digits = formatted.replace(/\D/g, '');
  if (!digits) return 0;
  const val = parseInt(digits, 10);
  return Number.isNaN(val) ? 0 : val;
}

export const ManualResolutionModal: React.FC<ManualResolutionModalProps> = ({
  open,
  isConfirmOpen = false,
  staffSuggestions,
  existingItems,
  onSave,
  onRequestDelete,
  onClose,
}) => {
  const [namaAnggota, setNamaAnggota] = useState('');
  const [namaStaf, setNamaStaf] = useState('');
  const [outstandingText, setOutstandingText] = useState('');
  const [keterangan, setKeterangan] = useState('');
  const [errorMessage, setErrorMessage] = useState('');

  const namaInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!open) return;

    setErrorMessage('');
    const focusTimer = window.setTimeout(() => {
      namaInputRef.current?.focus();
    }, 10);

    const previousOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';

    return () => {
      window.clearTimeout(focusTimer);
      document.body.style.overflow = previousOverflow;
    };
  }, [open]);

  useEffect(() => {
    if (!open || isConfirmOpen) return;

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };

    window.addEventListener('keydown', handleKeyDown);
    return () => {
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [open, isConfirmOpen, onClose]);

  if (!open) return null;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanNama = namaAnggota.trim();
    const cleanStaf = namaStaf.trim();
    const jumlahOs = parseNumericInput(outstandingText);
    const cleanKet = keterangan.trim();

    if (!cleanNama) {
      setErrorMessage('Nama Anggota wajib diisi.');
      return;
    }
    if (!cleanStaf) {
      setErrorMessage('Nama Staf wajib diisi.');
      return;
    }
    if (jumlahOs <= 0) {
      setErrorMessage('Jumlah Outstanding wajib diisi lebih dari Rp 0.');
      return;
    }

    onSave({
      namaAnggota: cleanNama,
      namaStaf: cleanStaf,
      jumlahOs,
      keterangan: cleanKet,
    });

    setNamaAnggota('');
    setNamaStaf('');
    setOutstandingText('');
    setKeterangan('');
    setErrorMessage('');
  };

  return (
    <div
      className="fixed inset-0 z-40 flex items-center justify-center p-3 sm:p-4 bg-slate-900/50 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="manual-resolution-modal-title"
      onClick={onClose}
    >
      <div
        className="w-full max-w-lg max-h-[90vh] flex flex-col bg-white border border-slate-200 rounded-2xl shadow-xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-4 py-3.5 sm:px-5 sm:py-4 border-b border-slate-200 flex items-start justify-between gap-3">
          <div className="flex items-start gap-2.5 sm:gap-3 min-w-0">
            <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-teal-50 border border-teal-100 text-teal-700 flex items-center justify-center shrink-0">
              <PlusCircle className="w-4 h-4 sm:w-5 sm:h-5" strokeWidth={2} />
            </div>
            <div className="min-w-0">
              <h2
                id="manual-resolution-modal-title"
                className="text-sm sm:text-base font-bold tracking-tight text-slate-900"
              >
                Tambah Penyelesaian PAR Manual
              </h2>
              <p className="text-[11px] sm:text-xs text-slate-500 mt-0.5">
                Otomatis masuk ke daftar Turun PAR, Total Penurunan PAR, dan rekap teks.
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup form penyelesaian manual"
            className="w-8 h-8 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100 flex items-center justify-center shrink-0 transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600"
          >
            <X className="w-4 h-4" strokeWidth={2} />
          </button>
        </div>

        {/* Body */}
        <div className="p-4 sm:p-5 overflow-y-auto space-y-4">
          <form id="manual-par-form" onSubmit={handleSubmit} className="space-y-3" noValidate>
            {errorMessage && (
              <div
                role="alert"
                className="px-3 py-2 rounded-lg bg-red-50 border border-red-200 text-xs font-medium text-red-700"
              >
                {errorMessage}
              </div>
            )}

            <div>
              <label
                htmlFor="manual-nama-anggota"
                className="block text-xs font-semibold text-slate-700 mb-1"
              >
                Nama Anggota <span className="text-red-600">*</span>
              </label>
              <input
                ref={namaInputRef}
                id="manual-nama-anggota"
                type="text"
                value={namaAnggota}
                onChange={(e) => {
                  setNamaAnggota(e.target.value);
                  if (errorMessage) setErrorMessage('');
                }}
                placeholder="Masukkan nama anggota..."
                required
                className="w-full min-h-[40px] sm:min-h-[42px] px-3 py-2 text-xs sm:text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
              />
            </div>

            <div>
              <label
                htmlFor="manual-nama-staf"
                className="block text-xs font-semibold text-slate-700 mb-1"
              >
                Nama Staf <span className="text-red-600">*</span>
              </label>
              <input
                id="manual-nama-staf"
                type="text"
                list={staffSuggestions.length > 0 ? 'manual-staf-suggestions' : undefined}
                value={namaStaf}
                onChange={(e) => {
                  setNamaStaf(e.target.value);
                  if (errorMessage) setErrorMessage('');
                }}
                placeholder="Masukkan nama staf..."
                required
                className="w-full min-h-[40px] sm:min-h-[42px] px-3 py-2 text-xs sm:text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
              />
              {staffSuggestions.length > 0 && (
                <datalist id="manual-staf-suggestions">
                  {staffSuggestions.map((staf) => (
                    <option key={staf} value={staf} />
                  ))}
                </datalist>
              )}
            </div>

            <div>
              <label
                htmlFor="manual-jumlah-os"
                className="block text-xs font-semibold text-slate-700 mb-1"
              >
                Jumlah Outstanding <span className="text-red-600">*</span>
              </label>
              <div className="relative flex items-center">
                <span className="absolute left-3 text-xs sm:text-sm font-semibold text-slate-500 select-none pointer-events-none">
                  Rp
                </span>
                <input
                  id="manual-jumlah-os"
                  type="text"
                  inputMode="numeric"
                  value={outstandingText}
                  onChange={(e) => {
                    setOutstandingText(formatNumericInput(e.target.value));
                    if (errorMessage) setErrorMessage('');
                  }}
                  placeholder="0"
                  required
                  className="w-full min-h-[40px] sm:min-h-[42px] pl-9 pr-3 py-2 text-xs sm:text-sm font-semibold tabular-nums bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
                />
              </div>
            </div>

            <div>
              <label
                htmlFor="manual-keterangan"
                className="block text-xs font-semibold text-slate-700 mb-1"
              >
                Keterangan <span className="text-slate-400 font-normal">(opsional)</span>
              </label>
              <input
                id="manual-keterangan"
                type="text"
                value={keterangan}
                onChange={(e) => setKeterangan(e.target.value)}
                placeholder="Contoh: Transfer masuk malam sebelumnya"
                className="w-full min-h-[40px] sm:min-h-[42px] px-3 py-2 text-xs sm:text-sm bg-slate-50 border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
              />
            </div>
          </form>

          {/* Existing Manual Resolutions Management List */}
          {existingItems.length > 0 && (
            <div className="pt-3 border-t border-slate-200 space-y-2">
              <div className="flex items-center justify-between gap-2">
                <h3 className="text-xs font-bold text-slate-700">
                  Penyelesaian Manual Tersimpan ({existingItems.length})
                </h3>
              </div>

              <ul className="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden max-h-44 overflow-y-auto">
                {existingItems.map((item) => (
                  <li
                    key={item.id}
                    className="px-3 py-2 bg-slate-50/50 flex items-center justify-between gap-2.5"
                  >
                    <div className="min-w-0 flex-1">
                      <div className="flex flex-wrap items-baseline gap-x-1.5 gap-y-0.5 text-xs">
                        <span className="font-semibold text-slate-900 break-words">
                          {item.namaAnggota}
                        </span>
                        <span className="text-slate-500">({item.namaStaf})</span>
                      </div>
                      <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 mt-0.5 text-[11px]">
                        <span className="tabular-nums font-bold text-teal-700 whitespace-nowrap">
                          {formatRupiah(item.jumlahOs)}
                        </span>
                        {item.keterangan && (
                          <span className="text-slate-500 truncate max-w-[200px]">
                            {item.keterangan}
                          </span>
                        )}
                      </div>
                    </div>

                    <button
                      type="button"
                      onClick={() => onRequestDelete(item)}
                      aria-label={`Hapus penyelesaian manual ${item.namaAnggota}`}
                      className="min-h-[32px] px-2 py-1 text-[11px] font-semibold text-red-700 bg-red-50 hover:bg-red-100 border border-red-200 rounded-lg inline-flex items-center gap-1 whitespace-nowrap shrink-0 transition-colors"
                    >
                      <Trash2 className="w-3.5 h-3.5 shrink-0" strokeWidth={1.85} />
                      Hapus
                    </button>
                  </li>
                ))}
              </ul>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-4 py-3 sm:px-5 sm:py-3.5 border-t border-slate-200 bg-slate-50/70 flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="min-h-[38px] sm:min-h-[42px] px-4 py-1.5 text-xs sm:text-sm font-semibold text-slate-700 bg-white hover:bg-slate-100 border border-slate-300 rounded-lg transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-2"
          >
            Batal
          </button>
          <button
            type="submit"
            form="manual-par-form"
            className="min-h-[38px] sm:min-h-[42px] px-4 py-1.5 text-xs sm:text-sm font-semibold text-white bg-teal-600 hover:bg-teal-700 active:scale-[0.99] rounded-lg transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-2"
          >
            Simpan
          </button>
        </div>
      </div>
    </div>
  );
};

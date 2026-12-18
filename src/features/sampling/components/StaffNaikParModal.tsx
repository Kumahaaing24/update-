import React, { useEffect, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertCircle,
  CheckCircle2,
  Save,
  X,
} from 'lucide-react';
import { formatRupiah } from '../utils/formatters';
import type { SharedNaikParItem, SharedNaikParMeta } from '../utils/sharedNaikParSync';

export interface StaffNaikParModalProps {
  open: boolean;
  staffDisplayName: string;
  items: SharedNaikParItem[];
  meta: SharedNaikParMeta | null;
  onSaveItemNotes: (params: {
    itemId: string;
    safeKey: string;
    keterangan: string;
    rtl: string;
  }) => Promise<{ ok: boolean; syncedToCloud: boolean }>;
  onClose: () => void;
}

interface DraftFields {
  keterangan: string;
  rtl: string;
}

export const StaffNaikParModal: React.FC<StaffNaikParModalProps> = ({
  open,
  staffDisplayName,
  items,
  meta,
  onSaveItemNotes,
  onClose,
}) => {
  const [drafts, setDrafts] = useState<Record<string, DraftFields>>({});
  const [savingMap, setSavingMap] = useState<Record<string, boolean>>({});
  const [savedNoticeMap, setSavedNoticeMap] = useState<Record<string, string>>({});

  // Sync incoming item values when modal opens or items update from server
  useEffect(() => {
    if (!open) return;
    setDrafts((prev) => {
      const next: Record<string, DraftFields> = {};
      for (const item of items) {
        next[item.id] = prev[item.id] ?? {
          keterangan: item.keterangan || '',
          rtl: item.rtl || '',
        };
      }
      return next;
    });
  }, [open, items]);

  useEffect(() => {
    if (!open) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    window.addEventListener('keydown', handleKeyDown);
    return () => {
      document.body.style.overflow = prevOverflow;
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [open, onClose]);

  const totalOs = useMemo(
    () => items.reduce((sum, item) => sum + (Number(item.jumlahOs) || 0), 0),
    [items]
  );

  if (!open) return null;

  const handleFieldChange = (
    item: SharedNaikParItem,
    field: 'keterangan' | 'rtl',
    value: string
  ) => {
    setDrafts((prev) => {
      const current = prev[item.id] ?? {
        keterangan: item.keterangan || '',
        rtl: item.rtl || '',
      };
      return {
        ...prev,
        [item.id]: {
          ...current,
          [field]: value,
        },
      };
    });
    setSavedNoticeMap((prev) => {
      if (!prev[item.id]) return prev;
      const next = { ...prev };
      delete next[item.id];
      return next;
    });
  };

  const handleSaveItem = async (item: SharedNaikParItem) => {
    const draft = drafts[item.id] ?? {
      keterangan: item.keterangan || '',
      rtl: item.rtl || '',
    };
    const cleanKet = draft.keterangan.trim();
    const cleanRtl = draft.rtl.trim();

    if (
      cleanKet === (item.keterangan || '').trim() &&
      cleanRtl === (item.rtl || '').trim()
    ) {
      setSavedNoticeMap((prev) => ({ ...prev, [item.id]: 'Tersimpan' }));
      return;
    }

    setSavingMap((prev) => ({ ...prev, [item.id]: true }));
    try {
      const res = await onSaveItemNotes({
        itemId: item.id,
        safeKey: item.safeKey,
        keterangan: cleanKet,
        rtl: cleanRtl,
      });
      if (res.ok) {
        setSavedNoticeMap((prev) => ({
          ...prev,
          [item.id]: res.syncedToCloud ? 'Tersimpan ke cabang' : 'Tersimpan lokal',
        }));
      }
    } finally {
      setSavingMap((prev) => ({ ...prev, [item.id]: false }));
    }
  };

  const modalContent = (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-2.5 sm:p-4 bg-slate-900/55 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="staff-naik-par-modal-title"
      onClick={onClose}
    >
      <div
        className="w-full max-w-md sm:max-w-2xl max-h-[92dvh] sm:max-h-[90vh] flex flex-col bg-white border border-rose-200 rounded-2xl shadow-2xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-3.5 py-3 sm:px-5 sm:py-4 bg-rose-600 text-white flex items-start justify-between gap-2.5 shrink-0">
          <div className="flex items-start gap-2.5 sm:gap-3 min-w-0">
            <div className="w-9 h-9 sm:w-10 sm:h-10 rounded-xl bg-white/15 text-white flex items-center justify-center shrink-0 mt-0.5">
              <AlertCircle className="w-5 h-5" strokeWidth={2.2} />
            </div>
            <div className="min-w-0">
              <h2
                id="staff-naik-par-modal-title"
                className="text-base sm:text-lg font-extrabold tracking-tight leading-snug break-words"
              >
                Daftar Kenaikan PAR — {staffDisplayName}
              </h2>
              <div className="mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs sm:text-sm text-rose-100">
                <span className="font-bold tabular-nums text-white">
                  {items.length} anggota Naik PAR
                </span>
                <span aria-hidden="true">·</span>
                <span className="font-bold tabular-nums text-white">
                  Total OS {formatRupiah(totalOs)}
                </span>
                {meta?.publishedAtLabel && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span className="tabular-nums">
                      Dikirim {meta.publishedAtLabel}
                    </span>
                  </>
                )}
              </div>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup daftar Kenaikan PAR"
            className="w-9 h-9 rounded-lg bg-white/10 hover:bg-white/20 text-white flex items-center justify-center shrink-0 transition-colors cursor-pointer"
          >
            <X className="w-4 h-4" strokeWidth={2.2} />
          </button>
        </div>

        {/* Body */}
        <div className="p-3 sm:p-5 overflow-y-auto overflow-x-hidden overscroll-contain space-y-3.5 sm:space-y-4 bg-slate-50 flex-1">
          {items.length === 0 ? (
            <div className="bg-white border border-slate-200 rounded-xl p-8 text-center">
              <CheckCircle2 className="w-9 h-9 text-teal-600 mx-auto mb-2.5" />
              <p className="text-base font-semibold text-slate-800">
                Tidak ada data Kenaikan PAR aktif untuk Anda.
              </p>
            </div>
          ) : (
            items.map((item) => {
              const draft = drafts[item.id] ?? {
                keterangan: item.keterangan || '',
                rtl: item.rtl || '',
              };
              const isDirty =
                draft.keterangan.trim() !== (item.keterangan || '').trim() ||
                draft.rtl.trim() !== (item.rtl || '').trim();
              const isSaving = Boolean(savingMap[item.id]);
              const savedNotice = savedNoticeMap[item.id];

              return (
                <article
                  key={item.id}
                  className="bg-white border border-slate-200 border-l-4 border-l-rose-600 rounded-xl p-4 sm:p-5 space-y-4 shadow-xs"
                >
                  {/* Top Info Row */}
                  <div className="flex flex-col sm:flex-row sm:items-start sm:justify-between gap-2.5">
                    <div className="min-w-0 space-y-1">
                      <h3 className="text-base sm:text-lg font-extrabold uppercase text-slate-900 break-words leading-snug">
                        {item.namaNasabah}
                      </h3>
                      <div className="flex flex-wrap items-center gap-x-2 gap-y-1 text-sm text-slate-600 leading-relaxed">
                        <span className="font-bold text-slate-800 tabular-nums">
                          No Center: {item.noCenter}
                        </span>
                        {item.noId && (
                          <span className="tabular-nums text-slate-500">
                            · ID {item.noId}
                          </span>
                        )}
                        {item.hariTanggal && item.hariTanggal !== '-' && (
                          <span className="text-teal-700 font-medium">
                            · {item.hariTanggal}
                          </span>
                        )}
                      </div>
                    </div>

                    <div className="flex flex-row items-center justify-between sm:flex-col sm:items-end gap-2 pt-1 sm:pt-0 shrink-0">
                      <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg text-xs font-bold bg-rose-50 text-rose-700 border border-rose-200">
                        <AlertCircle className="w-3.5 h-3.5 shrink-0" strokeWidth={2.2} />
                        {item.status}
                      </span>
                      <span className="text-base sm:text-lg font-extrabold tabular-nums text-rose-700 tracking-tight">
                        {formatRupiah(item.jumlahOs)}
                      </span>
                    </div>
                  </div>

                  {/* Editable Keterangan Manual & RTL */}
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5 pt-3 border-t border-slate-100">
                    <div className="min-w-0">
                      <label
                        htmlFor={`staff-par-ket-${item.id}`}
                        className="block text-sm sm:text-[15px] font-semibold text-slate-800 mb-1.5"
                      >
                        Keterangan Manual
                      </label>
                      <input
                        id={`staff-par-ket-${item.id}`}
                        type="text"
                        value={draft.keterangan}
                        onChange={(e) =>
                          handleFieldChange(item, 'keterangan', e.target.value)
                        }
                        onBlur={() => {
                          if (isDirty) void handleSaveItem(item);
                        }}
                        placeholder="Tulis keterangan / kendala..."
                        className="w-full min-h-[46px] px-3.5 py-2.5 text-base leading-normal bg-slate-50 border border-slate-200 rounded-xl text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
                      />
                    </div>

                    <div className="min-w-0">
                      <label
                        htmlFor={`staff-par-rtl-${item.id}`}
                        className="block text-sm sm:text-[15px] font-semibold text-slate-800 mb-1.5"
                      >
                        Rencana Tindak Lanjut (RTL)
                      </label>
                      <input
                        id={`staff-par-rtl-${item.id}`}
                        type="text"
                        value={draft.rtl}
                        onChange={(e) => handleFieldChange(item, 'rtl', e.target.value)}
                        onBlur={() => {
                          if (isDirty) void handleSaveItem(item);
                        }}
                        placeholder="Tulis rencana tindak lanjut..."
                        className="w-full min-h-[46px] px-3.5 py-2.5 text-base leading-normal bg-slate-50 border border-slate-200 rounded-xl text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
                      />
                    </div>
                  </div>

                  {/* Save Row */}
                  <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5 pt-1">
                    <div className="text-xs sm:text-sm text-slate-500 leading-snug">
                      {savedNotice ? (
                        <span className="inline-flex items-center gap-1.5 font-semibold text-emerald-700">
                          <CheckCircle2 className="w-4 h-4 shrink-0" strokeWidth={2} />
                          {savedNotice}
                        </span>
                      ) : item.updatedAtLabel ? (
                        <span>
                          Diperbarui {item.updatedAtLabel}
                          {item.updatedByName ? ` oleh ${item.updatedByName}` : ''}
                        </span>
                      ) : (
                        <span>Edit Keterangan Manual / RTL lalu tekan Simpan</span>
                      )}
                    </div>

                    <button
                      type="button"
                      disabled={isSaving || !isDirty}
                      onClick={() => void handleSaveItem(item)}
                      className={`w-full sm:w-auto min-h-[44px] sm:min-h-[38px] px-4 py-2 rounded-xl text-sm font-bold inline-flex items-center justify-center gap-2 transition-colors shrink-0 ${
                        isDirty
                          ? 'bg-teal-600 hover:bg-teal-700 text-white cursor-pointer shadow-xs'
                          : 'bg-slate-100 text-slate-400 cursor-default'
                      }`}
                    >
                      <Save className="w-4 h-4 shrink-0" strokeWidth={2} />
                      <span>{isSaving ? 'Menyimpan...' : 'Simpan'}</span>
                    </button>
                  </div>
                </article>
              );
            })
          )}
        </div>

        {/* Footer */}
        <div className="px-3.5 py-3 sm:px-5 border-t border-slate-200 bg-white flex items-center justify-end shrink-0">
          <button
            type="button"
            onClick={onClose}
            className="w-full sm:w-auto min-h-[44px] sm:min-h-[40px] px-5 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 text-sm font-bold transition-colors cursor-pointer"
          >
            Tutup
          </button>
        </div>
      </div>
    </div>
  );

  return createPortal(modalContent, document.body);
};

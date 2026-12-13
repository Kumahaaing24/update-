import { useEffect, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  Calendar,
  ChevronLeft,
  ChevronRight,
  RotateCcw,
  X,
} from 'lucide-react';
import { formatIsoDateToDisplayLabel } from '../utils/formatters';
import { useFullscreenPortalContext } from './TableFullscreenWrapper';

interface DisbursementDatePickerProps {
  selectedDateIso: string;
  onChangeDate: (nextIso: string) => void;
  variant: 'toolbar' | 'fullscreen';
  label?: string;
  shortLabel?: string;
  fullscreenLabel?: string;
  fullscreenShortLabel?: string;
  modalTitle?: string;
}

const MONTH_NAMES_ID = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
];

const WEEKDAY_SHORT_ID = ['Min', 'Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab'];

function toIsoDate(year: number, monthIdx: number, day: number): string {
  return `${year}-${String(monthIdx + 1).padStart(2, '0')}-${String(
    day
  ).padStart(2, '0')}`;
}

function parseIsoParts(
  iso: string
): { year: number; monthIdx: number; day: number } | null {
  const m = String(iso || '')
    .trim()
    .match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const year = parseInt(m[1], 10);
  const monthIdx = parseInt(m[2], 10) - 1;
  const day = parseInt(m[3], 10);
  if (monthIdx < 0 || monthIdx > 11 || day < 1 || day > 31) return null;
  return { year, monthIdx, day };
}

function getTodayIso(): string {
  const now = new Date();
  return toIsoDate(now.getFullYear(), now.getMonth(), now.getDate());
}

export function DisbursementDatePicker({
  selectedDateIso,
  onChangeDate,
  variant,
  label = 'Tanggal Pencairan',
  shortLabel = 'Tanggal',
  fullscreenLabel = 'Tanggal Cair',
  fullscreenShortLabel = 'Tgl',
  modalTitle = 'Pilih Tanggal Pencairan',
}: DisbursementDatePickerProps) {
  const [isOpen, setIsOpen] = useState(false);
  const { isCssLandscape } = useFullscreenPortalContext();

  const todayIso = useMemo(() => getTodayIso(), []);

  const getInitialMonth = () => {
    const selectedParts = parseIsoParts(selectedDateIso);
    if (selectedParts) {
      return { year: selectedParts.year, monthIdx: selectedParts.monthIdx };
    }
    const now = new Date();
    return { year: now.getFullYear(), monthIdx: now.getMonth() };
  };

  const [viewYear, setViewYear] = useState<number>(() => getInitialMonth().year);
  const [viewMonth, setViewMonth] = useState<number>(
    () => getInitialMonth().monthIdx
  );

  const openPicker = () => {
    const init = getInitialMonth();
    setViewYear(init.year);
    setViewMonth(init.monthIdx);
    setIsOpen(true);
  };

  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        setIsOpen(false);
      }
    };
    window.addEventListener('keydown', handleKeyDown, true);
    return () => window.removeEventListener('keydown', handleKeyDown, true);
  }, [isOpen]);

  const selectedLabel = useMemo(
    () => (selectedDateIso ? formatIsoDateToDisplayLabel(selectedDateIso) : ''),
    [selectedDateIso]
  );

  const shortSelectedLabel = useMemo(() => {
    if (!selectedLabel) return '';
    // e.g. "09 Des 2026" -> "09 Des" for tight mobile widths if needed
    const parts = selectedLabel.split(' ');
    return parts.length >= 2 ? `${parts[0]} ${parts[1]}` : selectedLabel;
  }, [selectedLabel]);

  const calendarCells = useMemo(() => {
    const firstDayWeekday = new Date(viewYear, viewMonth, 1).getDay();
    const daysInMonth = new Date(viewYear, viewMonth + 1, 0).getDate();
    const cells: Array<{ day: number; iso: string } | null> = [];
    for (let i = 0; i < firstDayWeekday; i++) {
      cells.push(null);
    }
    for (let d = 1; d <= daysInMonth; d++) {
      cells.push({ day: d, iso: toIsoDate(viewYear, viewMonth, d) });
    }
    return cells;
  }, [viewYear, viewMonth]);

  const handlePrevMonth = () => {
    if (viewMonth === 0) {
      setViewMonth(11);
      setViewYear((y) => y - 1);
    } else {
      setViewMonth((m) => m - 1);
    }
  };

  const handleNextMonth = () => {
    if (viewMonth === 11) {
      setViewMonth(0);
      setViewYear((y) => y + 1);
    } else {
      setViewMonth((m) => m + 1);
    }
  };

  const handleSelectIso = (iso: string) => {
    onChangeDate(iso);
    setIsOpen(false);
  };

  const handleClear = () => {
    onChangeDate('');
    setIsOpen(false);
  };

  const triggerNode =
    variant === 'toolbar' ? (
      <div className="inline-flex items-center shrink-0">
        <button
          type="button"
          onClick={openPicker}
          className={`inline-flex items-center gap-1.5 px-2 sm:px-2.5 py-1 border text-[11px] font-bold shadow-2xs transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
            selectedDateIso
              ? 'bg-[#0f5c63] hover:bg-[#0b4846] text-white border-[#0f5c63] rounded-l-lg border-r-0'
              : 'bg-white hover:bg-teal-50 text-slate-700 hover:text-[#0f5c63] border-slate-200 hover:border-teal-300 rounded-lg'
          }`}
          title={
            selectedDateIso
              ? `${label}: ${selectedLabel} (Klik untuk ubah)`
              : modalTitle
          }
          aria-label={modalTitle}
        >
          <Calendar className="w-3.5 h-3.5 shrink-0" />
          {selectedDateIso ? (
            <>
              <span className="hidden sm:inline">{selectedLabel}</span>
              <span className="sm:hidden">{shortSelectedLabel}</span>
            </>
          ) : (
            <>
              <span className="hidden sm:inline">{label}</span>
              <span className="sm:hidden">{shortLabel}</span>
            </>
          )}
        </button>
        {selectedDateIso && (
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              onChangeDate('');
            }}
            className="inline-flex items-center justify-center px-1.5 py-1 rounded-r-lg bg-[#0b4846] hover:bg-[#08383d] text-white border border-[#0f5c63] text-[11px] font-bold shadow-2xs transition-colors cursor-pointer shrink-0 self-stretch"
            title={`Reset filter ${label.toLowerCase()}`}
            aria-label={`Reset ${label.toLowerCase()}`}
          >
            <X className="w-3.5 h-3.5 shrink-0" />
          </button>
        )}
      </div>
    ) : (
      <div className="inline-flex items-center shrink-0">
        <button
          type="button"
          onClick={openPicker}
          className={`inline-flex items-center gap-1 sm:gap-1.5 px-2 sm:px-2.5 py-1.5 border text-[11px] sm:text-xs font-bold transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
            selectedDateIso
              ? 'bg-teal-50 hover:bg-white text-[#08383d] border-teal-200 rounded-l-xl border-r-0'
              : 'bg-[#0f5c63] hover:bg-[#157078] border-cyan-600 text-white rounded-xl'
          }`}
          title={
            selectedDateIso
              ? `${label}: ${selectedLabel} (Klik untuk ubah)`
              : modalTitle
          }
          aria-label={modalTitle}
        >
          <Calendar className="w-3.5 h-3.5 shrink-0" />
          {selectedDateIso ? (
            <>
              <span className="hidden sm:inline">{selectedLabel}</span>
              <span className="sm:hidden">{shortSelectedLabel}</span>
            </>
          ) : (
            <>
              <span className="hidden sm:inline">{fullscreenLabel}</span>
              <span className="sm:hidden">{fullscreenShortLabel}</span>
            </>
          )}
        </button>
        {selectedDateIso && (
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              onChangeDate('');
            }}
            className="inline-flex items-center justify-center px-1.5 py-1.5 rounded-r-xl bg-teal-200 hover:bg-teal-300 text-[#08383d] border border-teal-200 text-[11px] sm:text-xs font-bold transition-colors cursor-pointer shrink-0 self-stretch"
            title={`Reset filter ${label.toLowerCase()}`}
            aria-label={`Reset ${label.toLowerCase()}`}
          >
            <X className="w-3.5 h-3.5 shrink-0" />
          </button>
        )}
      </div>
    );

  const pickerCard = (
    <div
      data-topmost-modal="true"
      onClick={(e) => e.stopPropagation()}
      className={`bg-white rounded-2xl border border-slate-200 shadow-2xl overflow-hidden flex flex-col ${
        isCssLandscape
          ? 'w-full max-w-[340px] max-h-[94%]'
          : 'w-full max-w-[340px] sm:max-w-[360px] max-h-[88dvh]'
      }`}
    >
      {/* Header */}
      <div className="bg-[#08383d] text-white px-3.5 sm:px-4 py-2 sm:py-2.5 flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <Calendar className="w-4 h-4 text-teal-300 shrink-0" />
          <div className="min-w-0">
            <h4 className="text-xs sm:text-sm font-extrabold leading-tight truncate">
              {modalTitle}
            </h4>
            <p className="text-[10.5px] text-cyan-200 truncate">
              {selectedLabel
                ? `Aktif: ${selectedLabel}`
                : 'Menampilkan semua tanggal'}
            </p>
          </div>
        </div>
        <button
          type="button"
          onClick={() => setIsOpen(false)}
          className="inline-flex items-center justify-center w-7 h-7 rounded-lg bg-[#0f5c63] hover:bg-rose-600 text-white transition-colors cursor-pointer shrink-0"
          aria-label="Tutup pemilih tanggal"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      {/* Calendar Body */}
      <div className="p-3 sm:p-3.5 overflow-y-auto space-y-2.5">
        <div className="space-y-2">
          <div className="flex items-center justify-between gap-2">
            <button
              type="button"
              onClick={handlePrevMonth}
              className="w-7 h-7 rounded-lg border border-slate-200 bg-slate-50 hover:bg-teal-50 hover:border-teal-300 text-slate-700 flex items-center justify-center transition-colors cursor-pointer"
              aria-label="Bulan sebelumnya"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <div className="text-xs sm:text-sm font-extrabold text-slate-800 tracking-tight">
              {MONTH_NAMES_ID[viewMonth]} {viewYear}
            </div>
            <button
              type="button"
              onClick={handleNextMonth}
              className="w-7 h-7 rounded-lg border border-slate-200 bg-slate-50 hover:bg-teal-50 hover:border-teal-300 text-slate-700 flex items-center justify-center transition-colors cursor-pointer"
              aria-label="Bulan berikutnya"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>

          <div className="grid grid-cols-7 gap-1 text-center">
            {WEEKDAY_SHORT_ID.map((wd) => (
              <div
                key={wd}
                className="text-[10px] font-bold text-slate-400 uppercase py-0.5"
              >
                {wd}
              </div>
            ))}
            {calendarCells.map((cell, idx) => {
              if (!cell) {
                return (
                  <div
                    key={`empty_${idx}`}
                    className={isCssLandscape ? 'h-7' : 'h-8 sm:h-9'}
                  />
                );
              }
              const isSelected = cell.iso === selectedDateIso;
              const isToday = cell.iso === todayIso;

              return (
                <button
                  key={cell.iso}
                  type="button"
                  onClick={() => handleSelectIso(cell.iso)}
                  title={formatIsoDateToDisplayLabel(cell.iso)}
                  className={`flex items-center justify-center rounded-lg text-xs font-bold tabular-nums transition-colors cursor-pointer ${
                    isCssLandscape ? 'h-7' : 'h-8 sm:h-9'
                  } ${
                    isSelected
                      ? 'bg-[#0f5c63] text-white shadow-xs'
                      : isToday
                      ? 'bg-teal-50 text-[#0f5c63] border border-teal-300 hover:bg-teal-100'
                      : 'text-slate-700 hover:bg-slate-100'
                  }`}
                >
                  {cell.day}
                </button>
              );
            })}
          </div>
        </div>

        <div className="flex items-center gap-1.5 pt-2 border-t border-slate-100">
          <button
            type="button"
            onClick={handleClear}
            className={`flex-1 inline-flex items-center justify-center gap-1 px-2.5 py-1.5 rounded-xl border text-[11px] font-bold transition-colors cursor-pointer ${
              !selectedDateIso
                ? 'bg-teal-50 text-[#0f5c63] border-teal-300'
                : 'bg-white hover:bg-slate-50 text-slate-700 border-slate-200'
            }`}
          >
            <RotateCcw className="w-3 h-3 shrink-0" />
            <span>Semua Tanggal</span>
          </button>
          <button
            type="button"
            onClick={() => handleSelectIso(todayIso)}
            className="px-2.5 py-1.5 rounded-xl bg-slate-100 hover:bg-teal-50 text-slate-700 hover:text-[#0f5c63] border border-slate-200 hover:border-teal-300 text-[11px] font-bold transition-colors cursor-pointer whitespace-nowrap"
          >
            Hari Ini
          </button>
        </div>
      </div>
    </div>
  );

  return (
    <>
      {triggerNode}

      {isOpen &&
        typeof document !== 'undefined' &&
        createPortal(
          isCssLandscape ? (
            <div className="fixed inset-0 z-[120] overflow-hidden">
              <div
                className="landscape-rotate-shell bg-slate-950/50 backdrop-blur-[2px] flex items-center justify-center p-2.5 sm:p-4"
                role="dialog"
                aria-modal="true"
                aria-label={modalTitle}
                onClick={() => setIsOpen(false)}
              >
                {pickerCard}
              </div>
            </div>
          ) : (
            <div
              className="fixed inset-0 z-[120] bg-slate-950/50 backdrop-blur-[2px] flex items-center justify-center p-3 sm:p-4"
              role="dialog"
              aria-modal="true"
              aria-label={modalTitle}
              onClick={() => setIsOpen(false)}
            >
              {pickerCard}
            </div>
          ),
          document.body
        )}
    </>
  );
}

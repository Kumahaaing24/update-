import { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  EyeOff,
  FileSpreadsheet,
  Layers,
  RotateCcw,
  Save,
  Settings2,
  Table2,
  X,
} from 'lucide-react';
import type {
  TableBuiltinColumnDef,
  TableCustomizationEntry,
} from '../types/branch';
import {
  useTableCustomization,
  type TableCustomizationBranchOverrides,
} from '../contexts/TableCustomizationContext';
import {
  sanitizeExcelColLetter,
  sanitizeTableCustomizationEntry,
} from '../utils/excelParser';
import {
  extractExcelRangeTable,
  getAvailableSheetOptions,
} from '../utils/tableRangeEngine';

interface TableCustomizeModalProps {
  open: boolean;
  onClose: () => void;
  tableId: string;
  tableTitle: string;
  defaultSheet?: string;
  defaultStartCol?: string;
  defaultEndCol?: string;
  defaultHeaderRow?: number;
  defaultDataStartRow?: number;
  /** If true, this table is natively driven by an Excel Range (e.g., Progres BULANAN/TAHUNAN, Lain-Lain Excel) */
  rangeNative?: boolean;
  builtinColumns?: TableBuiltinColumnDef[];
  /** Optional hook returning atomic branch config overrides to persist in the same single cloud write */
  getSaveExtraConfig?: (
    savedEntry: TableCustomizationEntry
  ) => TableCustomizationBranchOverrides | undefined;
  /** Optional hook returning atomic default branch config overrides to reset in the same single cloud write */
  getResetExtraConfig?: () => TableCustomizationBranchOverrides | undefined;
  /** Optional legacy hook to keep specialized column configs in sync when saving */
  onSaveExtra?: (savedEntry: TableCustomizationEntry) => void;
  /** Optional legacy hook to reset specialized column configs */
  onResetExtra?: () => void;
}

const EMPTY_BUILTIN_COLUMNS: TableBuiltinColumnDef[] = [];

export function TableCustomizeModal({
  open,
  onClose,
  tableId,
  tableTitle,
  defaultSheet = 'BULANAN',
  defaultStartCol = 'A',
  defaultEndCol = 'J',
  defaultHeaderRow = 1,
  defaultDataStartRow = 2,
  rangeNative = false,
  builtinColumns = EMPTY_BUILTIN_COLUMNS,
  getSaveExtraConfig,
  getResetExtraConfig,
  onSaveExtra,
  onResetExtra,
}: TableCustomizeModalProps) {
  const {
    sheets,
    tableCustomizations,
    saveTableCustomization,
    resetTableCustomization,
  } = useTableCustomization();

  const sheetOptions = useMemo(() => getAvailableSheetOptions(sheets), [sheets]);
  const savedEntry = tableCustomizations[tableId];

  const [useRangeMode, setUseRangeMode] = useState<boolean>(
    rangeNative ? true : Boolean(savedEntry?.useRangeMode)
  );
  const [sheet, setSheet] = useState<string>(savedEntry?.sheet || defaultSheet);
  const [startCol, setStartCol] = useState<string>(
    savedEntry?.startCol || defaultStartCol
  );
  const [endCol, setEndCol] = useState<string>(
    savedEntry?.endCol || defaultEndCol
  );
  const [headerRow, setHeaderRow] = useState<string>(
    String(savedEntry?.headerRow || defaultHeaderRow)
  );
  const [dataStartRow, setDataStartRow] = useState<string>(
    String(savedEntry?.dataStartRow || defaultDataStartRow)
  );
  const [customHeaders, setCustomHeaders] = useState<Record<string, string>>(
    savedEntry?.customHeaders ? { ...savedEntry.customHeaders } : {}
  );
  const [customMapping, setCustomMapping] = useState<Record<string, string>>(
    savedEntry?.customMapping ? { ...savedEntry.customMapping } : {}
  );
  const [saving, setSaving] = useState(false);

  const builtinColumnsRef = useRef<TableBuiltinColumnDef[]>(builtinColumns);
  builtinColumnsRef.current = builtinColumns;
  const onCloseRef = useRef(onClose);
  onCloseRef.current = onClose;

  // Sync draft state whenever modal opens or target table changes
  useEffect(() => {
    if (!open) return;
    const current = tableCustomizations[tableId];
    setUseRangeMode(rangeNative ? true : Boolean(current?.useRangeMode));
    setSheet(current?.sheet || defaultSheet);
    setStartCol(current?.startCol || defaultStartCol);
    setEndCol(current?.endCol || defaultEndCol);
    setHeaderRow(String(current?.headerRow || defaultHeaderRow));
    setDataStartRow(String(current?.dataStartRow || defaultDataStartRow));
    setCustomHeaders(current?.customHeaders ? { ...current.customHeaders } : {});

    // Pre-populate built-in column letters if not yet overridden in customMapping
    const nextMapping: Record<string, string> = current?.customMapping
      ? { ...current.customMapping }
      : {};
    const cols = builtinColumnsRef.current;
    if (!rangeNative && cols.length > 0) {
      cols.forEach((c) => {
        if (c.colLetter && !nextMapping[c.key]) {
          nextMapping[c.key] = c.colLetter;
        }
      });
    }
    setCustomMapping(nextMapping);
  }, [
    open,
    tableId,
    tableCustomizations,
    rangeNative,
    defaultSheet,
    defaultStartCol,
    defaultEndCol,
    defaultHeaderRow,
    defaultDataStartRow,
  ]);

  useEffect(() => {
    if (!open) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onCloseRef.current();
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [open]);

  const previewConfig = useMemo<TableCustomizationEntry>(
    () =>
      sanitizeTableCustomizationEntry(
        {
          useRangeMode: rangeNative ? true : useRangeMode,
          sheet,
          startCol,
          endCol,
          headerRow: Number(headerRow) || defaultHeaderRow,
          dataStartRow: Number(dataStartRow) || defaultDataStartRow,
          customHeaders,
          customMapping,
        },
        {
          sheet: defaultSheet,
          startCol: defaultStartCol,
          endCol: defaultEndCol,
          headerRow: defaultHeaderRow,
          dataStartRow: defaultDataStartRow,
        }
      ),
    [
      rangeNative,
      useRangeMode,
      sheet,
      startCol,
      endCol,
      headerRow,
      dataStartRow,
      customHeaders,
      customMapping,
      defaultSheet,
      defaultStartCol,
      defaultEndCol,
      defaultHeaderRow,
      defaultDataStartRow,
    ]
  );

  const rangePreview = useMemo(
    () => extractExcelRangeTable(sheets, previewConfig),
    [sheets, previewConfig]
  );

  if (!open || typeof document === 'undefined') return null;

  const isRangeActive = rangeNative || useRangeMode;

  const handleColLetterInput = (val: string) =>
    val.toUpperCase().replace(/[^A-Z]/g, '').slice(0, 3);

  const handleSave = async () => {
    setSaving(true);
    try {
      const sanitized = sanitizeTableCustomizationEntry(
        {
          useRangeMode: rangeNative ? true : useRangeMode,
          sheet,
          startCol: sanitizeExcelColLetter(startCol, defaultStartCol),
          endCol: sanitizeExcelColLetter(endCol, defaultEndCol),
          headerRow: Number(headerRow) || defaultHeaderRow,
          dataStartRow: Number(dataStartRow) || defaultDataStartRow,
          customHeaders,
          customMapping,
        },
        {
          sheet: defaultSheet,
          startCol: defaultStartCol,
          endCol: defaultEndCol,
          headerRow: defaultHeaderRow,
          dataStartRow: defaultDataStartRow,
        }
      );

      const extraConfig = getSaveExtraConfig?.(sanitized);
      await saveTableCustomization(tableId, sanitized, extraConfig);
      if (!getSaveExtraConfig) {
        onSaveExtra?.(sanitized);
      }
      onClose();
    } finally {
      setSaving(false);
    }
  };

  const handleReset = async () => {
    setSaving(true);
    try {
      const extraConfig = getResetExtraConfig?.();
      await resetTableCustomization(tableId, extraConfig);
      if (!getResetExtraConfig) {
        onResetExtra?.();
      }
      onClose();
    } finally {
      setSaving(false);
    }
  };

  return createPortal(
    <div
      className="fixed inset-0 z-[70] bg-slate-950/55 backdrop-blur-[2px] flex items-center justify-center p-3 sm:p-4"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="bg-white w-full max-w-2xl max-h-[90vh] rounded-2xl shadow-2xl border border-slate-200 flex flex-col overflow-hidden">
        {/* Header */}
        <div className="bg-[#08383d] text-white px-4 sm:px-5 py-3.5 flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-9 h-9 rounded-xl bg-teal-500/20 border border-teal-300/30 flex items-center justify-center shrink-0">
              <Settings2 className="w-4.5 h-4.5 text-teal-200" />
            </div>
            <div className="min-w-0">
              <h3 className="text-sm sm:text-base font-extrabold leading-tight truncate">
                Atur Tabel · {tableTitle}
              </h3>
              <p className="text-[11px] text-cyan-200 truncate">
                Khusus Manajer Cabang · Tersinkron otomatis ke semua staf
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="w-8 h-8 rounded-lg bg-white/10 hover:bg-white/20 flex items-center justify-center text-white transition-colors cursor-pointer shrink-0"
            aria-label="Tutup pengaturan tabel"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Scrollable Body */}
        <div className="p-4 sm:p-5 overflow-y-auto space-y-4 text-xs">
          {/* Mode Switcher (for specialized tables that also have a built-in view) */}
          {!rangeNative && (
            <div className="rounded-xl bg-slate-50 border border-slate-200 p-3 space-y-2">
              <div className="text-[11px] font-extrabold text-slate-700 uppercase tracking-wide flex items-center gap-1.5">
                <Layers className="w-3.5 h-3.5 text-[#0f5c63]" />
                Mode Sumber Tabel
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                <button
                  type="button"
                  onClick={() => setUseRangeMode(false)}
                  className={`text-left px-3 py-2.5 rounded-xl border transition-all cursor-pointer ${
                    !useRangeMode
                      ? 'bg-[#0f5c63] text-white border-[#0f5c63] shadow-sm'
                      : 'bg-white text-slate-700 border-slate-200 hover:border-teal-300'
                  }`}
                >
                  <div className="font-extrabold text-xs flex items-center gap-1.5">
                    <Table2 className="w-3.5 h-3.5 shrink-0" />
                    <span>Bawaan &amp; Custom Mapping</span>
                  </div>
                  <p
                    className={`text-[10px] mt-0.5 leading-snug ${
                      !useRangeMode ? 'text-teal-100' : 'text-slate-500'
                    }`}
                  >
                    Pertahankan fitur bawaan, atur huruf kolom &amp; judul tampilan
                  </p>
                </button>
                <button
                  type="button"
                  onClick={() => setUseRangeMode(true)}
                  className={`text-left px-3 py-2.5 rounded-xl border transition-all cursor-pointer ${
                    useRangeMode
                      ? 'bg-[#0f5c63] text-white border-[#0f5c63] shadow-sm'
                      : 'bg-white text-slate-700 border-slate-200 hover:border-teal-300'
                  }`}
                >
                  <div className="font-extrabold text-xs flex items-center gap-1.5">
                    <FileSpreadsheet className="w-3.5 h-3.5 shrink-0" />
                    <span>Rentang Kolom Excel (Awal–Akhir)</span>
                  </div>
                  <p
                    className={`text-[10px] mt-0.5 leading-snug ${
                      useRangeMode ? 'text-teal-100' : 'text-slate-500'
                    }`}
                  >
                    Baca otomatis semua kolom di antara Kolom Awal hingga Akhir
                  </p>
                </button>
              </div>
            </div>
          )}

          {/* Section 1: Referensi Sheet & Rentang Kolom (Kolom Awal - Kolom Akhir) */}
          <div className="rounded-xl border border-teal-200/80 bg-teal-50/40 p-3.5 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-[11px] font-extrabold text-[#0f5c63] uppercase tracking-wide flex items-center gap-1.5">
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Referensi Sheet &amp; Rentang Kolom
              </div>
              {!isRangeActive && (
                <span className="text-[10px] font-semibold text-slate-500">
                  Aktifkan mode Rentang Kolom di atas untuk membaca rentang otomatis
                </span>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-12 gap-2.5">
              <label className="sm:col-span-6 block">
                <span className="block text-[11px] font-bold text-slate-700 mb-1">
                  Referensi Sheet Excel
                </span>
                <select
                  value={sheet}
                  onChange={(e) => setSheet(e.target.value)}
                  className="w-full px-2.5 py-2 rounded-lg border border-slate-300 bg-white text-xs font-bold text-slate-800 focus:outline-none focus:border-[#0f5c63]"
                >
                  {sheetOptions.map((opt) => (
                    <option key={opt.name} value={opt.name}>
                      {opt.name} ({opt.rowCount} baris)
                    </option>
                  ))}
                  {!sheetOptions.some(
                    (o) => o.name.toUpperCase() === sheet.toUpperCase()
                  ) &&
                    sheet && <option value={sheet}>{sheet}</option>}
                </select>
              </label>

              <label className="sm:col-span-3 block">
                <span className="block text-[11px] font-bold text-slate-700 mb-1">
                  Kolom Awal
                </span>
                <input
                  type="text"
                  maxLength={3}
                  value={startCol}
                  onChange={(e) =>
                    setStartCol(handleColLetterInput(e.target.value))
                  }
                  placeholder={defaultStartCol}
                  className="w-full px-2.5 py-2 rounded-lg border border-slate-300 bg-white text-xs font-mono font-extrabold uppercase text-center text-slate-900 focus:outline-none focus:border-[#0f5c63]"
                />
              </label>

              <label className="sm:col-span-3 block">
                <span className="block text-[11px] font-bold text-slate-700 mb-1">
                  Kolom Akhir
                </span>
                <input
                  type="text"
                  maxLength={3}
                  value={endCol}
                  onChange={(e) =>
                    setEndCol(handleColLetterInput(e.target.value))
                  }
                  placeholder={defaultEndCol}
                  className="w-full px-2.5 py-2 rounded-lg border border-slate-300 bg-white text-xs font-mono font-extrabold uppercase text-center text-slate-900 focus:outline-none focus:border-[#0f5c63]"
                />
              </label>
            </div>

            {isRangeActive && (
              <>
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 pt-0.5">
                  <label className="block">
                    <span className="block text-[10px] font-bold text-slate-600 mb-1">
                      Baris Judul (Header)
                    </span>
                    <input
                      type="number"
                      min={1}
                      max={1000}
                      value={headerRow}
                      onChange={(e) => setHeaderRow(e.target.value)}
                      className="w-full px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white text-xs font-mono font-bold text-slate-900 focus:outline-none focus:border-[#0f5c63]"
                    />
                  </label>
                  <label className="block">
                    <span className="block text-[10px] font-bold text-slate-600 mb-1">
                      Baris Mulai Data
                    </span>
                    <input
                      type="number"
                      min={1}
                      max={5000}
                      value={dataStartRow}
                      onChange={(e) => setDataStartRow(e.target.value)}
                      className="w-full px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white text-xs font-mono font-bold text-slate-900 focus:outline-none focus:border-[#0f5c63]"
                    />
                  </label>
                  <div className="col-span-2 flex items-end">
                    <div className="w-full rounded-lg bg-white border border-teal-200 px-2.5 py-1.5 flex items-center justify-between gap-2">
                      <span className="text-[11px] font-bold text-teal-800">
                        {rangePreview.activeColumns.length} kolom aktif
                      </span>
                      <span className="inline-flex items-center gap-1 text-[10px] font-semibold text-slate-500">
                        <EyeOff className="w-3 h-3 text-amber-600 shrink-0" />
                        {rangePreview.hiddenEmptyCount} header kosong disembunyikan
                      </span>
                    </div>
                  </div>
                </div>

                <p className="text-[10px] text-slate-600 leading-relaxed">
                  Kolom dengan sel header kosong pada baris {previewConfig.headerRow} di
                  Excel otomatis disembunyikan (Auto-Hide). Cukup kosongkan judul kolom di
                  Excel bila ingin menyembunyikannya.
                </p>
              </>
            )}
          </div>

          {/* Section 2: Kustomisasi Referensi Kolom & Judul Tampilan (Opsional) */}
          <div className="rounded-xl border border-slate-200 bg-white p-3.5 space-y-2.5">
            <div>
              <div className="text-[11px] font-extrabold text-slate-800 uppercase tracking-wide">
                Kustomisasi Kolom &amp; Judul Tampilan (Opsional)
              </div>
              <p className="text-[10px] text-slate-500 mt-0.5">
                Kosongkan Judul Tampilan agar otomatis mengikuti teks header asli dari
                file Excel (atau judul bawaan).
              </p>
            </div>

            {isRangeActive ? (
              rangePreview.activeColumns.length === 0 ? (
                <div className="rounded-lg bg-amber-50 border border-amber-200 px-3 py-3 text-[11px] text-amber-800 font-medium">
                  Belum ada header aktif yang terbaca pada sheet{' '}
                  <strong>{previewConfig.sheet}</strong> rentang{' '}
                  <strong>
                    {previewConfig.startCol}–{previewConfig.endCol}
                  </strong>{' '}
                  (baris {previewConfig.headerRow}). Pastikan file Excel sudah diunggah
                  atau sesuaikan huruf Kolom Awal–Akhir.
                </div>
              ) : (
                <div className="space-y-1.5 max-h-[250px] overflow-y-auto pr-1">
                  <div className="grid grid-cols-12 gap-2 px-2 py-1 text-[10px] font-bold text-slate-500 uppercase">
                    <div className="col-span-4">Header Asli Excel</div>
                    <div className="col-span-2 text-center">Ref. Kolom</div>
                    <div className="col-span-6">Judul Tampilan (Opsional)</div>
                  </div>
                  {rangePreview.activeColumns.map((col) => {
                    const mappedVal =
                      customMapping[col.baseLetter] ?? col.sourceLetter;
                    const customTitleVal = customHeaders[col.baseLetter] ?? '';
                    return (
                      <div
                        key={col.baseLetter}
                        className="grid grid-cols-12 gap-2 items-center bg-slate-50/80 border border-slate-200/80 rounded-lg px-2 py-1.5"
                      >
                        <div className="col-span-4 min-w-0">
                          <span className="inline-block text-[10px] font-mono font-extrabold text-[#0f5c63] bg-teal-50 border border-teal-200 rounded px-1.5 py-0.5 mr-1.5">
                            {col.baseLetter}
                          </span>
                          <span
                            className="text-[11px] font-semibold text-slate-700 truncate align-middle"
                            title={col.originalHeader}
                          >
                            {col.originalHeader}
                          </span>
                        </div>
                        <div className="col-span-2">
                          <input
                            type="text"
                            maxLength={3}
                            value={mappedVal}
                            onChange={(e) => {
                              const next = handleColLetterInput(e.target.value);
                              setCustomMapping((prev) => ({
                                ...prev,
                                [col.baseLetter]: next,
                              }));
                            }}
                            placeholder={col.baseLetter}
                            className="w-full px-1.5 py-1 rounded border border-slate-300 bg-white text-[11px] font-mono font-bold uppercase text-center text-slate-900 focus:outline-none focus:border-[#0f5c63]"
                            title={`Referensi kolom Excel sumber untuk posisi ${col.baseLetter}`}
                          />
                        </div>
                        <div className="col-span-6">
                          <input
                            type="text"
                            maxLength={80}
                            value={customTitleVal}
                            onChange={(e) => {
                              const val = e.target.value;
                              setCustomHeaders((prev) => ({
                                ...prev,
                                [col.baseLetter]: val,
                              }));
                            }}
                            placeholder={col.originalHeader}
                            className="w-full px-2 py-1 rounded border border-slate-300 bg-white text-[11px] font-medium text-slate-800 placeholder:text-slate-400 focus:outline-none focus:border-[#0f5c63]"
                          />
                        </div>
                      </div>
                    );
                  })}
                </div>
              )
            ) : builtinColumns.length === 0 ? (
              <div className="rounded-lg bg-slate-50 border border-slate-200 px-3 py-3 text-[11px] text-slate-500">
                Aktifkan mode <strong>Rentang Kolom Excel (Awal–Akhir)</strong> di atas
                untuk menarik kolom kustom langsung dari sheet Excel.
              </div>
            ) : (
              <div className="space-y-1.5 max-h-[260px] overflow-y-auto pr-1">
                <div className="grid grid-cols-12 gap-2 px-2 py-1 text-[10px] font-bold text-slate-500 uppercase">
                  <div className="col-span-4">Kolom Bawaan</div>
                  <div className="col-span-2 text-center">Ref. Kolom</div>
                  <div className="col-span-6">Judul Tampilan (Opsional)</div>
                </div>
                {builtinColumns.map((col) => {
                  const hasMapping = Boolean(col.colLetter) && !col.lockMapping;
                  const mappedVal =
                    customMapping[col.key] ?? col.colLetter ?? '';
                  const customTitleVal = customHeaders[col.key] ?? '';
                  return (
                    <div
                      key={col.key}
                      className="grid grid-cols-12 gap-2 items-center bg-slate-50/80 border border-slate-200/80 rounded-lg px-2 py-1.5"
                    >
                      <div className="col-span-4 min-w-0">
                        <span
                          className="text-[11px] font-bold text-slate-800 truncate block"
                          title={col.defaultLabel}
                        >
                          {col.defaultLabel}
                        </span>
                      </div>
                      <div className="col-span-2">
                        {hasMapping ? (
                          <input
                            type="text"
                            maxLength={3}
                            value={mappedVal}
                            onChange={(e) => {
                              const next = handleColLetterInput(e.target.value);
                              setCustomMapping((prev) => ({
                                ...prev,
                                [col.key]: next,
                              }));
                            }}
                            placeholder={col.colLetter}
                            className="w-full px-1.5 py-1 rounded border border-slate-300 bg-white text-[11px] font-mono font-bold uppercase text-center text-slate-900 focus:outline-none focus:border-[#0f5c63]"
                            title={`Huruf kolom Excel sumber untuk ${col.defaultLabel}`}
                          />
                        ) : (
                          <div className="text-center text-[10px] font-mono text-slate-400">
                            {col.colLetter || 'Otomatis'}
                          </div>
                        )}
                      </div>
                      <div className="col-span-6">
                        <input
                          type="text"
                          maxLength={80}
                          value={customTitleVal}
                          onChange={(e) => {
                            const val = e.target.value;
                            setCustomHeaders((prev) => ({
                              ...prev,
                              [col.key]: val,
                            }));
                          }}
                          placeholder={col.defaultLabel}
                          className="w-full px-2 py-1 rounded border border-slate-300 bg-white text-[11px] font-medium text-slate-800 placeholder:text-slate-400 focus:outline-none focus:border-[#0f5c63]"
                        />
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>

        {/* Footer */}
        <div className="px-4 sm:px-5 py-3 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2 shrink-0">
          <button
            type="button"
            disabled={saving}
            onClick={() => void handleReset()}
            className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-white hover:bg-rose-50 text-rose-700 border border-rose-200 text-xs font-bold transition-colors cursor-pointer disabled:opacity-50"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            <span>Reset ke Bawaan</span>
          </button>

          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={saving}
              onClick={onClose}
              className="px-3.5 py-2 rounded-xl bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 text-xs font-bold transition-colors cursor-pointer disabled:opacity-50"
            >
              Batal
            </button>
            <button
              type="button"
              disabled={saving}
              onClick={() => void handleSave()}
              className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white text-xs font-bold shadow-sm transition-colors cursor-pointer disabled:opacity-50"
            >
              <Save className="w-3.5 h-3.5" />
              <span>{saving ? 'Menyimpan...' : 'Simpan Pengaturan'}</span>
            </button>
          </div>
        </div>
      </div>
    </div>,
    document.body
  );
}

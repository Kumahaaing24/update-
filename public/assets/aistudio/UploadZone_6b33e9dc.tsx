import React, { useEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRightLeft,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  FolderUp,
  Info,
  Plus,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import type { BatchProgress, FileParseError, ReportKind } from '../types/report';

interface UploadZoneProps {
  onPendapatanFilesSelected: (files: File[]) => void;
  onDetailFilesSelected: (files: File[]) => void;
  onTransferFilesSelected: (files: File[]) => void;
  onClearPendapatan: () => void;
  onClearDetail: () => void;
  onClearTransfer: () => void;
  pendapatanFileCount: number;
  detailFileCount: number;
  transferFileCount: number;
  activeUploadKind: ReportKind | null;
  progress: BatchProgress;
  errors: FileParseError[];
  ignoredIrrelevantFiles: string[];
  ignoredNonPdfCount: number;
  compact?: boolean;
  isConfirmOpen?: boolean;
}

async function readEntryFiles(entry: FileSystemEntry): Promise<File[]> {
  if (entry.isFile) {
    const fileEntry = entry as FileSystemFileEntry;
    return new Promise((resolve) => {
      fileEntry.file(
        (file) => resolve([file]),
        () => resolve([])
      );
    });
  }
  if (entry.isDirectory) {
    const dirEntry = entry as FileSystemDirectoryEntry;
    const reader = dirEntry.createReader();
    const collected: File[] = [];

    const readBatch = (): Promise<FileSystemEntry[]> =>
      new Promise((resolve) => {
        reader.readEntries(
          (entries) => resolve(entries),
          () => resolve([])
        );
      });

    let batch = await readBatch();
    while (batch.length > 0) {
      for (const child of batch) {
        const childFiles = await readEntryFiles(child);
        collected.push(...childFiles);
      }
      batch = await readBatch();
    }
    return collected;
  }
  return [];
}

async function extractDroppedFiles(dataTransfer: DataTransfer): Promise<File[]> {
  const items = dataTransfer.items;
  if (items && items.length > 0 && typeof items[0].webkitGetAsEntry === 'function') {
    const entries: FileSystemEntry[] = [];
    for (let i = 0; i < items.length; i++) {
      const entry = items[i].webkitGetAsEntry();
      if (entry) entries.push(entry);
    }
    if (entries.length > 0) {
      const nestedFiles = (await Promise.all(entries.map(readEntryFiles))).flat();
      if (nestedFiles.length > 0) {
        return nestedFiles;
      }
    }
  }
  return dataTransfer.files ? Array.from(dataTransfer.files) : [];
}

export const UploadZone: React.FC<UploadZoneProps> = ({
  onPendapatanFilesSelected,
  onDetailFilesSelected,
  onTransferFilesSelected,
  onClearPendapatan,
  onClearDetail,
  onClearTransfer,
  pendapatanFileCount,
  detailFileCount,
  transferFileCount,
  activeUploadKind,
  progress,
  errors,
  ignoredIrrelevantFiles,
  ignoredNonPdfCount,
  isConfirmOpen = false,
}) => {
  const pendapatanFileRef = useRef<HTMLInputElement>(null);
  const pendapatanFolderRef = useRef<HTMLInputElement>(null);
  const detailFileRef = useRef<HTMLInputElement>(null);
  const detailFolderRef = useRef<HTMLInputElement>(null);
  const transferFileRef = useRef<HTMLInputElement>(null);
  const transferFolderRef = useRef<HTMLInputElement>(null);
  const closeModalButtonRef = useRef<HTMLButtonElement>(null);

  const [isModalOpen, setIsModalOpen] = useState(false);
  const [draggingKind, setDraggingKind] = useState<ReportKind | null>(null);
  const [showErrors, setShowErrors] = useState(false);
  const [showIgnored, setShowIgnored] = useState(false);

  useEffect(() => {
    for (const ref of [pendapatanFolderRef, detailFolderRef, transferFolderRef]) {
      if (ref.current) {
        ref.current.setAttribute('webkitdirectory', '');
        ref.current.setAttribute('directory', '');
      }
    }
  }, []);

  useEffect(() => {
    if (!isModalOpen) return;

    closeModalButtonRef.current?.focus();
    const previousOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';

    return () => {
      document.body.style.overflow = previousOverflow;
    };
  }, [isModalOpen]);

  useEffect(() => {
    if (!isModalOpen || isConfirmOpen) return;

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        setIsModalOpen(false);
      }
    };

    window.addEventListener('keydown', handleKeyDown);
    return () => {
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [isModalOpen, isConfirmOpen]);

  const handleFileList = (fileList: FileList | null, kind: ReportKind) => {
    if (!fileList || fileList.length === 0 || progress.isProcessing) return;
    const filesArray = Array.from(fileList);
    setIsModalOpen(false);
    setDraggingKind(null);

    if (kind === 'pendapatan') {
      onPendapatanFilesSelected(filesArray);
      if (pendapatanFileRef.current) pendapatanFileRef.current.value = '';
      if (pendapatanFolderRef.current) pendapatanFolderRef.current.value = '';
    } else if (kind === 'detil_transaksi') {
      onDetailFilesSelected(filesArray);
      if (detailFileRef.current) detailFileRef.current.value = '';
      if (detailFolderRef.current) detailFolderRef.current.value = '';
    } else {
      onTransferFilesSelected(filesArray);
      if (transferFileRef.current) transferFileRef.current.value = '';
      if (transferFolderRef.current) transferFolderRef.current.value = '';
    }
  };

  const handleDragOver = (e: React.DragEvent, kind: ReportKind) => {
    e.preventDefault();
    if (!progress.isProcessing) {
      setDraggingKind(kind);
    }
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    setDraggingKind(null);
  };

  const handleDrop = async (e: React.DragEvent, kind: ReportKind) => {
    e.preventDefault();
    setDraggingKind(null);
    if (progress.isProcessing) return;

    const files = await extractDroppedFiles(e.dataTransfer);
    if (files.length === 0) return;

    setIsModalOpen(false);
    if (kind === 'pendapatan') {
      onPendapatanFilesSelected(files);
    } else if (kind === 'detil_transaksi') {
      onDetailFilesSelected(files);
    } else {
      onTransferFilesSelected(files);
    }
  };

  const totalFiles = pendapatanFileCount + detailFileCount + transferFileCount;
  const percentage =
    progress.total > 0 ? Math.round((progress.processed / progress.total) * 100) : 0;

  const processingLabel =
    activeUploadKind === 'detil_transaksi'
      ? 'Memproses Folder Detail'
      : activeUploadKind === 'data_transfer'
        ? 'Memproses Data Transfer'
        : 'Memproses Folder Pendapatan';

  return (
    <section
      aria-label="Unggah Folder Pendapatan, Folder Detail, dan Data Transfer"
      className="space-y-2.5 sm:space-y-3"
    >
      {/* Hidden inputs for Folder Pendapatan */}
      <input
        ref={pendapatanFileRef}
        type="file"
        accept=".pdf,.zip,.xlsx,.xls,.csv,application/pdf,application/zip,application/x-zip-compressed,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv"
        multiple
        className="sr-only"
        onChange={(e) => handleFileList(e.target.files, 'pendapatan')}
        aria-label="Pilih file PDF, Excel, CSV, atau ZIP laporan Pendapatan"
      />
      <input
        ref={pendapatanFolderRef}
        type="file"
        multiple
        className="sr-only"
        onChange={(e) => handleFileList(e.target.files, 'pendapatan')}
        aria-label="Pilih Folder Pendapatan"
      />

      {/* Hidden inputs for Folder Detail */}
      <input
        ref={detailFileRef}
        type="file"
        accept=".pdf,.zip,application/pdf,application/zip,application/x-zip-compressed"
        multiple
        className="sr-only"
        onChange={(e) => handleFileList(e.target.files, 'detil_transaksi')}
        aria-label="Pilih file PDF atau ZIP laporan Detail"
      />
      <input
        ref={detailFolderRef}
        type="file"
        multiple
        className="sr-only"
        onChange={(e) => handleFileList(e.target.files, 'detil_transaksi')}
        aria-label="Pilih Folder Detail"
      />

      {/* Hidden inputs for Data Transfer */}
      <input
        ref={transferFileRef}
        type="file"
        accept=".xlsx,.xls,.csv,.pdf,.zip,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv,application/pdf,application/zip,application/x-zip-compressed"
        multiple
        className="sr-only"
        onChange={(e) => handleFileList(e.target.files, 'data_transfer')}
        aria-label="Pilih file Excel, CSV, PDF, atau ZIP Data Transfer"
      />
      <input
        ref={transferFolderRef}
        type="file"
        multiple
        className="sr-only"
        onChange={(e) => handleFileList(e.target.files, 'data_transfer')}
        aria-label="Pilih Folder Data Transfer"
      />

      {progress.isProcessing ? (
        <div className="bg-white border border-teal-200 rounded-xl p-3 sm:p-4">
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-1.5 mb-2">
            <div className="min-w-0">
              <h2 className="text-xs sm:text-sm font-semibold text-slate-900">
                {processingLabel}: {progress.processed} / {progress.total} file...
              </h2>
              <p className="text-[11px] sm:text-xs text-slate-500 mt-0.5 truncate max-w-xl">
                Gelombang {progress.currentBatch} dari {progress.totalBatches}
                {progress.currentFileName ? ` · ${progress.currentFileName}` : ''}
              </p>
            </div>
            <span className="text-sm sm:text-base font-bold tabular-nums text-teal-700 shrink-0">
              {percentage}%
            </span>
          </div>

          <div
            className="w-full h-2 bg-slate-100 rounded-full overflow-hidden"
            role="progressbar"
            aria-valuenow={percentage}
            aria-valuemin={0}
            aria-valuemax={100}
          >
            <div
              className="h-full bg-teal-600 transition-transform duration-150 ease-out origin-left"
              style={{ transform: `scaleX(${Math.max(0.02, percentage / 100)})` }}
            />
          </div>
        </div>
      ) : (
        /* Unified Slim Upload Bar */
        <div
          className={`bg-white rounded-xl border transition-colors px-2.5 py-1.5 sm:px-3.5 sm:py-2 flex items-center justify-between gap-2 sm:gap-3 ${
            totalFiles > 0 ? 'border-teal-200' : 'border-slate-200'
          }`}
        >
          <div className="flex items-center gap-2 sm:gap-2.5 min-w-0 flex-1">
            <div className="w-7 h-7 sm:w-8 sm:h-8 rounded-lg bg-teal-50 border border-teal-100 text-teal-700 flex items-center justify-center shrink-0">
              <FolderUp className="w-3.5 h-3.5 sm:w-4 sm:h-4" strokeWidth={1.9} />
            </div>

            <div className="min-w-0 flex-1">
              {totalFiles > 0 ? (
                <div className="flex flex-col sm:flex-row sm:items-center sm:gap-2 leading-tight">
                  <p className="text-xs sm:text-[13px] font-bold text-slate-900 whitespace-nowrap">
                    <span className="tabular-nums text-teal-700">{totalFiles}</span>{' '}
                    laporan
                  </p>
                  <div className="flex flex-wrap items-center gap-x-2 gap-y-0 text-[10px] sm:text-xs text-slate-500">
                    <span className="whitespace-nowrap">
                      <span className="font-semibold tabular-nums text-slate-800">
                        {pendapatanFileCount}
                      </span>{' '}
                      Pendapatan
                    </span>
                    <span aria-hidden="true" className="text-slate-300">
                      ·
                    </span>
                    <span className="whitespace-nowrap">
                      <span className="font-semibold tabular-nums text-slate-800">
                        {detailFileCount}
                      </span>{' '}
                      Detail
                    </span>
                    <span aria-hidden="true" className="text-slate-300">
                      ·
                    </span>
                    <span className="whitespace-nowrap">
                      <span className="font-semibold tabular-nums text-slate-800">
                        {transferFileCount}
                      </span>{' '}
                      Transfer
                    </span>
                  </div>
                </div>
              ) : (
                <div className="flex flex-col sm:flex-row sm:items-center sm:gap-2 leading-tight">
                  <p className="text-xs sm:text-[13px] font-bold text-slate-900 whitespace-nowrap">
                    Belum ada file
                  </p>
                  <p className="text-[10px] sm:text-xs text-slate-500 truncate">
                    Pendapatan, Detail &amp; Data Transfer
                  </p>
                </div>
              )}
            </div>
          </div>

          <button
            type="button"
            onClick={() => setIsModalOpen(true)}
            className="min-h-[30px] sm:min-h-[34px] px-2.5 sm:px-3 py-1 bg-teal-600 hover:bg-teal-700 active:scale-[0.99] text-white text-[11px] sm:text-xs font-semibold rounded-lg transition-colors inline-flex items-center justify-center gap-1 sm:gap-1.5 whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-1"
          >
            <Plus className="w-3.5 h-3.5 shrink-0" strokeWidth={2.4} />
            <span>Upload / Kelola</span>
          </button>
        </div>
      )}

      {/* Popup Modal: Upload & Manage All 3 Sources */}
      {isModalOpen && !progress.isProcessing && (
        <div
          className="fixed inset-0 z-40 flex items-center justify-center p-3 sm:p-4 bg-slate-900/50 backdrop-blur-[2px]"
          role="dialog"
          aria-modal="true"
          aria-labelledby="upload-modal-title"
          onClick={() => setIsModalOpen(false)}
        >
          <div
            className="w-full max-w-xl max-h-[90vh] flex flex-col bg-white border border-slate-200 rounded-2xl shadow-xl overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            {/* Modal Header */}
            <div className="px-4 py-3.5 sm:px-5 sm:py-4 border-b border-slate-200 flex items-start justify-between gap-3">
              <div className="min-w-0">
                <h2
                  id="upload-modal-title"
                  className="text-sm sm:text-base font-bold tracking-tight text-slate-900"
                >
                  Upload & Kelola Sumber Data
                </h2>
                <p className="text-[11px] sm:text-xs text-slate-500 mt-0.5">
                  {totalFiles > 0 ? (
                    <>
                      <span className="tabular-nums font-semibold text-teal-700">
                        {totalFiles}
                      </span>{' '}
                      laporan aktif ({pendapatanFileCount} Pendapatan · {detailFileCount} Detail ·{' '}
                      {transferFileCount} Transfer)
                    </>
                  ) : (
                    'Pilih folder atau file untuk masing-masing sumber laporan.'
                  )}
                </p>
              </div>

              <button
                ref={closeModalButtonRef}
                type="button"
                onClick={() => setIsModalOpen(false)}
                aria-label="Tutup popup upload"
                className="w-8 h-8 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100 flex items-center justify-center shrink-0 transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600"
              >
                <X className="w-4 h-4" strokeWidth={2} />
              </button>
            </div>

            {/* Modal Body: 3 Data Sources */}
            <div className="p-3.5 sm:p-5 overflow-y-auto space-y-2.5 sm:space-y-3">
              {/* Source 1: Folder Pendapatan */}
              <div
                onDragOver={(e) => handleDragOver(e, 'pendapatan')}
                onDragLeave={handleDragLeave}
                onDrop={(e) => handleDrop(e, 'pendapatan')}
                className={`rounded-xl border transition-colors p-3 sm:p-4 flex flex-col gap-2.5 sm:gap-3 ${
                  draggingKind === 'pendapatan'
                    ? 'border-teal-600 bg-teal-50/70'
                    : pendapatanFileCount > 0
                      ? 'border-teal-300 bg-white hover:border-teal-500'
                      : 'border-dashed border-slate-300 bg-white hover:border-teal-500'
                }`}
              >
                <div className="flex items-center gap-2.5 sm:gap-3">
                  <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-teal-50 border border-teal-100 text-teal-700 flex items-center justify-center shrink-0">
                    <FileText className="w-4 h-4 sm:w-[18px] sm:h-[18px]" strokeWidth={1.85} />
                  </div>

                  <div className="min-w-0 flex-1 flex flex-wrap items-center justify-between gap-1.5">
                    <h3 className="text-sm sm:text-base font-bold tracking-tight text-slate-900">
                      1. Folder Pendapatan
                    </h3>
                    {pendapatanFileCount > 0 ? (
                      <span className="inline-flex items-center gap-1 text-[11px] sm:text-xs font-semibold text-teal-700 tabular-nums">
                        <CheckCircle2 className="w-3.5 h-3.5 text-teal-600" strokeWidth={2} />
                        {pendapatanFileCount} file
                      </span>
                    ) : (
                      <span className="text-[11px] sm:text-xs font-medium text-slate-400">
                        Belum diunggah
                      </span>
                    )}
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
                  <button
                    type="button"
                    onClick={() => pendapatanFolderRef.current?.click()}
                    className="flex-1 min-h-[38px] sm:min-h-[42px] px-3 py-1.5 sm:py-2 bg-teal-600 hover:bg-teal-700 active:scale-[0.99] text-white text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap inline-flex items-center justify-center gap-1.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-2"
                  >
                    <FolderOpen className="w-3.5 h-3.5 sm:w-4 sm:h-4" strokeWidth={2} />
                    {pendapatanFileCount > 0 ? 'Ganti Folder' : 'Pilih Folder'}
                  </button>
                  <button
                    type="button"
                    onClick={() => pendapatanFileRef.current?.click()}
                    className="min-h-[38px] sm:min-h-[42px] px-3 py-1.5 sm:py-2 bg-white hover:bg-slate-50 border border-slate-300 text-slate-700 text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap inline-flex items-center justify-center gap-1.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-2"
                  >
                    <Upload className="w-3.5 h-3.5 sm:w-4 sm:h-4 text-teal-700" strokeWidth={1.85} />
                    PDF / ZIP
                  </button>
                  {pendapatanFileCount > 0 && (
                    <button
                      type="button"
                      onClick={onClearPendapatan}
                      aria-label="Hapus semua file Folder Pendapatan"
                      className="min-h-[38px] sm:min-h-[42px] px-3 py-1.5 sm:py-2 bg-red-50 hover:bg-red-100 border border-red-200 text-red-700 text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap inline-flex items-center justify-center gap-1.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-red-500 focus-visible:ring-offset-2"
                    >
                      <Trash2 className="w-3.5 h-3.5 sm:w-4 sm:h-4 shrink-0" strokeWidth={1.85} />
                      Hapus
                    </button>
                  )}
                </div>
              </div>

              {/* Source 2: Folder Detail */}
              <div
                onDragOver={(e) => handleDragOver(e, 'detil_transaksi')}
                onDragLeave={handleDragLeave}
                onDrop={(e) => handleDrop(e, 'detil_transaksi')}
                className={`rounded-xl border transition-colors p-3 sm:p-4 flex flex-col gap-2.5 sm:gap-3 ${
                  draggingKind === 'detil_transaksi'
                    ? 'border-teal-600 bg-teal-50/70'
                    : detailFileCount > 0
                      ? 'border-teal-300 bg-white hover:border-teal-500'
                      : 'border-dashed border-slate-300 bg-white hover:border-teal-500'
                }`}
              >
                <div className="flex items-center gap-2.5 sm:gap-3">
                  <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-slate-100 border border-slate-200 text-slate-700 flex items-center justify-center shrink-0">
                    <FileSpreadsheet className="w-4 h-4 sm:w-[18px] sm:h-[18px]" strokeWidth={1.85} />
                  </div>

                  <div className="min-w-0 flex-1 flex flex-wrap items-center justify-between gap-1.5">
                    <h3 className="text-sm sm:text-base font-bold tracking-tight text-slate-900">
                      2. Folder Detail
                    </h3>
                    {detailFileCount > 0 ? (
                      <span className="inline-flex items-center gap-1 text-[11px] sm:text-xs font-semibold text-teal-700 tabular-nums">
                        <CheckCircle2 className="w-3.5 h-3.5 text-teal-600" strokeWidth={2} />
                        {detailFileCount} file
                      </span>
                    ) : (
                      <span className="text-[11px] sm:text-xs font-medium text-slate-400">
                        Opsional
                      </span>
                    )}
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
                  <button
                    type="button"
                    onClick={() => detailFolderRef.current?.click()}
                    className="flex-1 min-h-[38px] sm:min-h-[42px] px-3 py-1.5 sm:py-2 bg-slate-800 hover:bg-slate-900 active:scale-[0.99] text-white text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap inline-flex items-center justify-center gap-1.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-2"
                  >
                    <FolderOpen className="w-3.5 h-3.5 sm:w-4 sm:h-4" strokeWidth={2} />
                    {detailFileCount > 0 ? 'Ganti Folder' : 'Pilih Folder'}
                  </button>
                  <button
                    type="button"
                    onClick={() => detailFileRef.current?.click()}
                    className="min-h-[38px] sm:min-h-[42px] px-3 py-1.5 sm:py-2 bg-white hover:bg-slate-50 border border-slate-300 text-slate-700 text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap inline-flex items-center justify-center gap-1.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-2"
                  >
                    <Upload className="w-3.5 h-3.5 sm:w-4 sm:h-4 text-slate-600" strokeWidth={1.85} />
                    PDF / ZIP
                  </button>
                  {detailFileCount > 0 && (
                    <button
                      type="button"
                      onClick={onClearDetail}
                      aria-label="Hapus semua file Folder Detail"
                      className="min-h-[38px] sm:min-h-[42px] px-3 py-1.5 sm:py-2 bg-red-50 hover:bg-red-100 border border-red-200 text-red-700 text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap inline-flex items-center justify-center gap-1.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-red-500 focus-visible:ring-offset-2"
                    >
                      <Trash2 className="w-3.5 h-3.5 sm:w-4 sm:h-4 shrink-0" strokeWidth={1.85} />
                      Hapus
                    </button>
                  )}
                </div>
              </div>

              {/* Source 3: Data Transfer */}
              <div
                onDragOver={(e) => handleDragOver(e, 'data_transfer')}
                onDragLeave={handleDragLeave}
                onDrop={(e) => handleDrop(e, 'data_transfer')}
                className={`rounded-xl border transition-colors p-3 sm:p-4 flex flex-col gap-2.5 sm:gap-3 ${
                  draggingKind === 'data_transfer'
                    ? 'border-teal-600 bg-teal-50/70'
                    : transferFileCount > 0
                      ? 'border-teal-300 bg-white hover:border-teal-500'
                      : 'border-dashed border-slate-300 bg-white hover:border-teal-500'
                }`}
              >
                <div className="flex items-center gap-2.5 sm:gap-3">
                  <div className="w-8 h-8 sm:w-9 sm:h-9 rounded-lg bg-teal-50 border border-teal-100 text-teal-700 flex items-center justify-center shrink-0">
                    <ArrowRightLeft className="w-4 h-4 sm:w-[18px] sm:h-[18px]" strokeWidth={1.85} />
                  </div>

                  <div className="min-w-0 flex-1 flex flex-wrap items-center justify-between gap-1.5">
                    <h3 className="text-sm sm:text-base font-bold tracking-tight text-slate-900">
                      3. Data Transfer
                    </h3>
                    {transferFileCount > 0 ? (
                      <span className="inline-flex items-center gap-1 text-[11px] sm:text-xs font-semibold text-teal-700 tabular-nums">
                        <CheckCircle2 className="w-3.5 h-3.5 text-teal-600" strokeWidth={2} />
                        {transferFileCount} file
                      </span>
                    ) : (
                      <span className="text-[11px] sm:text-xs font-medium text-slate-400">
                        Opsional
                      </span>
                    )}
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
                  <button
                    type="button"
                    onClick={() => transferFileRef.current?.click()}
                    className="flex-1 min-h-[38px] sm:min-h-[42px] px-3 py-1.5 sm:py-2 bg-teal-700 hover:bg-teal-800 active:scale-[0.99] text-white text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap inline-flex items-center justify-center gap-1.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-2"
                  >
                    <Upload className="w-3.5 h-3.5 sm:w-4 sm:h-4" strokeWidth={2} />
                    {transferFileCount > 0 ? 'Ganti File' : 'Pilih Excel / CSV'}
                  </button>
                  <button
                    type="button"
                    onClick={() => transferFolderRef.current?.click()}
                    className="min-h-[38px] sm:min-h-[42px] px-3 py-1.5 sm:py-2 bg-white hover:bg-slate-50 border border-slate-300 text-slate-700 text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap inline-flex items-center justify-center gap-1.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-2"
                  >
                    <FolderOpen className="w-3.5 h-3.5 sm:w-4 sm:h-4 text-teal-700" strokeWidth={1.85} />
                    Folder
                  </button>
                  {transferFileCount > 0 && (
                    <button
                      type="button"
                      onClick={onClearTransfer}
                      aria-label="Hapus semua file Data Transfer"
                      className="min-h-[38px] sm:min-h-[42px] px-3 py-1.5 sm:py-2 bg-red-50 hover:bg-red-100 border border-red-200 text-red-700 text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap inline-flex items-center justify-center gap-1.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-red-500 focus-visible:ring-offset-2"
                    >
                      <Trash2 className="w-3.5 h-3.5 sm:w-4 sm:h-4 shrink-0" strokeWidth={1.85} />
                      Hapus
                    </button>
                  )}
                </div>
              </div>
            </div>

            {/* Modal Footer */}
            <div className="px-4 py-3 sm:px-5 sm:py-3.5 border-t border-slate-200 bg-slate-50/70 flex items-center justify-end">
              <button
                type="button"
                onClick={() => setIsModalOpen(false)}
                className="min-h-[38px] sm:min-h-[40px] px-4 py-1.5 text-xs sm:text-sm font-semibold text-slate-700 bg-white hover:bg-slate-100 border border-slate-300 rounded-lg transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600 focus-visible:ring-offset-2"
              >
                Tutup
              </button>
            </div>
          </div>
        </div>
      )}

      {ignoredIrrelevantFiles.length > 0 && (
        <div className="bg-slate-100 border border-slate-200 rounded-xl px-4 py-3 text-xs text-slate-700 space-y-2">
          <div className="flex items-start justify-between gap-3">
            <div className="flex items-start gap-2.5">
              <Info className="w-4 h-4 text-slate-500 shrink-0 mt-0.5" strokeWidth={1.8} />
              <p className="font-medium">
                {ignoredIrrelevantFiles.length} file diabaikan karena tidak sesuai jenis slot unggahan (seperti file penarikan, transaksi lain, atau laporan berbeda).
              </p>
            </div>

            <button
              type="button"
              onClick={() => setShowIgnored((prev) => !prev)}
              className="min-h-[36px] px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-200/70 rounded-md inline-flex items-center gap-1 whitespace-nowrap shrink-0"
            >
              {showIgnored ? 'Tutup' : 'Lihat File'}
              {showIgnored ? (
                <ChevronUp className="w-3.5 h-3.5" />
              ) : (
                <ChevronDown className="w-3.5 h-3.5" />
              )}
            </button>
          </div>

          {showIgnored && (
            <ul className="border-t border-slate-200 pt-2 space-y-1 max-h-36 overflow-y-auto text-slate-600">
              {ignoredIrrelevantFiles.map((name, idx) => (
                <li key={`${name}-${idx}`} className="truncate">
                  {name}
                </li>
              ))}
            </ul>
          )}
        </div>
      )}

      {(ignoredNonPdfCount > 0 || errors.length > 0) && (
        <div className="bg-amber-50 border border-amber-200 rounded-xl px-4 py-3 text-xs text-amber-900 space-y-2">
          <div className="flex items-start justify-between gap-3">
            <div className="flex items-start gap-2.5">
              <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" strokeWidth={1.8} />
              <div className="space-y-0.5">
                {ignoredNonPdfCount > 0 && (
                  <p>
                    {ignoredNonPdfCount} file dengan format tidak didukung diabaikan.
                  </p>
                )}
                {errors.length > 0 && (
                  <p className="font-medium">
                    {errors.length} file gagal diekstrak (struktur tabel/kolom tidak sesuai atau file hasil scan gambar).
                  </p>
                )}
              </div>
            </div>

            {errors.length > 0 && (
              <button
                type="button"
                onClick={() => setShowErrors((prev) => !prev)}
                className="min-h-[36px] px-2.5 py-1 text-xs font-medium text-amber-800 hover:bg-amber-100 rounded-md inline-flex items-center gap-1 whitespace-nowrap shrink-0"
              >
                {showErrors ? 'Tutup Detail' : 'Lihat Detail'}
                {showErrors ? (
                  <ChevronUp className="w-3.5 h-3.5" />
                ) : (
                  <ChevronDown className="w-3.5 h-3.5" />
                )}
              </button>
            )}
          </div>

          {showErrors && errors.length > 0 && (
            <ul className="border-t border-amber-200 pt-2 space-y-1 max-h-40 overflow-y-auto text-amber-800">
              {errors.map((err, idx) => (
                <li key={`${err.fileName}-${idx}`} className="flex flex-col sm:flex-row sm:gap-2">
                  <span className="font-medium shrink-0">{err.fileName}:</span>
                  <span>{err.reason}</span>
                </li>
              ))}
            </ul>
          )}
        </div>
      )}
    </section>
  );
};


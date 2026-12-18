import React, { useEffect, useState } from 'react';
import {
  ArrowRightLeft,
  ChevronDown,
  ChevronUp,
  FileSpreadsheet,
  FileText,
  Trash2,
} from 'lucide-react';
import type { UploadedFileRecord } from '../types/report';

interface UploadedFileListProps {
  files: UploadedFileRecord[];
  onDeleteFile: (fileId: string) => void;
  collapseTrigger?: number;
}

export const UploadedFileList: React.FC<UploadedFileListProps> = ({
  files,
  onDeleteFile,
  collapseTrigger = 0,
}) => {
  const [isExpanded, setIsExpanded] = useState(false);

  useEffect(() => {
    setIsExpanded(false);
  }, [collapseTrigger]);

  if (files.length === 0) return null;

  const pendapatanCount = files.filter((f) => f.kind === 'pendapatan').length;
  const detailCount = files.filter((f) => f.kind === 'detil_transaksi').length;
  const transferCount = files.filter((f) => f.kind === 'data_transfer').length;

  return (
    <section
      aria-label="Daftar File Masuk"
      className="bg-white border border-slate-200 rounded-xl overflow-hidden"
    >
      <button
        type="button"
        onClick={() => setIsExpanded((prev) => !prev)}
        aria-expanded={isExpanded}
        className={`w-full px-2.5 sm:px-3.5 py-2 bg-slate-50/70 hover:bg-slate-100/70 flex items-center justify-between gap-2 text-left text-xs sm:text-[13px] font-semibold text-slate-900 hover:text-teal-700 transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-teal-600 ${
          isExpanded ? 'border-b border-slate-200' : ''
        }`}
      >
        <span className="truncate">
          Daftar File Terbaca ({pendapatanCount} Pendapatan · {detailCount} Detail · {transferCount} Transfer)
        </span>
        <span className="inline-flex items-center gap-1 text-[11px] font-medium text-slate-500 shrink-0">
          <span className="hidden sm:inline">{isExpanded ? 'Tutup' : 'Lihat'}</span>
          {isExpanded ? (
            <ChevronUp className="w-3.5 h-3.5 text-slate-500 shrink-0" />
          ) : (
            <ChevronDown className="w-3.5 h-3.5 text-slate-500 shrink-0" />
          )}
        </span>
      </button>

      {isExpanded && (
        <ul className="max-h-56 sm:max-h-64 overflow-y-auto divide-y divide-slate-100">
          {files.map((file) => {
            const isPendapatan = file.kind === 'pendapatan';
            const isTransfer = file.kind === 'data_transfer';

            return (
              <li
                key={file.fileId}
                className="px-3 sm:px-5 py-2 sm:py-3 flex items-center justify-between gap-2 sm:gap-3 hover:bg-slate-50/70 transition-colors"
              >
                <div className="flex items-start gap-2 sm:gap-3 min-w-0">
                  {isPendapatan ? (
                    <FileText
                      className="w-4 h-4 text-teal-600 shrink-0 mt-0.5"
                      strokeWidth={1.75}
                    />
                  ) : isTransfer ? (
                    <ArrowRightLeft
                      className="w-4 h-4 text-teal-700 shrink-0 mt-0.5"
                      strokeWidth={1.75}
                    />
                  ) : (
                    <FileSpreadsheet
                      className="w-4 h-4 text-slate-500 shrink-0 mt-0.5"
                      strokeWidth={1.75}
                    />
                  )}
                  <div className="min-w-0">
                    <p className="text-xs sm:text-sm font-medium text-slate-900 truncate">
                      {file.fileName}
                    </p>
                    <div className="mt-0.5 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-[11px] sm:text-xs text-slate-500">
                      <span
                        className={`font-semibold whitespace-nowrap ${
                          isPendapatan
                            ? 'text-teal-700'
                            : isTransfer
                              ? 'text-teal-800'
                              : 'text-slate-700'
                        }`}
                      >
                        {isPendapatan
                          ? 'Review Pendapatan'
                          : isTransfer
                            ? 'Data Transfer'
                            : 'Detil Transaksi'}
                      </span>
                      <span className="tabular-nums font-semibold text-slate-800 whitespace-nowrap">
                        Center {file.noCenter}
                      </span>
                      {file.namaStaf && file.namaStaf !== '-' && (
                        <span className="whitespace-nowrap">{file.namaStaf}</span>
                      )}
                      {file.hariTanggal && file.hariTanggal !== '-' && (
                        <span className="whitespace-nowrap">{file.hariTanggal}</span>
                      )}
                      <span className="tabular-nums font-medium text-slate-700 whitespace-nowrap">
                        {file.totalRowsEvaluated} baris
                      </span>
                    </div>
                  </div>
                </div>

                <button
                  type="button"
                  onClick={() => onDeleteFile(file.fileId)}
                  aria-label={`Hapus file ${file.fileName}`}
                  className="min-h-[32px] sm:min-h-[36px] px-2 sm:px-3 py-1 sm:py-1.5 text-[11px] sm:text-xs font-medium text-red-700 hover:bg-red-50 border border-transparent hover:border-red-200 rounded-lg transition-colors inline-flex items-center gap-1 sm:gap-1.5 whitespace-nowrap shrink-0"
                >
                  <Trash2 className="w-3.5 h-3.5" strokeWidth={1.85} />
                  Hapus
                </button>
              </li>
            );
          })}
        </ul>
      )}
    </section>
  );
};

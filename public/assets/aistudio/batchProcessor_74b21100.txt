import JSZip from 'jszip';
import type {
  BatchProgress,
  DataTransferRow,
  DetilTransaksiRow,
  FileParseError,
  PendapatanMemberRow,
  PendapatanSavingsRow,
  ReportKind,
  UploadedFileRecord,
} from '../types/report';
import { IrrelevantPdfError, parseKomidaPdf } from './pdfParser';
import { parsePendapatanSpreadsheet } from './pendapatanSpreadsheetParser';
import { parseDataTransferPdf, parseDataTransferSpreadsheet } from './transferParser';

const BATCH_SIZE = 6;

function isClearlyIrrelevantFilename(fileName: string, expectedKind?: ReportKind): boolean {
  const lower = fileName.toLowerCase();

  if (expectedKind === 'pendapatan') {
    if (/pendapatan/.test(lower)) return false;
    return (
      /^(?:detil|detail|penarikan|transaksi(?:_ttd)?|ttd|simpanan|mutasi|pencairan|tagihan|angsuran|pelunasan|lpp)[_\-\s.]/i.test(
        lower
      ) || /(?:detil_transaksi|detail_transaksi|penarikan|transaksi_ttd)/i.test(lower)
    );
  }

  if (expectedKind === 'detil_transaksi') {
    if (/detil|detail/.test(lower)) return false;
    return (
      /^(?:pendapatan|penarikan|transaksi(?:_ttd)?|ttd|simpanan|mutasi|pencairan|tagihan|angsuran|pelunasan|lpp)[_\-\s.]/i.test(
        lower
      ) || /(?:pendapatan|penarikan|transaksi_ttd)/i.test(lower)
    );
  }

  if (expectedKind === 'data_transfer') {
    if (/transfer|data[_\-\s]*tf/i.test(lower)) return false;
    return /^(?:pendapatan|detil|detail|penarikan|transaksi_ttd)[_\-\s.]/i.test(lower);
  }

  if (/pendapatan|detil|detail/.test(lower)) {
    return false;
  }
  return (
    /^(?:penarikan|transaksi(?:_ttd)?|ttd|simpanan|mutasi|pencairan|tagihan|angsuran|pelunasan|lpp)[_\-\s.]/i.test(
      lower
    ) || /(?:penarikan|transaksi_ttd)/i.test(lower)
  );
}

interface UploadSourceItem {
  fileId: string;
  name: string;
  ext: 'pdf' | 'spreadsheet';
  getBuffer: () => Promise<ArrayBuffer>;
}

export interface BatchProcessResult {
  uploadedFiles: UploadedFileRecord[];
  pendapatanMembers: PendapatanMemberRow[];
  pendapatanSavings: PendapatanSavingsRow[];
  detilRows: DetilTransaksiRow[];
  transferRows: DataTransferRow[];
  totalFilesProcessed: number;
  successCount: number;
  errors: FileParseError[];
  ignoredIrrelevantFiles: string[];
  ignoredNonPdfCount: number;
}

function isSpreadsheetFile(name: string): boolean {
  return /\.(?:xlsx|xls|csv)$/i.test(name);
}

async function collectSources(
  files: File[],
  expectedKind?: ReportKind
): Promise<{
  sources: UploadSourceItem[];
  errors: FileParseError[];
  ignoredNonPdfCount: number;
}> {
  const sources: UploadSourceItem[] = [];
  const errors: FileParseError[] = [];
  let ignoredNonPdfCount = 0;
  const sessionStamp = Date.now();
  let seq = 0;
  const allowSpreadsheets = expectedKind === 'data_transfer' || expectedKind === 'pendapatan';

  // Sort files naturally so folder/multi-file uploads process deterministically
  const sortedFiles = [...files].sort((a, b) =>
    (a.webkitRelativePath || a.name).localeCompare(b.webkitRelativePath || b.name, 'id', {
      numeric: true,
    })
  );

  for (const file of sortedFiles) {
    const relPath = file.webkitRelativePath || file.name;
    const lowerName = file.name.toLowerCase();

    // Silently skip OS metadata files inside folders
    if (
      file.name.startsWith('.') ||
      relPath.includes('__MACOSX/') ||
      file.name === 'Thumbs.db'
    ) {
      continue;
    }

    if (lowerName.endsWith('.zip')) {
      try {
        const zipBuffer = await file.arrayBuffer();
        const zip = await JSZip.loadAsync(zipBuffer);

        const entries = Object.values(zip.files).filter((entry) => {
          if (entry.dir) return false;
          const entryName = entry.name;
          if (entryName.startsWith('__MACOSX/') || entryName.includes('/._')) return false;
          const lowerEntry = entryName.toLowerCase();
          if (lowerEntry.endsWith('.pdf')) return true;
          return allowSpreadsheets && isSpreadsheetFile(lowerEntry);
        });

        entries.sort((a, b) => a.name.localeCompare(b.name, 'id', { numeric: true }));

        for (const entry of entries) {
          const baseName = entry.name.split('/').pop() || entry.name;
          seq += 1;
          sources.push({
            fileId: `${sessionStamp}-${seq}-${baseName}`,
            name: baseName,
            ext: isSpreadsheetFile(baseName) ? 'spreadsheet' : 'pdf',
            getBuffer: () => entry.async('arraybuffer'),
          });
        }
      } catch (err) {
        errors.push({
          fileName: file.name,
          reason:
            err instanceof Error
              ? `Gagal membuka arsip ZIP: ${err.message}`
              : 'Gagal membuka arsip ZIP.',
        });
      }
    } else if (lowerName.endsWith('.pdf')) {
      seq += 1;
      sources.push({
        fileId: `${sessionStamp}-${seq}-${file.name}`,
        name: file.name,
        ext: 'pdf',
        getBuffer: () => file.arrayBuffer(),
      });
    } else if (allowSpreadsheets && isSpreadsheetFile(lowerName)) {
      seq += 1;
      sources.push({
        fileId: `${sessionStamp}-${seq}-${file.name}`,
        name: file.name,
        ext: 'spreadsheet',
        getBuffer: () => file.arrayBuffer(),
      });
    } else {
      ignoredNonPdfCount += 1;
    }
  }

  return { sources, errors, ignoredNonPdfCount };
}

export async function processUploadedFiles(
  files: File[],
  onProgress: (progress: BatchProgress) => void,
  signal?: AbortSignal,
  expectedKind?: ReportKind
): Promise<BatchProcessResult> {
  const { sources: allSources, errors, ignoredNonPdfCount } = await collectSources(
    files,
    expectedKind
  );

  const ignoredIrrelevantFiles: string[] = [];
  const sources: UploadSourceItem[] = [];
  for (const src of allSources) {
    if (isClearlyIrrelevantFilename(src.name, expectedKind)) {
      ignoredIrrelevantFiles.push(src.name);
    } else {
      sources.push(src);
    }
  }

  const total = sources.length;
  const totalBatches = Math.max(1, Math.ceil(total / BATCH_SIZE));
  const uploadedFiles: UploadedFileRecord[] = [];
  const pendapatanMembers: PendapatanMemberRow[] = [];
  const pendapatanSavings: PendapatanSavingsRow[] = [];
  const detilRows: DetilTransaksiRow[] = [];
  const transferRows: DataTransferRow[] = [];
  let successCount = 0;
  let processed = 0;

  onProgress({
    processed: 0,
    total,
    currentBatch: 1,
    totalBatches,
    currentFileName: sources[0]?.name || '',
    isProcessing: true,
  });

  for (let i = 0; i < total; i += BATCH_SIZE) {
    if (signal?.aborted) {
      break;
    }

    const batchIndex = Math.floor(i / BATCH_SIZE) + 1;
    const wave = sources.slice(i, i + BATCH_SIZE);

    const waveResults = await Promise.all(
      wave.map(async (source) => {
        try {
          const buffer = await source.getBuffer();
          if (expectedKind === 'data_transfer') {
            const parsed =
              source.ext === 'spreadsheet'
                ? parseDataTransferSpreadsheet(buffer, source.name, source.fileId)
                : await parseDataTransferPdf(buffer, source.name, source.fileId);
            return { ok: true as const, parsed, fileName: source.name };
          }
          if (expectedKind === 'pendapatan' && source.ext === 'spreadsheet') {
            const parsed = parsePendapatanSpreadsheet(buffer, source.name, source.fileId);
            return { ok: true as const, parsed, fileName: source.name };
          }
          const parsed = await parseKomidaPdf(buffer, source.name, source.fileId, expectedKind);
          return { ok: true as const, parsed, fileName: source.name };
        } catch (err) {
          if (err instanceof IrrelevantPdfError) {
            return {
              ok: false as const,
              irrelevant: true as const,
              fileName: source.name,
              reason: err.message,
            };
          }
          return {
            ok: false as const,
            irrelevant: false as const,
            fileName: source.name,
            reason:
              err instanceof Error
                ? err.message
                : 'Gagal membaca isi file laporan.',
          };
        }
      })
    );

    for (const res of waveResults) {
      processed += 1;
      if (res.ok) {
        successCount += 1;
        const parsed = res.parsed;

        if (parsed.kind === 'pendapatan') {
          uploadedFiles.push({
            fileId: parsed.fileId,
            fileName: parsed.fileName,
            kind: 'pendapatan',
            noCenter: parsed.noCenter,
            namaCenter: parsed.namaCenter,
            hariTanggal: parsed.hariTanggal,
            namaStaf: parsed.namaStaf,
            totalRowsEvaluated: parsed.members.length,
          });
          pendapatanMembers.push(...parsed.members);
          pendapatanSavings.push(...parsed.savingsRows);
        } else if (parsed.kind === 'detil_transaksi') {
          uploadedFiles.push({
            fileId: parsed.fileId,
            fileName: parsed.fileName,
            kind: 'detil_transaksi',
            noCenter: parsed.noCenter,
            namaCenter: parsed.namaCenter,
            hariTanggal: parsed.hariTanggal,
            namaStaf: parsed.namaStaf,
            totalRowsEvaluated: parsed.rows.length,
          });
          detilRows.push(...parsed.rows);
        } else {
          uploadedFiles.push({
            fileId: parsed.fileId,
            fileName: parsed.fileName,
            kind: 'data_transfer',
            noCenter: parsed.noCenter,
            namaCenter: parsed.namaCenter,
            hariTanggal: parsed.hariTanggal,
            namaStaf: parsed.namaStaf,
            totalRowsEvaluated: parsed.rows.length,
          });
          transferRows.push(...parsed.rows);
        }
      } else if (res.irrelevant) {
        ignoredIrrelevantFiles.push(res.fileName);
      } else {
        errors.push({
          fileName: res.fileName,
          reason: res.reason,
        });
      }
    }

    onProgress({
      processed,
      total,
      currentBatch: batchIndex,
      totalBatches,
      currentFileName: wave[wave.length - 1]?.name || '',
      isProcessing: processed < total,
    });

    await new Promise((resolve) => setTimeout(resolve, 16));
  }

  onProgress({
    processed,
    total,
    currentBatch: totalBatches,
    totalBatches,
    currentFileName: '',
    isProcessing: false,
  });

  return {
    uploadedFiles,
    pendapatanMembers,
    pendapatanSavings,
    detilRows,
    transferRows,
    totalFilesProcessed: processed,
    successCount,
    errors,
    ignoredIrrelevantFiles,
    ignoredNonPdfCount,
  };
}

import * as XLSX from 'xlsx';
import type { GenericSheetRow } from '../types/branch';

export interface AdmKekuranganExcelExportItem {
  rawRow: GenericSheetRow;
  namaStaf: string;
  namaAnggota: string;
  center: string;
  rawTgl: unknown;
  keterangan: string;
  poin: string;
  manualNote: string;
  excelManualNote?: string;
  done: boolean;
  isDraft: boolean;
  verifiedByAdmin: boolean;
  returnedByAdmin: boolean;
  excelStatusText?: string;
  completedAt: unknown;
  excelCompletedAt?: unknown;
  adminNote: string;
  excelAdminNote?: string;
}

const DEFAULT_HEADERS_A_TO_G = [
  'NO',
  'NAMA STAF',
  'NAMA ANGGOTA',
  'CENTER',
  'TANGGAL',
  'KETERANGAN',
  'POIN',
];

function isPlaceholderHeader(text: string): boolean {
  return /^(?:COL|KOLOM)[_\s]*\d+$/i.test(text.trim());
}

function formatDateDDMMYYYY(rawValue: unknown): string {
  if (rawValue === null || rawValue === undefined || rawValue === '') return '';

  if (typeof rawValue === 'number' && Number.isFinite(rawValue)) {
    if (rawValue > 20000 && rawValue < 90000) {
      const dt = new Date(Math.round((rawValue - 25569) * 86400 * 1000));
      if (!Number.isNaN(dt.getTime())) {
        const dd = String(dt.getUTCDate()).padStart(2, '0');
        const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
        const yyyy = dt.getUTCFullYear();
        return `${dd}/${mm}/${yyyy}`;
      }
    }
    return '';
  }

  const s = String(rawValue).trim();
  if (!s) return '';

  if (/^\d{5}(?:\.\d+)?$/.test(s)) {
    const num = Number(s);
    if (num > 20000 && num < 90000) {
      const dt = new Date(Math.round((num - 25569) * 86400 * 1000));
      if (!Number.isNaN(dt.getTime())) {
        const dd = String(dt.getUTCDate()).padStart(2, '0');
        const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
        const yyyy = dt.getUTCFullYear();
        return `${dd}/${mm}/${yyyy}`;
      }
    }
  }

  const dmyMatch = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (dmyMatch) {
    const dd = dmyMatch[1].padStart(2, '0');
    const mm = dmyMatch[2].padStart(2, '0');
    const yyyy = dmyMatch[3];
    return `${dd}/${mm}/${yyyy}`;
  }

  const ymdMatch = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (ymdMatch) {
    const yyyy = ymdMatch[1];
    const mm = ymdMatch[2].padStart(2, '0');
    const dd = ymdMatch[3].padStart(2, '0');
    return `${dd}/${mm}/${yyyy}`;
  }

  const dt = new Date(s);
  if (!Number.isNaN(dt.getTime())) {
    const dd = String(dt.getDate()).padStart(2, '0');
    const mm = String(dt.getMonth() + 1).padStart(2, '0');
    const yyyy = dt.getFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }

  return '';
}

function getSourceColCell(
  rawRow: GenericSheetRow,
  colIndex: number
): string | number | undefined {
  if (Array.isArray(rawRow._cols) && colIndex < rawRow._cols.length) {
    const val = rawRow._cols[colIndex];
    if (val !== undefined && val !== null && String(val).trim() !== '') {
      return val;
    }
  }
  return undefined;
}

export function exportDetailKekuranganAdmExcel(
  items: AdmKekuranganExcelExportItem[]
): void {
  if (!items || items.length === 0) return;

  const firstHeaders =
    items.find(
      (it) =>
        Array.isArray(it.rawRow._colHeaders) && it.rawRow._colHeaders.length > 0
    )?.rawRow._colHeaders || [];

  const headerRow: string[] = [];
  for (let i = 0; i < 7; i++) {
    const rawHeader = String(firstHeaders[i] ?? '').trim();
    const isLegacyManualHeader =
      i === 6 && rawHeader.toUpperCase() === 'KETERANGAN MANUAL';
    headerRow.push(
      rawHeader && !isPlaceholderHeader(rawHeader) && !isLegacyManualHeader
        ? rawHeader
        : DEFAULT_HEADERS_A_TO_G[i]
    );
  }
  headerRow.push('KETERANGAN MANUAL'); // H (7)
  headerRow.push('STATUS'); // I (8)
  headerRow.push('TANGGAL PENYELESAIAN'); // J (9)
  headerRow.push('CATATAN ADMIN'); // K (10)
  headerRow.push('VERIFIKASI ADMIN'); // L (11)

  const aoa: (string | number)[][] = [headerRow];

  items.forEach((item, idx) => {
    const colA = getSourceColCell(item.rawRow, 0) ?? idx + 1;
    const colB = getSourceColCell(item.rawRow, 1) ?? item.namaStaf;
    const colC = getSourceColCell(item.rawRow, 2) ?? item.namaAnggota;
    const colD = getSourceColCell(item.rawRow, 3) ?? item.center;
    const colE =
      getSourceColCell(item.rawRow, 4) ??
      (typeof item.rawTgl === 'number' || typeof item.rawTgl === 'string'
        ? item.rawTgl
        : '');
    const colF = getSourceColCell(item.rawRow, 5) ?? item.keterangan;
    const colG = item.poin !== '' ? item.poin : '';

    const sourceManualNote = String(item.excelManualNote ?? '').trim();
    const resolvedManualNote = item.manualNote.trim() || sourceManualNote || '';

    const sourceStatusText = String(item.excelStatusText ?? '').trim();
    const isCompletedStatus = item.verifiedByAdmin || item.done || item.isDraft;
    const resolvedStatus = isCompletedStatus
      ? 'Sudah'
      : item.returnedByAdmin
      ? 'Belum'
      : sourceStatusText || 'Belum';

    const resolvedCompletedAt =
      resolvedStatus.toLowerCase() === 'sudah'
        ? formatDateDDMMYYYY(item.completedAt || item.excelCompletedAt)
        : '';

    const sourceAdminNote = String(item.excelAdminNote ?? '').trim();
    const resolvedAdminNote = item.verifiedByAdmin
      ? ''
      : item.adminNote.trim() || sourceAdminNote || '';

    const resolvedVerification = item.verifiedByAdmin
      ? 'OK'
      : item.returnedByAdmin && !item.done
      ? 'Revisi'
      : '';

    aoa.push([
      colA,
      colB,
      colC,
      colD,
      colE,
      colF,
      colG,
      resolvedManualNote,
      resolvedStatus,
      resolvedCompletedAt,
      resolvedAdminNote,
      resolvedVerification,
    ]);
  });

  const ws = XLSX.utils.aoa_to_sheet(aoa);

  // Format Excel serial date numbers in Column E (TANGGAL, index 4) cleanly as dd/mm/yyyy
  for (let r = 1; r < aoa.length; r++) {
    const cellRef = XLSX.utils.encode_cell({ r, c: 4 });
    const cell = ws[cellRef];
    if (
      cell &&
      cell.t === 'n' &&
      typeof cell.v === 'number' &&
      cell.v > 20000 &&
      cell.v < 90000
    ) {
      cell.z = 'dd/mm/yyyy';
    }
  }

  ws['!cols'] = [
    { wch: 6 }, // A: NO
    { wch: 20 }, // B: NAMA STAF
    { wch: 24 }, // C: NAMA ANGGOTA
    { wch: 10 }, // D: CENTER
    { wch: 14 }, // E: TANGGAL
    { wch: 26 }, // F: KETERANGAN
    { wch: 10 }, // G: POIN
    { wch: 28 }, // H: KETERANGAN MANUAL
    { wch: 12 }, // I: STATUS
    { wch: 22 }, // J: TANGGAL PENYELESAIAN
    { wch: 28 }, // K: CATATAN ADMIN
    { wch: 18 }, // L: VERIFIKASI ADMIN
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'ADM');

  const now = new Date();
  const yyyy = now.getFullYear();
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const dd = String(now.getDate()).padStart(2, '0');
  const fileName = `DETAIL_KEKURANGAN_ADM_${yyyy}-${mm}-${dd}.xlsx`;

  XLSX.writeFile(wb, fileName);
}

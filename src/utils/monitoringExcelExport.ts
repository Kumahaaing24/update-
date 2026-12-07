import * as XLSX from 'xlsx';
import type { GenericSheetRow } from '../types/branch';

export interface MonitoringExcelExportItem {
  rawRow: GenericSheetRow;
  isCompleted: boolean;
  manualNote: string;
  excelKeteranganNote: string;
  completedAt: unknown;
  adminNote: string;
}

const DEFAULT_HEADERS_A_TO_O: { header: string; aliases: string[] }[] = [
  { header: 'NO', aliases: ['NO', 'No', 'No.'] },
  { header: 'No. Reg.', aliases: ['No. Reg.', 'No Reg', 'NO REG', 'NO. REG.'] },
  { header: 'ID Anggota', aliases: ['ID Anggota', 'ID ANGGOTA', 'Client ID'] },
  { header: 'No. Pinjaman', aliases: ['No. Pinjaman', 'NO PINJAMAN', 'Loan No'] },
  { header: 'Nama Anggota', aliases: ['Nama Anggota', 'NAMA ANGGOTA', 'Client Name'] },
  { header: 'Ctr.', aliases: ['Ctr.', 'Ctr', 'CTR', 'CENTER', 'Center'] },
  { header: 'Kel.', aliases: ['Kel.', 'Kel', 'KEL', 'Group'] },
  { header: 'Tgl. Pencairan', aliases: ['Tgl. Pencairan', 'TGL PENCAIRAN', 'Tanggal Cair'] },
  { header: 'Tujuan Pinjaman', aliases: ['Tujuan Pinjaman', 'Jenis Pinjaman', 'Product Name', 'Produk'] },
  { header: 'Pokok', aliases: ['Pokok', 'POKOK', 'Loan Amount'] },
  { header: 'Margin', aliases: ['Margin', 'MARGIN'] },
  { header: 'Jgk. Waktu', aliases: ['Jgk. Waktu', 'Jangka Waktu', 'Tenor'] },
  { header: 'Pinj. Ke', aliases: ['Pinj. Ke', 'PINJ KE', 'Cycle'] },
  { header: 'Nama Staf', aliases: ['Nama Staf', 'NAMA STAF', 'Officer Name'] },
  { header: 'HARI MINGGON', aliases: ['HARI MINGGON', 'Hari Minggon', 'Hari'] },
];

function isPlaceholderHeader(text: string): boolean {
  return /^(?:COL|KOLOM)[_\s]*\d+$/i.test(text.trim());
}

function getOriginalCellAtoO(
  rawRow: GenericSheetRow,
  colIndex: number
): string | number {
  if (Array.isArray(rawRow._cols) && colIndex < rawRow._cols.length) {
    const val = rawRow._cols[colIndex];
    if (val !== undefined && val !== null) {
      return val;
    }
  }
  const colKeyVal = rawRow[`COL_${colIndex}`];
  if (colKeyVal !== undefined && colKeyVal !== null && String(colKeyVal) !== '') {
    return typeof colKeyVal === 'number' ? colKeyVal : String(colKeyVal);
  }
  const def = DEFAULT_HEADERS_A_TO_O[colIndex];
  if (def) {
    for (const alias of def.aliases) {
      const v = rawRow[alias];
      if (v !== undefined && v !== null && String(v) !== '') {
        return typeof v === 'number' ? v : String(v);
      }
    }
  }
  return '';
}

function formatCompletedAtDDMMYYYY(rawValue: unknown): string {
  if (rawValue === null || rawValue === undefined || rawValue === '') return '';

  // Handle Excel serial date number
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

  // Numeric string that represents an Excel serial date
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

  // Already DD/MM/YYYY or DD-MM-YYYY
  const dmyMatch = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (dmyMatch) {
    const dd = dmyMatch[1].padStart(2, '0');
    const mm = dmyMatch[2].padStart(2, '0');
    const yyyy = dmyMatch[3];
    return `${dd}/${mm}/${yyyy}`;
  }

  // YYYY-MM-DD
  const ymdMatch = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (ymdMatch) {
    const yyyy = ymdMatch[1];
    const mm = ymdMatch[2].padStart(2, '0');
    const dd = ymdMatch[3].padStart(2, '0');
    return `${dd}/${mm}/${yyyy}`;
  }

  // ISO or Date-parseable string
  const dt = new Date(s);
  if (!Number.isNaN(dt.getTime())) {
    const dd = String(dt.getDate()).padStart(2, '0');
    const mm = String(dt.getMonth() + 1).padStart(2, '0');
    const yyyy = dt.getFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }

  return '';
}

function sanitizeAdminRevisionNote(note: string): string {
  return String(note || '')
    .replace(/^dikembalikan\s+admin\s*[:\-–—]?\s*/i, '')
    .trim();
}

export function exportDetailMonitoringExcel(
  items: MonitoringExcelExportItem[]
): void {
  if (!items || items.length === 0) return;

  // Build Header Row (A - W: 23 columns, indices 0..22)
  const firstHeaders =
    items.find((it) => Array.isArray(it.rawRow._colHeaders) && it.rawRow._colHeaders.length > 0)
      ?.rawRow._colHeaders || [];

  const headerRow: string[] = [];
  for (let i = 0; i < 15; i++) {
    const rawHeader = String(firstHeaders[i] ?? '').trim();
    headerRow.push(
      rawHeader && !isPlaceholderHeader(rawHeader)
        ? rawHeader
        : DEFAULT_HEADERS_A_TO_O[i].header
    );
  }
  headerRow.push(''); // P (15)
  headerRow.push('SUDAH MONITORING'); // Q (16)
  headerRow.push('KETERANGAN'); // R (17)
  headerRow.push(''); // S (18)
  headerRow.push(''); // T (19)
  headerRow.push('POIN'); // U (20)
  headerRow.push('TANGGAL PENYELESAIAN'); // V (21)
  headerRow.push('CATATAN ADMIN'); // W (22)

  // Build Data Rows preserving original row order
  const aoa: (string | number)[][] = [headerRow];

  for (const item of items) {
    const rowCells: (string | number)[] = [];

    // A (0) - O (14): Copy verbatim from original DETAIL MONITORING sheet
    for (let i = 0; i < 15; i++) {
      rowCells.push(getOriginalCellAtoO(item.rawRow, i));
    }

    // P (15): Blank separator column
    rowCells.push('');

    // Q (16): SUDAH MONITORING ("OKE" if completed, "" if pending / returned)
    rowCells.push(item.isCompleted ? 'OKE' : '');

    // R (17): KETERANGAN (manual staff note -> fallback original Col R from Excel -> "")
    const rawColRCell =
      Array.isArray(item.rawRow._cols) &&
      item.rawRow._cols[17] !== undefined &&
      item.rawRow._cols[17] !== null &&
      String(item.rawRow._cols[17]).trim() !== ''
        ? String(item.rawRow._cols[17]).trim()
        : item.excelKeteranganNote.trim();
    rowCells.push(item.manualNote.trim() || rawColRCell || '');

    // S (18) & T (19): Blank separator columns
    rowCells.push('');
    rowCells.push('');

    // U (20): POIN (0 if completed/OKE, -1 if not completed)
    rowCells.push(item.isCompleted ? 0 : -1);

    // V (21): TANGGAL PENYELESAIAN (DD/MM/YYYY if completed & has completedAt, else "")
    rowCells.push(
      item.isCompleted ? formatCompletedAtDDMMYYYY(item.completedAt) : ''
    );

    // W (22): CATATAN ADMIN (hybrid live/Excel admin revision note without prefix labels, or "")
    rowCells.push(sanitizeAdminRevisionNote(item.adminNote));

    aoa.push(rowCells);
  }

  const ws = XLSX.utils.aoa_to_sheet(aoa);

  // Format numeric Excel serial dates in Column H (Tgl. Pencairan, index 7) cleanly as dd/mm/yyyy
  for (let r = 1; r < aoa.length; r++) {
    const cellRef = XLSX.utils.encode_cell({ r, c: 7 });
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

  // Set clean column widths for columns A..W
  ws['!cols'] = [
    { wch: 6 }, // A: NO
    { wch: 14 }, // B: No. Reg.
    { wch: 14 }, // C: ID Anggota
    { wch: 16 }, // D: No. Pinjaman
    { wch: 24 }, // E: Nama Anggota
    { wch: 8 }, // F: Ctr.
    { wch: 8 }, // G: Kel.
    { wch: 14 }, // H: Tgl. Pencairan
    { wch: 18 }, // I: Tujuan Pinjaman
    { wch: 14 }, // J: Pokok
    { wch: 14 }, // K: Margin
    { wch: 11 }, // L: Jgk. Waktu
    { wch: 9 }, // M: Pinj. Ke
    { wch: 20 }, // N: Nama Staf
    { wch: 14 }, // O: HARI MINGGON
    { wch: 4 }, // P: (kosong)
    { wch: 18 }, // Q: SUDAH MONITORING
    { wch: 28 }, // R: KETERANGAN
    { wch: 4 }, // S: (kosong)
    { wch: 4 }, // T: (kosong)
    { wch: 8 }, // U: POIN
    { wch: 22 }, // V: TANGGAL PENYELESAIAN
    { wch: 28 }, // W: CATATAN ADMIN
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'DETAIL MONITORING');

  const now = new Date();
  const yyyy = now.getFullYear();
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const dd = String(now.getDate()).padStart(2, '0');
  const fileName = `DETAIL_MONITORING_${yyyy}-${mm}-${dd}.xlsx`;

  XLSX.writeFile(wb, fileName);
}

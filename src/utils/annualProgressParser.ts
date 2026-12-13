import * as XLSX from 'xlsx';
import type {
  AnnualDelinquencyBucket,
  AnnualDelinquencyMonthSummary,
  AnnualDelinquencyStaffBucket,
  AnnualDelinquencySummary,
  AnnualMonthKey,
  AnnualMonthSummary,
  AnnualProgressData,
  AnnualRekapSheetInfo,
  AnnualRekapStafTableRow,
  AnnualStaffMonthRecord,
  GenericSheetRow,
} from '../types/branch';
import { isSummaryRow, normalizeStaffName } from './excelParser';
import { parseNumericValue } from './formatters';

export interface AnnualMonthMeta {
  key: AnnualMonthKey;
  index: number;
  label: string;
  shortLabel: string;
  aliases: string[];
}

export const ANNUAL_MONTH_LIST: AnnualMonthMeta[] = [
  {
    key: 'JANUARI',
    index: 0,
    label: 'Januari',
    shortLabel: 'Jan',
    aliases: ['JANUARI', 'JANUARY', 'JAN'],
  },
  {
    key: 'FEBRUARI',
    index: 1,
    label: 'Februari',
    shortLabel: 'Feb',
    aliases: ['FEBRUARI', 'FEBRUARY', 'PEBRUARI', 'FEB'],
  },
  {
    key: 'MARET',
    index: 2,
    label: 'Maret',
    shortLabel: 'Mar',
    aliases: ['MARET', 'MARCH', 'MAR', 'MRT'],
  },
  {
    key: 'APRIL',
    index: 3,
    label: 'April',
    shortLabel: 'Apr',
    aliases: ['APRIL', 'APR'],
  },
  {
    key: 'MEI',
    index: 4,
    label: 'Mei',
    shortLabel: 'Mei',
    aliases: ['MEI', 'MAY'],
  },
  {
    key: 'JUNI',
    index: 5,
    label: 'Juni',
    shortLabel: 'Jun',
    aliases: ['JUNI', 'JUNE', 'JUN'],
  },
  {
    key: 'JULI',
    index: 6,
    label: 'Juli',
    shortLabel: 'Jul',
    aliases: ['JULI', 'JULY', 'JUL'],
  },
  {
    key: 'AGUSTUS',
    index: 7,
    label: 'Agustus',
    shortLabel: 'Agu',
    aliases: ['AGUSTUS', 'AUGUST', 'AGU', 'AGS', 'AGST', 'AUG'],
  },
  {
    key: 'SEPTEMBER',
    index: 8,
    label: 'September',
    shortLabel: 'Sep',
    aliases: ['SEPTEMBER', 'SEPT', 'SEP'],
  },
  {
    key: 'OKTOBER',
    index: 9,
    label: 'Oktober',
    shortLabel: 'Okt',
    aliases: ['OKTOBER', 'OCTOBER', 'OKT', 'OCT'],
  },
  {
    key: 'NOVEMBER',
    index: 10,
    label: 'November',
    shortLabel: 'Nov',
    aliases: ['NOVEMBER', 'NOPEMBER', 'NOV', 'NOP'],
  },
  {
    key: 'DESEMBER',
    index: 11,
    label: 'Desember',
    shortLabel: 'Des',
    aliases: ['DESEMBER', 'DECEMBER', 'DES', 'DEC'],
  },
];

const ANNUAL_MONTH_BY_KEY: Record<AnnualMonthKey, AnnualMonthMeta> =
  ANNUAL_MONTH_LIST.reduce(
    (acc, item) => {
      acc[item.key] = item;
      return acc;
    },
    {} as Record<AnnualMonthKey, AnnualMonthMeta>
  );

export function createEmptyStaffMonthRecord(
  staffName = 'TOTAL CABANG',
  team = ''
): AnnualStaffMonthRecord {
  return {
    staffName,
    normalizedName: normalizeStaffName(staffName),
    team,
    parBaru: 0,
    osBerkurang: 0,
    parSelesai: 0,
    osPerubahan: 0,
    nonUmum: 0,
    tpk: 0,
    osPokokTpk: 0,
    netAnggota: 0,
    jumlahMonitoring: 0,
    transPar: 0,
    totalPoin: 0,
    pctOsPar: 0,
    targetPar: 0,
    osPar: 0,
    disburse: 0,
    outstanding: 0,
    klien: 0,
    colZValue: null,
  };
}

export function createEmptyAnnualProgressData(): AnnualProgressData {
  return {
    fileName: '',
    uploadedAt: '',
    shareRevision: 0,
    sharedAtLabel: '',
    sharedByName: '',
    detectedYear: '',
    months: ANNUAL_MONTH_LIST.map((m) => ({
      monthKey: m.key,
      monthIndex: m.index,
      monthLabel: m.label,
      shortLabel: m.shortLabel,
      sheetName: '',
      hasData: false,
      staffCount: 0,
      branchTotal: createEmptyStaffMonthRecord(),
      staffRows: [],
      colZHeader: '',
    })),
    populatedMonthKeys: [],
    rekapSheets: [],
    rekapBulananSheetName: '',
    rekapStafSheetName: '',
    rekapStafRows: [],
    splSheetName: '',
    splTableHeaders: [],
    splTableRows: [],
    delinquencySummary: undefined,
  };
}

export function createEmptyDelinquencyBucket(): AnnualDelinquencyBucket {
  return {
    naikParCount: 0,
    naikParOs: 0,
    turunParCount: 0,
    turunParOs: 0,
    osBerkurangCount: 0,
    osBerkurangOs: 0,
  };
}

function isExcelErrorString(raw: unknown): boolean {
  if (typeof raw !== 'string') return false;
  const t = raw.trim().toUpperCase();
  return (
    t === '#DIV/0!' ||
    t === '#REF!' ||
    t === '#N/A' ||
    t === '#VALUE!' ||
    t === '#NAME?' ||
    t === '#NUM!' ||
    t === '#NULL!' ||
    t === 'NAN' ||
    t === 'INFINITY' ||
    t === '-INFINITY'
  );
}

function safeParseNumber(raw: unknown): number {
  if (raw === null || raw === undefined || raw === '') return 0;
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : 0;
  }
  if (isExcelErrorString(raw)) return 0;
  const str = String(raw).trim();
  if (!str || str === '-' || str === '--' || str === '—') return 0;
  const parsed = parseNumericValue(str);
  return Number.isFinite(parsed) ? parsed : 0;
}

/**
 * Menghitung / menormalisasi % PAR agar selalu berupa rasio persentase yang valid (0%–100%).
 * - Jika `outstanding` (Jumlah Pinjaman / Outstanding) > 0: selalu hitung `(osPar / outstanding) * 100`.
 * - Jika `outstanding` <= 0 (pembagi 0 / kosong): kembalikan 0 bila nilai mentah tidak valid / > 100
 *   (mencegah nominal Rupiah mentah seperti 155.000.000 atau 96.490 tampil sebagai persen).
 */
export function computeValidParPercent(
  osPar: number,
  outstanding: number,
  rawPctOsPar?: number
): number {
  const safeOsPar = Number.isFinite(osPar) ? Math.max(0, osPar) : 0;
  const safeOutstanding = Number.isFinite(outstanding)
    ? Math.max(0, outstanding)
    : 0;

  // Rumus utama: OS PAR / Jumlah Pinjaman (Outstanding) * 100
  if (safeOutstanding > 0) {
    if (safeOsPar <= 0) return 0;
    const ratio = (safeOsPar / safeOutstanding) * 100;
    if (!Number.isFinite(ratio) || ratio <= 0) return 0;
    return Number(Math.min(100, ratio).toFixed(2));
  }

  // Pembagi 0 / kosong: tolak nilai tidak valid, negatif, atau > 100 (nominal Rupiah mentah / kali 100 ganda)
  if (
    safeOsPar <= 0 ||
    typeof rawPctOsPar !== 'number' ||
    !Number.isFinite(rawPctOsPar)
  ) {
    return 0;
  }

  if (rawPctOsPar <= 0 || rawPctOsPar > 100) {
    return 0;
  }

  if (Math.abs(rawPctOsPar - safeOsPar) < 1e-6 && safeOsPar > 50) {
    return 0;
  }

  return Number(rawPctOsPar.toFixed(2));
}

function safeParsePercent(
  raw: unknown,
  osPar: number,
  outstanding: number
): number {
  // Jika pembagi (Jumlah Pinjaman / Outstanding) tersedia (> 0), selalu hitung rasio yang valid: OS PAR / Outstanding * 100
  if (Number.isFinite(outstanding) && outstanding > 0) {
    return computeValidParPercent(osPar, outstanding);
  }

  if (
    raw === null ||
    raw === undefined ||
    raw === '' ||
    isExcelErrorString(raw)
  ) {
    return 0;
  }

  if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!trimmed || trimmed === '-' || trimmed === '--') {
      return 0;
    }
    const hasPctSign = trimmed.includes('%');
    const num = safeParseNumber(trimmed.replace(/%/g, ''));
    if (!Number.isFinite(num) || num <= 0) return 0;
    if (hasPctSign) {
      return computeValidParPercent(osPar, 0, num);
    }
    if (num > 0 && num <= 1) {
      return computeValidParPercent(osPar, 0, num * 100);
    }
    // Tolak angka mentah > 100 (nominal Rupiah)
    return computeValidParPercent(osPar, 0, num);
  }

  if (typeof raw === 'number' && Number.isFinite(raw)) {
    if (raw <= 0) return 0;
    // Excel menyimpan persen sebagai desimal (0.1059 = 10.59%)
    if (raw <= 1) {
      return computeValidParPercent(osPar, 0, raw * 100);
    }
    // Tolak angka mentah > 100 (nominal Rupiah seperti 96.490 atau 155.000.000)
    return computeValidParPercent(osPar, 0, raw);
  }

  return 0;
}

function normalizeHeaderCell(val: unknown): string {
  if (val === null || val === undefined) return '';
  return String(val)
    .toUpperCase()
    .replace(/\r?\n/g, ' ')
    .replace(/[^A-Z0-9%]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function matchMonthSheetName(sheetName: string): AnnualMonthMeta | null {
  const norm = String(sheetName || '')
    .toUpperCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!norm) return null;
  // Jangan salah cocokkan sheet REKAP/DETAIL/MASTER/LAIN-LAIN/SPL/CTAP
  if (
    norm.includes('REKAP') ||
    norm.includes('DETAIL') ||
    norm.includes('MASTER') ||
    norm.includes('LAIN') ||
    norm === 'ADM' ||
    norm === 'SPL' ||
    norm === 'CTAP' ||
    norm === 'BULANAN' ||
    norm === 'TAHUNAN'
  ) {
    return null;
  }

  const tokens = norm.split(' ').filter(Boolean);
  for (const m of ANNUAL_MONTH_LIST) {
    for (const alias of m.aliases) {
      if (norm === alias) return m;
      if (tokens.includes(alias)) return m;
      // Tangani format seperti "DESEMBER2025" atau "DES25"
      const regex = new RegExp(`^${alias}\\d{2,4}$`);
      if (tokens.some((tok) => regex.test(tok))) return m;
    }
  }
  return null;
}

function isRekapStafSheetName(sheetName: string): boolean {
  const norm = String(sheetName || '')
    .toUpperCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return (
    norm === 'REKAP STAF' ||
    norm === 'REKAP STAFF' ||
    norm.includes('REKAP STAF') ||
    norm.includes('REKAP STAFF') ||
    norm.includes('REKAP PER STAF') ||
    norm.includes('REKAP KINERJA STAF')
  );
}

function isRekapBulananSheetName(sheetName: string): boolean {
  const norm = String(sheetName || '')
    .toUpperCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (isRekapStafSheetName(norm)) return false;
  if (norm.includes('MINGGU')) return false;
  return (
    norm === 'REKAP' ||
    norm === 'REKAP BULANAN' ||
    norm === 'REKAP TAHUNAN' ||
    norm === 'REKAP CABANG' ||
    norm.startsWith('REKAP ')
  );
}

function isRekapSheetName(sheetName: string): boolean {
  const norm = String(sheetName || '')
    .toUpperCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return (
    norm === 'REKAP' ||
    norm.startsWith('REKAP ') ||
    norm.includes('REKAP MINGGUAN') ||
    norm.includes('REKAP TAHUNAN') ||
    norm.includes('REKAP BULANAN') ||
    norm.includes('REKAP STAF') ||
    norm.includes('REKAP STAFF')
  );
}

function isDelinquencyChangesSheetName(sheetName: string): boolean {
  const norm = String(sheetName || '')
    .toUpperCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!norm) return false;
  if (norm.includes('DETAIL PAR') || norm.includes('REKAP')) return false;
  return (
    norm === 'PERUBAHAN DELINKUENSI' ||
    norm === 'PERUBAHAN DELIQUENSY' ||
    norm.includes('PERUBAHAN DELINKUENSI') ||
    norm.includes('PERUBAHAN DELINQUENCY') ||
    norm.includes('PERUBAHAN DELIQUENSY') ||
    norm.includes('PERUBAHAN DELIQUENSI') ||
    norm.includes('PERUBAHAN DELIKUENSI') ||
    norm.includes('PERUBAHAN DELINQ') ||
    norm.includes('DELINKUENSI') ||
    norm.includes('DELINQUENCY') ||
    norm.includes('DELIQUENSY') ||
    norm.includes('DELIQUENSI') ||
    norm.includes('DELIQUENCY') ||
    norm.includes('DELIKUENSI') ||
    norm.includes('DELIKUENSY') ||
    /DELI[NQK]/.test(norm)
  );
}

function matchMonthLabelValue(raw: unknown): AnnualMonthMeta | null {
  const norm = String(raw || '')
    .toUpperCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!norm || /^\d+$/.test(norm)) return null;
  const tokens = norm.split(' ').filter(Boolean);
  for (const m of ANNUAL_MONTH_LIST) {
    for (const alias of m.aliases) {
      if (norm === alias) return m;
      if (tokens.includes(alias)) return m;
      const regex = new RegExp(`^${alias}\\d{2,4}$`);
      if (tokens.some((tok) => regex.test(tok))) return m;
    }
  }
  return null;
}

function extractYearHint(fileName: string, sheetNames: string[]): string {
  const yearRegex = /\b(20[2-3]\d)\b/;
  const fromFile = fileName.match(yearRegex);
  if (fromFile?.[1]) return fromFile[1];
  for (const name of sheetNames) {
    const m = name.match(yearRegex);
    if (m?.[1]) return m[1];
  }
  return '';
}

function recordHasMeaningfulMetric(r: AnnualStaffMonthRecord): boolean {
  return (
    Math.abs(r.outstanding) > 0 ||
    Math.abs(r.disburse) > 0 ||
    Math.abs(r.osPar) > 0 ||
    Math.abs(r.pctOsPar) > 0 ||
    Math.abs(r.parBaru) > 0 ||
    Math.abs(r.osBerkurang) > 0 ||
    Math.abs(r.parSelesai) > 0 ||
    Math.abs(r.osPerubahan) > 0 ||
    Math.abs(r.tpk) > 0 ||
    Math.abs(r.osPokokTpk) > 0 ||
    Math.abs(r.nonUmum) > 0 ||
    Math.abs(r.netAnggota) > 0 ||
    Math.abs(r.jumlahMonitoring) > 0 ||
    Math.abs(r.transPar) > 0 ||
    Math.abs(r.totalPoin) > 0 ||
    Math.abs(r.klien) > 0 ||
    (typeof r.colZValue === 'number' && Math.abs(r.colZValue) > 0)
  );
}

function isNonStaffNoteRow(label: string): boolean {
  const norm = String(label || '')
    .toUpperCase()
    .replace(/\s+/g, ' ')
    .trim();
  if (!norm) return true;
  if (/^\d+$/.test(norm)) return true;
  if (
    norm.startsWith('CATATAN') ||
    norm.startsWith('KETERANGAN') ||
    norm.startsWith('NOTE') ||
    norm.startsWith('SUMBER') ||
    norm.startsWith('PERIODE') ||
    norm.startsWith('BULAN') ||
    norm.startsWith('CABANG') ||
    norm.startsWith('TARGET') ||
    norm.startsWith('NAMA STAF') ||
    norm.startsWith('NAMA FO') ||
    norm === 'NAMA' ||
    norm === 'NO' ||
    norm === 'STAF' ||
    norm === 'TIM' ||
    norm === 'TEAM' ||
    norm.startsWith('RATA') ||
    norm.startsWith('AVERAGE') ||
    norm.startsWith('AVG') ||
    norm.startsWith('MIN') ||
    norm.startsWith('MAX')
  ) {
    return true;
  }
  return false;
}

type AnnualSheetMode = 'MONTHLY' | 'REKAP' | 'REKAP_STAF';

interface DetectedColumns {
  headerRowIdx: number;
  dataStartRowIdx: number;
  bulan: number;
  bulanTerakhir: number;
  namaStaf: number;
  team: number;
  parBaru: number;
  osBerkurang: number;
  parSelesai: number;
  osPerubahan: number;
  nonUmum: number;
  tpk: number;
  osPokokTpk: number;
  netAnggota: number;
  jumlahMonitoring: number;
  transPar: number;
  totalPoin: number;
  pctOsPar: number;
  targetPar: number;
  osPar: number;
  disburse: number;
  outstanding: number;
  altOutstanding: number;
  klien: number;
  altKlien: number;
  colZ: number;
  colZHeader: string;
}

function detectMonthlySheetColumns(
  matrix: unknown[][],
  sheetMode: AnnualSheetMode = 'MONTHLY'
): DetectedColumns {
  const maxScanRow = Math.min(matrix.length, 10);
  let bestRowIdx = sheetMode === 'REKAP' ? 2 : sheetMode === 'REKAP_STAF' ? 1 : 0;
  let bestScore = -1;

  const headerKeywords = [
    'NAMA STAF',
    'NAMA FO',
    'NAMA PETUGAS',
    'STAF',
    'BULAN',
    'BULAN TERAKHIR',
    'PERIODE',
    'PAR BARU',
    'OS BERKURANG',
    'OUTSTANDING BERKURANG',
    'PAR SELESAI',
    'PERUBAHAN OS PAR',
    'OS PERUBAHAN',
    'PERUBAHAN PAR',
    'NON UMUM',
    'TPK',
    'OS POKOK TPK',
    'OS POKOK',
    'NET ANGGOTA',
    'MONITORING',
    'TOTAL POIN STAF',
    'TOTAL POIN',
    'POIN',
    'NET OUTSTANDING PAR',
    'OUTSTANDING PAR',
    'OS PAR',
    'REKENING PAR',
    'REKENING PEMINJAM',
    'TARGET ANGGOTA',
    'JUMLAH ANGGOTA',
    'RASIO PAR',
    'RATIO PAR',
    'OUTSTANDING',
    'JUMLAH PINJAMAN',
    'TOTAL PINJAMAN',
    'DISBURSE',
    'PENCAIRAN',
    'KLIEN',
    'CLIEN',
  ];

  for (let r = 0; r < maxScanRow; r++) {
    const row = matrix[r] || [];
    let score = 0;
    for (let c = 0; c < Math.min(row.length, 38); c++) {
      const text = normalizeHeaderCell(row[c]);
      if (!text) continue;
      for (const kw of headerKeywords) {
        if (text === kw) {
          score += 3;
          break;
        } else if (text.includes(kw)) {
          score += 2;
          break;
        }
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
    }
  }

  if (bestScore <= 0) {
    bestRowIdx = sheetMode === 'REKAP' ? 2 : sheetMode === 'REKAP_STAF' ? 1 : 0;
  }

  // Gabungkan teks header dari bestRowIdx dan 1 baris di atas/bawah jika ada merged sub-header
  const headerRow = matrix[bestRowIdx] || [];
  const prevRow = bestRowIdx > 0 ? matrix[bestRowIdx - 1] || [] : [];
  const nextRow =
    bestRowIdx + 1 < matrix.length ? matrix[bestRowIdx + 1] || [] : [];

  // Cek apakah baris tepat di bawah bestRowIdx adalah sub-header (bukan baris bulan / nama staf / angka data)
  let hasSubHeaderRow = false;
  if (nextRow.length > 0 && bestScore > 0) {
    const nextCol0IsMonth = Boolean(matchMonthLabelValue(nextRow[0]));
    let subHeaderKeywordHits = 0;
    let numericCellsInNext = 0;
    if (!nextCol0IsMonth) {
      for (let c = 0; c < Math.min(nextRow.length, 35); c++) {
        const raw = nextRow[c];
        if (typeof raw === 'number' && Number.isFinite(raw) && raw !== 0) {
          numericCellsInNext += 1;
        }
        const norm = normalizeHeaderCell(raw);
        if (
          norm &&
          (norm.includes('PAR') ||
            norm.includes('TPK') ||
            norm.includes('OS') ||
            norm.includes('POIN') ||
            norm.includes('AGT') ||
            norm.includes('KLIEN') ||
            norm.includes('DISBURSE') ||
            norm.includes('OUTSTANDING') ||
            norm.includes('PINJAMAN') ||
            norm.includes('RASIO') ||
            norm.includes('REKENING') ||
            norm.includes('NET'))
        ) {
          subHeaderKeywordHits += 1;
        }
      }
    }
    if (subHeaderKeywordHits >= 2 && numericCellsInNext === 0) {
      hasSubHeaderRow = true;
    }
  }

  const maxCol = Math.max(
    headerRow.length,
    prevRow.length,
    hasSubHeaderRow ? nextRow.length : 0,
    28 // Pastikan kolom AA (index 26) selalu tercakup
  );

  const mainHeaders: string[] = [];
  const combinedHeaders: string[] = [];
  const rawMainHeaders: string[] = [];
  for (let c = 0; c < maxCol; c++) {
    const hPrev = normalizeHeaderCell(prevRow[c]);
    const hMain = normalizeHeaderCell(headerRow[c]);
    const hSub = hasSubHeaderRow ? normalizeHeaderCell(nextRow[c]) : '';
    rawMainHeaders[c] = String(
      (hasSubHeaderRow && nextRow[c] ? nextRow[c] : headerRow[c]) ||
        prevRow[c] ||
        ''
    )
      .replace(/\r?\n/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    const mainParts = [hMain, hSub].filter(
      (p, idx, arr) => Boolean(p) && arr.indexOf(p) === idx
    );
    mainHeaders[c] = mainParts.join(' ').trim();
    const allParts = [hPrev, hMain, hSub].filter(
      (p, idx, arr) => Boolean(p) && arr.indexOf(p) === idx
    );
    combinedHeaders[c] = allParts.join(' ').trim();
  }

  // Utamakan pencocokan pada baris header utama (tanpa banner judul di baris atas), lalu fallback ke gabungan prev+main+sub
  const findCol = (
    matchers: Array<(h: string) => boolean>,
    exclude: Set<number> = new Set()
  ): number => {
    for (const matcher of matchers) {
      for (let c = 0; c < mainHeaders.length; c++) {
        if (exclude.has(c)) continue;
        const h = mainHeaders[c];
        if (h && matcher(h)) return c;
      }
    }
    for (const matcher of matchers) {
      for (let c = 0; c < combinedHeaders.length; c++) {
        if (exclude.has(c)) continue;
        const h = combinedHeaders[c];
        if (h && matcher(h)) return c;
      }
    }
    return -1;
  };

  const used = new Set<number>();
  // TAHAP 1: Deteksi berbasis NAMA HEADER terlebih dahulu (tahan terhadap penyisipan/pergeseran kolom, termasuk kolom B)
  const pickByHeader = (matchers: Array<(h: string) => boolean>): number => {
    const found = findCol(matchers, used);
    if (found >= 0) {
      used.add(found);
      return found;
    }
    return -1;
  };

  let bulanTerakhir = pickByHeader([
    (h) =>
      h === 'BULAN TERAKHIR' ||
      h.includes('BULAN TERAKHIR') ||
      h.includes('LAST MONTH') ||
      h.includes('PERIODE TERAKHIR') ||
      h.includes('BULAN AKTIF'),
  ]);

  let bulan = pickByHeader([
    (h) =>
      h === 'BULAN' ||
      h === 'PERIODE' ||
      h === 'MONTH' ||
      h === 'BULAN REKAP' ||
      h === 'NAMA BULAN',
    (h) =>
      (h.includes('BULAN') || h.includes('PERIODE')) &&
      !h.includes('TERAKHIR') &&
      !h.includes('PERUBAHAN') &&
      !h.includes('PAR') &&
      !h.includes('TPK'),
  ]);

  let namaStaf = pickByHeader([
    (h) => h === 'NAMA STAF' || h === 'NAMA FO' || h === 'NAMA PETUGAS',
    (h) =>
      h.includes('NAMA STAF') ||
      h.includes('NAMA FO') ||
      h.includes('NAMA PETUGAS') ||
      h.includes('DUSUN NAME') ||
      h.includes('OFFICER'),
    (h) => h === 'NAMA' || h === 'STAF',
  ]);

  let team = pickByHeader([
    (h) => h === 'TIM' || h === 'TEAM' || h === 'KELOMPOK',
    (h) => h.includes('TIM ') || h.includes('TEAM'),
  ]);

  let parBaru = pickByHeader([
    (h) => h === 'PAR BARU' || h.includes('PAR BARU'),
    (h) => h.includes('NAIK PAR') || h.includes('PAR NAIK'),
  ]);

  let osBerkurang = pickByHeader([
    (h) =>
      h === 'OS BERKURANG' ||
      h.includes('OS BERKURANG') ||
      h.includes('OUTSTANDING BERKURANG') ||
      h.includes('OS TURUN'),
    (h) => h.includes('BERKURANG') && (h.includes('PAR') || h.includes('OS')),
  ]);

  let parSelesai = pickByHeader([
    (h) =>
      h === 'PAR SELESAI' ||
      h.includes('PAR SELESAI') ||
      h.includes('SELESAI PAR'),
    (h) => h.includes('KASUS SELESAI') || h.includes('TURUN PAR'),
  ]);

  // PERUBAHAN OS PAR: deteksi berdasarkan nama header di seluruh kolom terlebih dahulu
  // (hindari salah cocok dengan NET OUTSTANDING PAR, REKENING PAR, atau RASIO PAR)
  let osPerubahan = pickByHeader([
    (h) =>
      (h === 'PERUBAHAN OS PAR' ||
        h.includes('PERUBAHAN OS PAR') ||
        h.includes('OS PERUBAHAN') ||
        h.includes('PERUBAHAN OS') ||
        h.includes('PERUBAHAN PAR') ||
        h.includes('SELISIH OS PAR')) &&
      !h.includes('NET OUTSTANDING PAR') &&
      !h.includes('REKENING') &&
      !h.includes('RASIO') &&
      !h.includes('RATIO') &&
      !h.includes('%'),
  ]);

  let nonUmum = pickByHeader([
    (h) => h === 'NON UMUM' || h.includes('NON UMUM') || h.includes('NONUMUM'),
    (h) => h.includes('PINJAMAN KHUSUS'),
  ]);

  let osPokokTpk = pickByHeader([
    (h) =>
      h === 'OS POKOK TPK' ||
      h.includes('OS POKOK TPK') ||
      h.includes('OS TPK'),
    (h) => h.includes('POKOK TPK') || h.includes('NOMINAL TPK'),
  ]);

  let tpk = pickByHeader([
    (h) => h === 'TPK' || h === 'JML TPK' || h === 'JUMLAH TPK',
    (h) =>
      (h.includes('TPK') || h.includes('KLIEN TPK')) &&
      !h.includes('OS') &&
      !h.includes('POKOK') &&
      !h.includes('NOMINAL') &&
      !h.includes('POIN'),
  ]);

  let netAnggota = pickByHeader([
    (h) =>
      h === 'NET ANGGOTA' ||
      h.includes('NET ANGGOTA') ||
      h.includes('NET AGT') ||
      h === 'AGT' ||
      h === 'NET MEMBER',
    (h) =>
      h.includes('ANGGOTA') &&
      !h.includes('TARGET') &&
      !h.includes('TIDAK') &&
      !h.includes('JUMLAH') &&
      !h.includes('JML') &&
      !h.includes('TOTAL'),
  ]);

  let jumlahMonitoring = pickByHeader([
    (h) => h.includes('JUMLAH MONITORING') || h.includes('JML MONITORING'),
    (h) => h === 'MONITORING' || h.includes('MONITORING'),
  ]);

  let transPar = pickByHeader([
    (h) => h.includes('TRANS PAR') || h.includes('TRANSPAR'),
  ]);

  let totalPoin = pickByHeader([
    (h) =>
      h === 'TOTAL POIN STAF' ||
      h.includes('TOTAL POIN STAF') ||
      h.includes('TOTAL POIN'),
    (h) => h === 'POIN' || h === 'POIN STAF' || h.includes('JUMLAH POIN'),
  ]);

  // Cadangkan kolom REKENING PAR & TARGET ANGGOTA agar tidak pernah tertukar dengan RASIO PAR / OS PAR / NET ANGGOTA
  pickByHeader([
    (h) =>
      h === 'REKENING PAR' ||
      h.includes('REKENING PAR') ||
      h.includes('REK PAR'),
  ]);
  pickByHeader([
    (h) =>
      h === 'TARGET ANGGOTA' ||
      h.includes('TARGET ANGGOTA') ||
      h.includes('TARGET AGT'),
  ]);

  let pctOsPar = pickByHeader([
    (h) =>
      (h === 'RASIO PAR' ||
        h === 'RATIO PAR' ||
        h.includes('RASIO PAR') ||
        h.includes('RATIO PAR') ||
        h.includes('RASIO OS PAR') ||
        h.includes('RASIO DELINKUENSI') ||
        h.includes('% OS PAR') ||
        h.includes('% OUTSTANDING PAR') ||
        h.includes('PAR %') ||
        h.includes('% PAR') ||
        h.includes('PERSEN PAR')) &&
      !h.includes('REKENING'),
    (h) =>
      (h.includes('%') || h.includes('RASIO') || h.includes('RATIO')) &&
      h.includes('PAR') &&
      !h.includes('REKENING'),
  ]);

  let targetPar = pickByHeader([(h) => h.includes('TARGET PAR')]);

  let osPar = pickByHeader([
    (h) =>
      (h === 'NET OUTSTANDING PAR' ||
        h.includes('NET OUTSTANDING PAR') ||
        h === 'NET OS PAR' ||
        h.includes('NET OS PAR') ||
        h === 'OUTSTANDING PAR' ||
        h === 'OS PAR' ||
        h.includes('OUTSTANDING PAR') ||
        h.includes('OUTSTANDING BERMASALAH')) &&
      !h.includes('PERUBAHAN') &&
      !h.includes('REKENING') &&
      !h.includes('%') &&
      !h.includes('RASIO') &&
      !h.includes('RATIO') &&
      !h.includes('TARGET'),
    (h) =>
      (h.includes('OS PAR') || h === 'NET PAR') &&
      !h.includes('PERUBAHAN') &&
      !h.includes('REKENING') &&
      !h.includes('%') &&
      !h.includes('RASIO') &&
      !h.includes('RATIO') &&
      !h.includes('TARGET'),
  ]);

  let disburse = pickByHeader([
    (h) =>
      h === 'DISBURSE' ||
      h === 'PENCAIRAN' ||
      h === 'TOTAL DISBURSE' ||
      h === 'TOTAL PENCAIRAN',
    (h) =>
      (h.includes('DISBURSE') || h.includes('PENCAIRAN')) &&
      !h.includes('TANGGAL') &&
      !h.includes('STATUS'),
  ]);

  let klien = pickByHeader([
    (h) =>
      h === 'KLIEN' ||
      h === 'CLIEN' ||
      h === 'CLIENT' ||
      h === 'JUMLAH KLIEN' ||
      h === 'JUMLAH CLIENT' ||
      h === 'JML KLIEN' ||
      h === 'JUMLAH ANGGOTA' ||
      h === 'JML ANGGOTA',
    (h) =>
      h === 'REKENING PEMINJAM' ||
      h.includes('REKENING PEMINJAM') ||
      h.includes('REK PEMINJAM'),
    (h) =>
      (h.includes('KLIEN') || h.includes('CLIEN')) &&
      !h.includes('TPK') &&
      !h.includes('PAR'),
  ]);

  let altKlien = pickByHeader([
    (h) =>
      h === 'REKENING PEMINJAM' ||
      h.includes('REKENING PEMINJAM') ||
      h.includes('REK PEMINJAM') ||
      h === 'JUMLAH ANGGOTA' ||
      h === 'JML ANGGOTA',
  ]);

  const isPureOutstandingHeader = (h: string) =>
    h === 'OUTSTANDING' ||
    h === 'OS' ||
    h === 'TOTAL OUTSTANDING' ||
    h === 'OS TOTAL' ||
    h === 'JUMLAH PINJAMAN' ||
    h === 'TOTAL PINJAMAN' ||
    h === 'SALDO PINJAMAN' ||
    h === 'OS PINJAMAN' ||
    h === 'POKOK PINJAMAN' ||
    ((h.includes('OUTSTANDING') ||
      h.includes('JUMLAH PINJAMAN') ||
      h.includes('TOTAL PINJAMAN') ||
      h.includes('SALDO PINJAMAN') ||
      h.includes('OS PINJAMAN') ||
      h.includes('POKOK PINJAMAN')) &&
      !h.includes('PAR') &&
      !h.includes('TPK') &&
      !h.includes('NON UMUM') &&
      !h.includes('KHUSUS') &&
      !h.includes('REKENING') &&
      !h.includes('%') &&
      !h.includes('RASIO') &&
      !h.includes('RATIO') &&
      !h.includes('BERMASALAH') &&
      !h.includes('BERKURANG'));

  let outstanding = pickByHeader([
    (h) =>
      h === 'JUMLAH PINJAMAN' ||
      h === 'TOTAL PINJAMAN' ||
      h === 'OUTSTANDING' ||
      h === 'OS' ||
      h === 'TOTAL OUTSTANDING',
    isPureOutstandingHeader,
  ]);

  // Bila sheet memiliki 2 kolom Outstanding (mis. Kolom U = TOTAL OUTSTANDING dan Kolom Y = OUTSTANDING), simpan cadangannya
  let altOutstanding = pickByHeader([isPureOutstandingHeader]);

  // TAHAP 2: Cadangan berbasis posisi kolom HANYA bila header kolom terkait kosong (atau sheet tanpa header)
  const sheetHasRecognizedHeaders = bestScore >= 6;
  const isRevisi4Layout =
    sheetMode === 'REKAP' ||
    sheetMode === 'REKAP_STAF' ||
    nonUmum === 6 ||
    tpk === 7 ||
    osPokokTpk === 8 ||
    totalPoin === 12 ||
    disburse === 13 ||
    outstanding === 15 ||
    osPar === 17 ||
    pctOsPar === 20;

  const anchorPairs: Array<[number, number]> = isRevisi4Layout
    ? [
        [parBaru, 2],
        [osBerkurang, 3],
        [parSelesai, 4],
        [osPerubahan, 5],
        [nonUmum, 6],
        [tpk, 7],
        [osPokokTpk, 8],
        [totalPoin, 12],
      ]
    : [
        [parBaru, 2],
        [osBerkurang, 3],
        [parSelesai, 4],
        [osPerubahan, 5],
        [tpk, 8],
        [osPokokTpk, 9],
        [totalPoin, 15],
      ];

  const shiftVotes = new Map<number, number>();
  for (const [actual, expected] of anchorPairs) {
    if (actual >= 0) {
      const diff = actual - expected;
      shiftVotes.set(diff, (shiftVotes.get(diff) || 0) + 1);
    }
  }
  let detectedShift = 0;
  let bestVoteCount = 0;
  for (const [diff, count] of shiftVotes.entries()) {
    if (count > bestVoteCount) {
      bestVoteCount = count;
      detectedShift = diff;
    }
  }

  const pickFallback = (
    current: number,
    defaultIdx: number,
    applyShift: boolean
  ): number => {
    if (current >= 0) return current;
    const candidate = defaultIdx + (applyShift ? detectedShift : 0);
    if (candidate < 0 || candidate >= maxCol || used.has(candidate)) {
      return -1;
    }
    // Jika sheet memiliki baris header valid, JANGAN ambil kolom yang sudah punya teks header lain!
    if (sheetHasRecognizedHeaders && mainHeaders[candidate]) {
      return -1;
    }
    used.add(candidate);
    return candidate;
  };

  if (sheetMode === 'REKAP') {
    bulan = pickFallback(bulan, 0, false); // A = BULAN
  } else {
    namaStaf = pickFallback(namaStaf, 0, false); // A = NAMA STAF
    team = pickFallback(team, 1, false); // B = TIM (bila ada)
  }

  parBaru = pickFallback(parBaru, 2, true); // C
  osBerkurang = pickFallback(osBerkurang, 3, true); // D
  parSelesai = pickFallback(parSelesai, 4, true); // E
  osPerubahan = pickFallback(osPerubahan, 5, true); // F

  if (isRevisi4Layout) {
    // Pemetaan standar PROGRES_TAHUNAN_revisi4.xlsx:
    // - REKAP / REKAP STAF: R (17) = NET OUTSTANDING PAR, U (20) = RASIO PAR
    // - Sheet bulanan JANUARI–DESEMBER: U (20) = NET OUTSTANDING PAR
    nonUmum = pickFallback(nonUmum, 6, true); // G
    tpk = pickFallback(tpk, 7, true); // H
    osPokokTpk = pickFallback(osPokokTpk, 8, true); // I
    netAnggota = pickFallback(netAnggota, 9, true); // J
    jumlahMonitoring = pickFallback(jumlahMonitoring, 10, true); // K
    transPar = pickFallback(transPar, 11, true); // L
    totalPoin = pickFallback(totalPoin, 12, true); // M
    disburse = pickFallback(disburse, 13, true); // N
    klien = pickFallback(klien, 14, true); // O = JUMLAH ANGGOTA
    outstanding = pickFallback(outstanding, 15, true); // P = JUMLAH PINJAMAN
    if (sheetMode === 'MONTHLY') {
      // Pada sheet bulanan JANUARI–DESEMBER, utamakan Kolom U (20) untuk NET OUTSTANDING PAR
      osPar = pickFallback(osPar, 20, true);
      if (osPar < 0) osPar = pickFallback(osPar, 17, true);
      altKlien = pickFallback(altKlien, 19, true); // T = REKENING PEMINJAM
      pctOsPar = pickFallback(pctOsPar, 16, true);
    } else {
      // Q = 16 REKENING PAR
      osPar = pickFallback(osPar, 17, true); // R = NET OUTSTANDING PAR
      // S = 18 TARGET ANGGOTA
      altKlien = pickFallback(altKlien, 19, true); // T = REKENING PEMINJAM
      pctOsPar = pickFallback(pctOsPar, 20, true); // U = RASIO PAR
    }
    if (sheetMode === 'REKAP_STAF') {
      bulanTerakhir = pickFallback(bulanTerakhir, 26, false); // AA = BULAN TERAKHIR
    }
  } else {
    nonUmum = pickFallback(nonUmum, 7, true); // H
    tpk = pickFallback(tpk, 8, true); // I
    osPokokTpk = pickFallback(osPokokTpk, 9, true); // J
    netAnggota = pickFallback(netAnggota, 11, true); // L
    jumlahMonitoring = pickFallback(jumlahMonitoring, 12, true); // M
    transPar = pickFallback(transPar, 13, true); // N
    totalPoin = pickFallback(totalPoin, 15, true); // P
    pctOsPar = pickFallback(pctOsPar, 16, true); // Q
    targetPar = pickFallback(targetPar, 17, true); // R
    // Sheet bulanan JANUARI–DESEMBER: utamakan Kolom U (20) untuk NET OUTSTANDING PAR, cadangan Kolom S (18)
    osPar = pickFallback(osPar, 20, true);
    if (osPar < 0) {
      osPar = pickFallback(osPar, 18, true); // S
    }
    klien = pickFallback(klien, 23, true); // X
    outstanding = pickFallback(outstanding, 24, true); // Y
    altOutstanding = pickFallback(altOutstanding, 20, true); // U (hanya jika belum terpakai osPar)
  }

  const colZCandidate = 25 + detectedShift;
  const colZ =
    colZCandidate >= 0 && colZCandidate < maxCol && !used.has(colZCandidate)
      ? colZCandidate
      : !used.has(25) && 25 < maxCol
      ? 25
      : -1;
  const colZHeader = colZ >= 0 ? rawMainHeaders[colZ] || '' : '';

  return {
    headerRowIdx: bestRowIdx,
    dataStartRowIdx: bestRowIdx + (hasSubHeaderRow ? 2 : 1),
    bulan,
    bulanTerakhir,
    namaStaf,
    team,
    parBaru,
    osBerkurang,
    parSelesai,
    osPerubahan,
    nonUmum,
    tpk,
    osPokokTpk,
    netAnggota,
    jumlahMonitoring,
    transPar,
    totalPoin,
    pctOsPar,
    targetPar,
    osPar,
    disburse,
    outstanding,
    altOutstanding,
    klien,
    altKlien,
    colZ,
    colZHeader,
  };
}

function parseMonthlyWorksheet(
  ws: XLSX.WorkSheet,
  sheetName: string,
  meta: AnnualMonthMeta
): AnnualMonthSummary {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
    header: 1,
    defval: '',
    raw: true,
  });

  if (!Array.isArray(matrix) || matrix.length === 0) {
    return {
      monthKey: meta.key,
      monthIndex: meta.index,
      monthLabel: meta.label,
      shortLabel: meta.shortLabel,
      sheetName,
      hasData: false,
      staffCount: 0,
      branchTotal: createEmptyStaffMonthRecord(),
      staffRows: [],
      colZHeader: '',
    };
  }

  const cols = detectMonthlySheetColumns(matrix);
  const staffRows: AnnualStaffMonthRecord[] = [];
  let explicitTotalRow: AnnualStaffMonthRecord | null = null;
  let hasAnyColZData = false;

  const readCell = (row: unknown[], idx: number): unknown => {
    if (idx < 0 || idx >= row.length) return '';
    return row[idx];
  };

  for (let r = cols.dataStartRowIdx; r < matrix.length; r++) {
    const row = matrix[r];
    if (!Array.isArray(row) || row.length === 0) continue;

    const rawName = String(readCell(row, cols.namaStaf) ?? '').trim();
    const rawTeam = String(readCell(row, cols.team) ?? '').trim();

    // Cek apakah ini baris summary/total (bisa di kolom namaStaf atau kolom 0/1)
    const col0Text = String(row[0] ?? '').trim();
    const col1Text = String(row[1] ?? '').trim();
    const isTotal =
      isSummaryRow(rawName) ||
      isSummaryRow(col0Text) ||
      (rawName === '' && isSummaryRow(col1Text));

    if (!isTotal && isNonStaffNoteRow(rawName)) {
      continue;
    }

    const parBaru = safeParseNumber(readCell(row, cols.parBaru));
    const osBerkurang = safeParseNumber(readCell(row, cols.osBerkurang));
    const parSelesai = safeParseNumber(readCell(row, cols.parSelesai));
    const osPerubahan = safeParseNumber(readCell(row, cols.osPerubahan));
    const nonUmum = safeParseNumber(readCell(row, cols.nonUmum));
    const tpk = safeParseNumber(readCell(row, cols.tpk));
    const osPokokTpk = safeParseNumber(readCell(row, cols.osPokokTpk));
    const netAnggota = safeParseNumber(readCell(row, cols.netAnggota));
    const jumlahMonitoring = safeParseNumber(
      readCell(row, cols.jumlahMonitoring)
    );
    const transPar = safeParseNumber(readCell(row, cols.transPar));
    const totalPoin = safeParseNumber(readCell(row, cols.totalPoin));
    const targetPar = safeParseNumber(readCell(row, cols.targetPar));
    const osPar = safeParseNumber(readCell(row, cols.osPar));
    const disburse =
      cols.disburse >= 0 ? safeParseNumber(readCell(row, cols.disburse)) : 0;
    let klien = safeParseNumber(readCell(row, cols.klien));
    if (klien === 0 && cols.altKlien >= 0) {
      const altKl = safeParseNumber(readCell(row, cols.altKlien));
      if (altKl > 0) klien = altKl;
    }

    // Outstanding: gunakan kolom terdeteksi berbasis header; jika 0, cek kolom Outstanding cadangan (bila ada)
    let outstanding = safeParseNumber(readCell(row, cols.outstanding));
    if (outstanding === 0 && cols.altOutstanding >= 0) {
      const altOs = safeParseNumber(readCell(row, cols.altOutstanding));
      if (altOs > 0) outstanding = altOs;
    }

    const pctOsPar = safeParsePercent(
      readCell(row, cols.pctOsPar),
      osPar,
      outstanding
    );

    // Kolom Z (index 25): pertahankan nilai angka atau teks bila terisi
    let colZValue: number | string | null = null;
    if (cols.colZ >= 0 && cols.colZ < row.length) {
      const rawZ = row[cols.colZ];
      if (rawZ !== null && rawZ !== undefined && rawZ !== '' && !isExcelErrorString(rawZ)) {
        if (typeof rawZ === 'number' && Number.isFinite(rawZ)) {
          colZValue = rawZ;
          if (Math.abs(rawZ) > 0) hasAnyColZData = true;
        } else {
          const zStr = String(rawZ).trim();
          if (zStr && zStr !== '-' && zStr !== '--') {
            const zNum = parseNumericValue(zStr);
            if (Number.isFinite(zNum) && /[\d]/.test(zStr) && !/[a-zA-Z]{2,}/.test(zStr)) {
              colZValue = zNum;
              if (Math.abs(zNum) > 0) hasAnyColZData = true;
            } else {
              colZValue = zStr.slice(0, 80);
              hasAnyColZData = true;
            }
          }
        }
      }
    }

    const rec: AnnualStaffMonthRecord = {
      staffName: isTotal ? 'TOTAL CABANG' : rawName,
      normalizedName: isTotal ? 'TOTAL CABANG' : normalizeStaffName(rawName),
      team: isTotal ? '' : rawTeam,
      parBaru,
      osBerkurang,
      parSelesai,
      osPerubahan,
      nonUmum,
      tpk,
      osPokokTpk,
      netAnggota,
      jumlahMonitoring,
      transPar,
      totalPoin,
      pctOsPar,
      targetPar,
      osPar,
      disburse,
      outstanding,
      klien,
      colZValue,
    };

    if (!recordHasMeaningfulMetric(rec)) {
      continue;
    }

    if (isTotal) {
      // Ambil baris total yang paling lengkap jika ada lebih dari satu
      if (!explicitTotalRow || rec.outstanding >= explicitTotalRow.outstanding) {
        explicitTotalRow = rec;
      }
    } else {
      // Gabungkan jika nama staf muncul duplikat (jarang, tapi aman)
      const existingIdx = staffRows.findIndex(
        (s) => s.normalizedName === rec.normalizedName && rec.normalizedName !== ''
      );
      if (existingIdx >= 0) {
        const cur = staffRows[existingIdx];
        const mergedOs = cur.outstanding + rec.outstanding;
        const mergedOsPar = cur.osPar + rec.osPar;
        staffRows[existingIdx] = {
          ...cur,
          parBaru: cur.parBaru + rec.parBaru,
          osBerkurang: cur.osBerkurang + rec.osBerkurang,
          parSelesai: cur.parSelesai + rec.parSelesai,
          osPerubahan: cur.osPerubahan + rec.osPerubahan,
          nonUmum: cur.nonUmum + rec.nonUmum,
          tpk: cur.tpk + rec.tpk,
          osPokokTpk: cur.osPokokTpk + rec.osPokokTpk,
          netAnggota: cur.netAnggota + rec.netAnggota,
          jumlahMonitoring: cur.jumlahMonitoring + rec.jumlahMonitoring,
          transPar: cur.transPar + rec.transPar,
          totalPoin: cur.totalPoin + rec.totalPoin,
          targetPar: cur.targetPar + rec.targetPar,
          osPar: mergedOsPar,
          disburse: cur.disburse + rec.disburse,
          outstanding: mergedOs,
          klien: cur.klien + rec.klien,
          pctOsPar: computeValidParPercent(
            mergedOsPar,
            mergedOs,
            cur.pctOsPar || rec.pctOsPar
          ),
          colZValue:
            typeof cur.colZValue === 'number' && typeof rec.colZValue === 'number'
              ? cur.colZValue + rec.colZValue
              : cur.colZValue ?? rec.colZValue,
        };
      } else {
        staffRows.push(rec);
      }
    }
  }

  // Hitung total cabang: jumlahkan baris staf bila tersedia, dan perkaya dengan explicitTotalRow bila ada kolom yang hanya terisi di baris total
  const summed = createEmptyStaffMonthRecord('TOTAL CABANG', '');
  let numericColZSum = 0;
  let hasNumericColZ = false;
  for (const s of staffRows) {
    summed.parBaru += s.parBaru;
    summed.osBerkurang += s.osBerkurang;
    summed.parSelesai += s.parSelesai;
    summed.osPerubahan += s.osPerubahan;
    summed.nonUmum += s.nonUmum;
    summed.tpk += s.tpk;
    summed.osPokokTpk += s.osPokokTpk;
    summed.netAnggota += s.netAnggota;
    summed.jumlahMonitoring += s.jumlahMonitoring;
    summed.transPar += s.transPar;
    summed.totalPoin += s.totalPoin;
    summed.targetPar += s.targetPar;
    summed.osPar += s.osPar;
    summed.disburse += s.disburse;
    summed.outstanding += s.outstanding;
    summed.klien += s.klien;
    if (typeof s.colZValue === 'number' && Number.isFinite(s.colZValue)) {
      numericColZSum += s.colZValue;
      hasNumericColZ = true;
    }
  }
  if (hasNumericColZ) {
    summed.colZValue = Number(numericColZSum.toFixed(2));
  }
  if (summed.outstanding > 0) {
    summed.pctOsPar = computeValidParPercent(summed.osPar, summed.outstanding);
  } else if (staffRows.length > 0) {
    const pctRows = staffRows.filter((s) => s.pctOsPar > 0 && s.pctOsPar <= 100);
    if (pctRows.length > 0) {
      summed.pctOsPar = computeValidParPercent(
        summed.osPar,
        0,
        pctRows.reduce((acc, s) => acc + s.pctOsPar, 0) / pctRows.length
      );
    }
  }

  let branchTotal: AnnualStaffMonthRecord;
  if (staffRows.length === 0 && explicitTotalRow) {
    branchTotal = explicitTotalRow;
  } else if (staffRows.length > 0 && explicitTotalRow) {
    branchTotal = {
      ...summed,
      disburse: summed.disburse || explicitTotalRow.disburse,
      outstanding: summed.outstanding || explicitTotalRow.outstanding,
      osPar: summed.osPar || explicitTotalRow.osPar,
      osPokokTpk: summed.osPokokTpk || explicitTotalRow.osPokokTpk,
      tpk: summed.tpk || explicitTotalRow.tpk,
      klien: summed.klien || explicitTotalRow.klien,
      colZValue:
        explicitTotalRow.colZValue !== null
          ? explicitTotalRow.colZValue
          : summed.colZValue,
    };
    branchTotal.pctOsPar = computeValidParPercent(
      branchTotal.osPar,
      branchTotal.outstanding,
      explicitTotalRow.pctOsPar > 0 ? explicitTotalRow.pctOsPar : summed.pctOsPar
    );
  } else {
    branchTotal = summed;
  }

  const hasData =
    staffRows.length > 0 ||
    (explicitTotalRow !== null && recordHasMeaningfulMetric(explicitTotalRow));

  return {
    monthKey: meta.key,
    monthIndex: meta.index,
    monthLabel: meta.label,
    shortLabel: meta.shortLabel,
    sheetName,
    hasData,
    staffCount: staffRows.length,
    branchTotal,
    staffRows,
    colZHeader: hasAnyColZData
      ? cols.colZHeader || 'Kolom Z'
      : '',
  };
}

function parseUniformRowMetrics(
  row: unknown[],
  cols: DetectedColumns,
  label: string,
  team: string
): { rec: AnnualStaffMonthRecord; hasColZ: boolean } {
  const readCell = (idx: number): unknown => {
    if (idx < 0 || idx >= row.length) return '';
    return row[idx];
  };

  const parBaru = safeParseNumber(readCell(cols.parBaru));
  const osBerkurang = safeParseNumber(readCell(cols.osBerkurang));
  const parSelesai = safeParseNumber(readCell(cols.parSelesai));
  const osPerubahan = safeParseNumber(readCell(cols.osPerubahan));
  const nonUmum = safeParseNumber(readCell(cols.nonUmum));
  const tpk = safeParseNumber(readCell(cols.tpk));
  const osPokokTpk = safeParseNumber(readCell(cols.osPokokTpk));
  const netAnggota = safeParseNumber(readCell(cols.netAnggota));
  const jumlahMonitoring = safeParseNumber(readCell(cols.jumlahMonitoring));
  const transPar = safeParseNumber(readCell(cols.transPar));
  const totalPoin = safeParseNumber(readCell(cols.totalPoin));
  const targetPar = safeParseNumber(readCell(cols.targetPar));
  const osPar = safeParseNumber(readCell(cols.osPar));
  const disburse =
    cols.disburse >= 0 ? safeParseNumber(readCell(cols.disburse)) : 0;
  let klien = safeParseNumber(readCell(cols.klien));
  if (klien === 0 && cols.altKlien >= 0) {
    const altKl = safeParseNumber(readCell(cols.altKlien));
    if (altKl > 0) klien = altKl;
  }

  let outstanding = safeParseNumber(readCell(cols.outstanding));
  if (outstanding === 0 && cols.altOutstanding >= 0) {
    const altOs = safeParseNumber(readCell(cols.altOutstanding));
    if (altOs > 0) outstanding = altOs;
  }

  const pctOsPar = safeParsePercent(
    readCell(cols.pctOsPar),
    osPar,
    outstanding
  );

  let colZValue: number | string | null = null;
  let hasColZ = false;
  if (cols.colZ >= 0 && cols.colZ < row.length) {
    const rawZ = row[cols.colZ];
    if (
      rawZ !== null &&
      rawZ !== undefined &&
      rawZ !== '' &&
      !isExcelErrorString(rawZ)
    ) {
      if (typeof rawZ === 'number' && Number.isFinite(rawZ)) {
        colZValue = rawZ;
        if (Math.abs(rawZ) > 0) hasColZ = true;
      } else {
        const zStr = String(rawZ).trim();
        if (zStr && zStr !== '-' && zStr !== '--') {
          const zNum = parseNumericValue(zStr);
          if (
            Number.isFinite(zNum) &&
            /[\d]/.test(zStr) &&
            !/[a-zA-Z]{2,}/.test(zStr)
          ) {
            colZValue = zNum;
            if (Math.abs(zNum) > 0) hasColZ = true;
          } else {
            colZValue = zStr.slice(0, 80);
            hasColZ = true;
          }
        }
      }
    }
  }

  return {
    rec: {
      staffName: label,
      normalizedName: normalizeStaffName(label),
      team,
      parBaru,
      osBerkurang,
      parSelesai,
      osPerubahan,
      nonUmum,
      tpk,
      osPokokTpk,
      netAnggota,
      jumlahMonitoring,
      transPar,
      totalPoin,
      pctOsPar,
      targetPar,
      osPar,
      disburse,
      outstanding,
      klien,
      colZValue,
    },
    hasColZ,
  };
}

function parseRekapBulananWorksheet(
  ws: XLSX.WorkSheet
): Map<
  AnnualMonthKey,
  { rec: AnnualStaffMonthRecord; colZHeader: string; hasMetrics: boolean }
> {
  const result = new Map<
    AnnualMonthKey,
    { rec: AnnualStaffMonthRecord; colZHeader: string; hasMetrics: boolean }
  >();
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
    header: 1,
    defval: '',
    raw: true,
  });
  if (!Array.isArray(matrix) || matrix.length === 0) return result;

  const cols = detectMonthlySheetColumns(matrix, 'REKAP');

  for (let r = cols.dataStartRowIdx; r < matrix.length; r++) {
    const row = matrix[r];
    if (!Array.isArray(row) || row.length === 0) continue;

    // Utamakan kolom BULAN terdeteksi dari header (baris 3, data mulai baris 4), fallback ke kolom A (0) atau B (1)
    const monthMeta =
      (cols.bulan >= 0 && cols.bulan < row.length
        ? matchMonthLabelValue(row[cols.bulan])
        : null) ||
      matchMonthLabelValue(row[0]) ||
      matchMonthLabelValue(row[1]);
    if (!monthMeta) continue;

    const { rec, hasColZ } = parseUniformRowMetrics(
      row,
      cols,
      'TOTAL CABANG',
      ''
    );

    const hasMetrics = recordHasMeaningfulMetric(rec);
    // Simpan baris bulan meski hasil formula masih 0/kosong agar fallback lintas sheet JANUARI–DESEMBER dapat melengkapinya
    result.set(monthMeta.key, {
      rec,
      colZHeader: hasColZ ? cols.colZHeader || 'Kolom Z' : '',
      hasMetrics,
    });
  }

  return result;
}

interface ParsedRekapStafSummaryItem {
  rec: AnnualStaffMonthRecord;
  lastMonthKey?: AnnualMonthKey;
}

interface ParsedRekapStafTableEntry {
  rowIndex: number;
  normalizedName: string;
  lastMonthKey?: AnnualMonthKey;
  cols: (string | number)[];
}

interface ParsedRekapStafResult {
  summaryItems: ParsedRekapStafSummaryItem[];
  summaryRows: AnnualStaffMonthRecord[];
  perMonthByKey: Map<AnnualMonthKey, AnnualStaffMonthRecord[]>;
  tableHeaders: string[];
  tableHeaderRow: number;
  tableRows: ParsedRekapStafTableEntry[];
  tableColMap?: DetectedColumns;
}

function cleanRekapTableCell(val: unknown): string | number {
  if (val === null || val === undefined || isExcelErrorString(val)) return '';
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : '';
  }
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    const d = String(val.getDate()).padStart(2, '0');
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const y = val.getFullYear();
    return `${d}/${m}/${y}`;
  }
  const s = String(val)
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return s;
}

function isDuplicateRekapStafHeaderRow(
  row: unknown[],
  tableHeaders: string[],
  staffColIdx: number
): boolean {
  const staffText = String(row[staffColIdx] ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (
    staffText === 'NAMA STAF' ||
    staffText === 'NAMA' ||
    staffText === 'NAMA STAF LAPANG' ||
    staffText === 'STAF' ||
    staffText === 'STAF LAPANG' ||
    staffText === 'OFFICER' ||
    staffText === 'OFFICER NAME' ||
    staffText === 'NO' ||
    staffText === 'NO.' ||
    staffText === 'BULAN' ||
    staffText === 'PERIODE'
  ) {
    return true;
  }

  let exactMatches = 0;
  let compared = 0;
  for (let c = 0; c < tableHeaders.length; c++) {
    const h = tableHeaders[c].trim().toUpperCase();
    if (!h) continue;
    const cell = String(row[c] ?? '')
      .replace(/[\r\n]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .toUpperCase();
    if (!cell) continue;
    compared++;
    if (cell === h) exactMatches++;
  }
  return exactMatches >= 3 || (compared >= 2 && exactMatches === compared);
}

function isRekapStafBottomSummaryRow(row: unknown[], staffColIdx: number): boolean {
  const candidates = [row[staffColIdx], row[0], row[1]];
  for (const raw of candidates) {
    const text = String(raw ?? '')
      .replace(/[\r\n]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    if (!text) continue;
    const upper = text.toUpperCase();
    if (
      isSummaryRow(upper) ||
      isNonStaffNoteRow(upper) ||
      upper === 'REKAP' ||
      upper === 'REKAPITULASI' ||
      upper === 'TOTAL CABANG' ||
      upper === 'CABANG' ||
      upper.startsWith('TOTAL ') ||
      upper.startsWith('SUBTOTAL ') ||
      upper.startsWith('SUB TOTAL ') ||
      upper.startsWith('GRAND TOTAL') ||
      upper.startsWith('JUMLAH ') ||
      upper.startsWith('RATA-RATA') ||
      upper.startsWith('RATA RATA')
    ) {
      return true;
    }
  }
  return false;
}

function parseRekapStafWorksheet(ws: XLSX.WorkSheet): ParsedRekapStafResult {
  const summaryItems: ParsedRekapStafSummaryItem[] = [];
  const perMonthByKey = new Map<AnnualMonthKey, AnnualStaffMonthRecord[]>();
  const tableRows: ParsedRekapStafTableEntry[] = [];

  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
    header: 1,
    defval: '',
    raw: true,
  });
  if (!Array.isArray(matrix) || matrix.length === 0) {
    return {
      summaryItems,
      summaryRows: [],
      perMonthByKey,
      tableHeaders: [],
      tableHeaderRow: 2,
      tableRows,
    };
  }

  const cols = detectMonthlySheetColumns(matrix, 'REKAP_STAF');
  // Kolom AA (index 26) untuk penanda bulan terakhir pada REKAP STAF
  const lastMonthColIdx = cols.bulanTerakhir >= 0 ? cols.bulanTerakhir : 26;

  // Tetapkan baris ke-2 (index 1) sebagai baris header utama REKAP STAF;
  // fallback ke baris header terdeteksi hanya bila baris ke-2 benar-benar kosong.
  const row2Raw = Array.isArray(matrix[1]) ? matrix[1] : [];
  const row2Cleaned = row2Raw.map((cell) => {
    const v = cleanRekapTableCell(cell);
    return typeof v === 'number' ? String(v) : v;
  });
  const row2FilledCount = row2Cleaned.filter((h) => h.trim() !== '').length;
  const headerIdx =
    row2FilledCount >= 2 ? 1 : Math.max(0, Math.min(cols.headerRowIdx, matrix.length - 1));
  const tableHeaderRow = headerIdx + 1;
  const headerRawRow = Array.isArray(matrix[headerIdx]) ? matrix[headerIdx] : [];
  const rawHeaders = headerRawRow.map((cell) => {
    const v = cleanRekapTableCell(cell);
    return typeof v === 'number' ? String(v) : v;
  });

  let lastNonEmptyHeaderCol = rawHeaders.length - 1;
  while (lastNonEmptyHeaderCol >= 0 && !rawHeaders[lastNonEmptyHeaderCol].trim()) {
    lastNonEmptyHeaderCol--;
  }
  const tableHeaders =
    lastNonEmptyHeaderCol >= 0
      ? rawHeaders.slice(0, lastNonEmptyHeaderCol + 1)
      : [];

  // Tentukan indeks kolom nama staf dari header baris ke-2 (fallback ke cols.namaStaf / kolom A)
  let tableStaffColIdx = cols.namaStaf >= 0 ? cols.namaStaf : 0;
  if (tableHeaders.length > 0) {
    const headerStaffIdx = tableHeaders.findIndex((h) => {
      const u = h.toUpperCase();
      return (
        u === 'NAMA STAF' ||
        u === 'NAMA' ||
        u.includes('NAMA STAF') ||
        u.includes('OFFICER')
      );
    });
    if (headerStaffIdx >= 0) {
      tableStaffColIdx = headerStaffIdx;
    }
  }

  // Ekstrak baris data tabel mulai dari baris ke-3 (headerIdx + 1) dan seterusnya
  const tableColCount = Math.max(tableHeaders.length, 1);
  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const row = matrix[r];
    if (!Array.isArray(row) || row.length === 0) continue;

    const hasAnyValue = row.some(
      (cell) => cell !== '' && cell !== null && cell !== undefined && String(cell).trim() !== ''
    );
    if (!hasAnyValue) continue;

    if (isDuplicateRekapStafHeaderRow(row, tableHeaders, tableStaffColIdx)) {
      continue;
    }
    if (isRekapStafBottomSummaryRow(row, tableStaffColIdx)) {
      continue;
    }

    const staffNameVal = String(cleanRekapTableCell(row[tableStaffColIdx]) || '').trim();
    if (!staffNameVal) continue;
    if (matchMonthLabelValue(staffNameVal)) continue;

    const cleanedCols: (string | number)[] = [];
    for (let c = 0; c < tableColCount; c++) {
      cleanedCols.push(cleanRekapTableCell(row[c]));
    }

    const rowLastMonth =
      lastMonthColIdx >= 0 && lastMonthColIdx < row.length
        ? extractMonthFromAnyCell(row[lastMonthColIdx], true, true)
        : null;

    tableRows.push({
      rowIndex: r + 1,
      normalizedName: normalizeStaffName(staffNameVal),
      lastMonthKey: rowLastMonth?.key,
      cols: cleanedCols,
    });
  }

  for (let r = cols.dataStartRowIdx; r < matrix.length; r++) {
    const row = matrix[r];
    if (!Array.isArray(row) || row.length === 0) continue;

    const col0 = String(row[0] ?? '').trim();
    const col1 = String(row[1] ?? '').trim();
    const detectedMonthVal =
      cols.bulan >= 0 && cols.bulan < row.length
        ? matchMonthLabelValue(row[cols.bulan])
        : null;
    const detectedLastMonthVal =
      lastMonthColIdx >= 0 && lastMonthColIdx < row.length
        ? extractMonthFromAnyCell(row[lastMonthColIdx], true, true)
        : null;
    const detectedStaffVal =
      cols.namaStaf >= 0 && cols.namaStaf < row.length
        ? String(row[cols.namaStaf] ?? '').trim()
        : '';
    const detectedTeamVal =
      cols.team >= 0 && cols.team < row.length
        ? String(row[cols.team] ?? '').trim()
        : '';

    const monthInCol0 = matchMonthLabelValue(col0);
    const monthInCol1 = matchMonthLabelValue(col1);

    let staffName = '';
    let team = '';
    let rowMonth: AnnualMonthMeta | null = null;

    if (
      detectedStaffVal &&
      !isSummaryRow(detectedStaffVal) &&
      !isNonStaffNoteRow(detectedStaffVal) &&
      !matchMonthLabelValue(detectedStaffVal)
    ) {
      // Utamakan kolom NAMA STAF & BULAN hasil deteksi header (aman terhadap sisipan kolom B)
      staffName = detectedStaffVal;
      rowMonth =
        detectedMonthVal ||
        (cols.namaStaf !== 0 ? monthInCol0 : null) ||
        (cols.namaStaf !== 1 ? monthInCol1 : null);
      team =
        detectedTeamVal && !matchMonthLabelValue(detectedTeamVal)
          ? detectedTeamVal
          : '';
    } else if (
      monthInCol0 &&
      col1 &&
      !isSummaryRow(col1) &&
      !isNonStaffNoteRow(col1)
    ) {
      rowMonth = monthInCol0;
      staffName = col1;
    } else if (
      monthInCol1 &&
      col0 &&
      !isSummaryRow(col0) &&
      !isNonStaffNoteRow(col0)
    ) {
      rowMonth = monthInCol1;
      staffName = col0;
    } else {
      const rawName = detectedStaffVal || col0;
      if (!rawName || isSummaryRow(rawName) || isNonStaffNoteRow(rawName)) {
        continue;
      }
      staffName = rawName;
      team = detectedTeamVal || (cols.namaStaf === 0 ? col1 : '');
    }

    const { rec } = parseUniformRowMetrics(row, cols, staffName, team);
    rec.rekapStafOsPerubahan = rec.osPerubahan;

    if (rowMonth) {
      if (!recordHasMeaningfulMetric(rec)) continue;
      const list = perMonthByKey.get(rowMonth.key) || [];
      list.push(rec);
      perMonthByKey.set(rowMonth.key, list);
    } else {
      // Simpan baris staf meski formula belum terhitung (0/kosong) agar bisa dilengkapi dari sheet JANUARI–DESEMBER
      const existingIdx = summaryItems.findIndex(
        (item) =>
          item.rec.normalizedName === rec.normalizedName &&
          rec.normalizedName !== ''
      );
      if (existingIdx >= 0) {
        const cur = summaryItems[existingIdx].rec;
        const mergedOs = cur.outstanding + rec.outstanding;
        const mergedOsPar = cur.osPar + rec.osPar;
        const mergedOsPerubahan = cur.osPerubahan + rec.osPerubahan;
        summaryItems[existingIdx] = {
          lastMonthKey:
            detectedLastMonthVal?.key || summaryItems[existingIdx].lastMonthKey,
          rec: {
            ...cur,
            parBaru: cur.parBaru + rec.parBaru,
            osBerkurang: cur.osBerkurang + rec.osBerkurang,
            parSelesai: cur.parSelesai + rec.parSelesai,
            osPerubahan: mergedOsPerubahan,
            rekapStafOsPerubahan: mergedOsPerubahan,
            nonUmum: cur.nonUmum + rec.nonUmum,
            tpk: cur.tpk + rec.tpk,
            osPokokTpk: cur.osPokokTpk + rec.osPokokTpk,
            netAnggota: cur.netAnggota + rec.netAnggota,
            jumlahMonitoring: cur.jumlahMonitoring + rec.jumlahMonitoring,
            transPar: cur.transPar + rec.transPar,
            totalPoin: cur.totalPoin + rec.totalPoin,
            targetPar: cur.targetPar + rec.targetPar,
            osPar: mergedOsPar,
            disburse: cur.disburse + rec.disburse,
            outstanding: mergedOs,
            klien: cur.klien + rec.klien,
            pctOsPar: computeValidParPercent(
              mergedOsPar,
              mergedOs,
              cur.pctOsPar || rec.pctOsPar
            ),
          },
        };
      } else {
        summaryItems.push({
          rec,
          lastMonthKey: detectedLastMonthVal?.key,
        });
      }
    }
  }

  return {
    summaryItems,
    summaryRows: summaryItems
      .map((item) => item.rec)
      .filter(recordHasMeaningfulMetric),
    perMonthByKey,
    tableHeaders,
    tableHeaderRow,
    tableRows,
    tableColMap: cols,
  };
}

type DelinquencyMovementKind = 'NAIK_PAR' | 'TURUN_PAR' | 'OS_BERKURANG';

const DELINQ_COL_Q_PERUBAHAN = 16; // Kolom Q (0-based index 16) - Perubahan Delinkuensi
const DELINQ_COL_AI_NOMINAL = 34; // Kolom AI (0-based index 34) - Nilai Nominal / Outstanding
const DELINQ_COL_AJ_KETERANGAN = 35; // Kolom AJ (0-based index 35) - NAIK PAR / TURUN PAR / OS BERKURANG
const DELINQ_COL_AM_NAMA_STAF = 38; // Kolom AM (0-based index 38) - Nama Staf

function classifyDelinquencyMovement(
  raw: unknown
): DelinquencyMovementKind | null {
  if (raw === null || raw === undefined || isExcelErrorString(raw)) return null;
  const norm = String(raw)
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!norm) return null;

  // Abaikan teks header atau label umum
  if (
    norm === 'KETERANGAN' ||
    norm === 'STATUS' ||
    norm === 'PERUBAHAN' ||
    norm === 'JENIS PERUBAHAN' ||
    norm === 'PERUBAHAN DELINKUENSI' ||
    norm === 'TOTAL' ||
    norm === 'JUMLAH' ||
    norm === 'TETAP' ||
    norm === 'TIDAK BERUBAH'
  ) {
    return null;
  }

  // 1. OUTSTANDING BERKURANG / OS BERKURANG
  if (
    norm.includes('OUTSTANDING BERKURANG') ||
    norm.includes('OS BERKURANG') ||
    norm.includes('OUTSTANDING TURUN') ||
    norm.includes('OS TURUN') ||
    norm.includes('PENGURANGAN OS') ||
    norm === 'BERKURANG' ||
    (norm.includes('BERKURANG') && !norm.includes('NAIK'))
  ) {
    return 'OS_BERKURANG';
  }

  // 2. NAIK PAR
  if (
    norm.includes('NAIK PAR') ||
    norm.includes('PAR NAIK') ||
    norm.includes('PAR BARU') ||
    norm.includes('BARU PAR') ||
    norm.includes('MASUK PAR') ||
    norm.includes('TAMBAH PAR') ||
    norm === 'NAIK' ||
    (norm.includes('NAIK') && !norm.includes('TURUN'))
  ) {
    return 'NAIK_PAR';
  }

  // 3. TURUN PAR
  if (
    norm.includes('TURUN PAR') ||
    norm.includes('PAR TURUN') ||
    norm.includes('PAR SELESAI') ||
    norm.includes('SELESAI PAR') ||
    norm.includes('KELUAR PAR') ||
    norm.includes('LUNAS PAR') ||
    norm === 'TURUN' ||
    norm === 'SELESAI'
  ) {
    return 'TURUN_PAR';
  }

  return null;
}

function extractMonthFromAnyCell(
  raw: unknown,
  allowNumericMonth = false,
  allowExcelSerialDate = true
): AnnualMonthMeta | null {
  if (raw === null || raw === undefined || raw === '' || isExcelErrorString(raw)) {
    return null;
  }

  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const mIdx = raw.getMonth();
    return ANNUAL_MONTH_LIST[mIdx] || null;
  }

  if (typeof raw === 'number' && Number.isFinite(raw)) {
    if (allowNumericMonth && Number.isInteger(raw) && raw >= 1 && raw <= 12) {
      return ANNUAL_MONTH_LIST[raw - 1] || null;
    }
    if (allowExcelSerialDate && raw >= 35000 && raw <= 70000) {
      const utcMs = Math.round((raw - 25569) * 86400 * 1000);
      const dt = new Date(utcMs);
      if (!Number.isNaN(dt.getTime())) {
        return ANNUAL_MONTH_LIST[dt.getUTCMonth()] || null;
      }
    }
    return null;
  }

  const str = String(raw).trim();
  if (!str) return null;

  // Cek nama bulan (JANUARI..DESEMBER, JAN..DES, "15 Des 2025", "DES 2025", dll.)
  const byName = matchMonthLabelValue(str);
  if (byName) return byName;

  // Angka bulan 1..12 khusus bila kolom memang kolom BULAN
  if (allowNumericMonth && /^(0?[1-9]|1[0-2])$/.test(str)) {
    return ANNUAL_MONTH_LIST[Number(str) - 1] || null;
  }

  // ISO format: YYYY-MM-DD atau YYYY/MM/DD atau YYYY-MM
  const isoMatch = str.match(/^(20\d{2})[-/](\d{1,2})(?:[-/](\d{1,2}))?/);
  if (isoMatch) {
    const mNum = Number(isoMatch[2]);
    if (mNum >= 1 && mNum <= 12) {
      return ANNUAL_MONTH_LIST[mNum - 1] || null;
    }
  }

  // Format Indonesia DD/MM/YYYY atau DD-MM-YYYY
  const dmyMatch = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](20\d{2}|\d{2})$/);
  if (dmyMatch) {
    const p1 = Number(dmyMatch[1]);
    const p2 = Number(dmyMatch[2]);
    if (p2 >= 1 && p2 <= 12) {
      return ANNUAL_MONTH_LIST[p2 - 1] || null;
    }
    if (p1 >= 1 && p1 <= 12) {
      return ANNUAL_MONTH_LIST[p1 - 1] || null;
    }
  }

  // Format MM/YYYY atau MM-YYYY
  const myMatch = str.match(/^(\d{1,2})[-/](20\d{2})$/);
  if (myMatch) {
    const mNum = Number(myMatch[1]);
    if (mNum >= 1 && mNum <= 12) {
      return ANNUAL_MONTH_LIST[mNum - 1] || null;
    }
  }

  return null;
}

function addToDelinquencyBucket(
  bucket: AnnualDelinquencyBucket,
  kind: DelinquencyMovementKind,
  nominal: number
): void {
  const absNom = Number.isFinite(nominal) ? Math.abs(nominal) : 0;
  if (kind === 'NAIK_PAR') {
    bucket.naikParCount += 1;
    bucket.naikParOs += absNom;
  } else if (kind === 'TURUN_PAR') {
    bucket.turunParCount += 1;
    bucket.turunParOs += absNom;
  } else {
    bucket.osBerkurangCount += 1;
    bucket.osBerkurangOs += absNom;
  }
}

function parseDelinquencyChangesWorksheet(
  ws: XLSX.WorkSheet,
  sheetName: string
): AnnualDelinquencySummary | undefined {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
    header: 1,
    defval: '',
    raw: true,
  });
  if (!Array.isArray(matrix) || matrix.length === 0) return undefined;

  // Tentukan maxCol & kumpulkan header 5 baris teratas untuk deteksi kolom bulan/tanggal
  let maxCol = 40;
  const headerScanLimit = Math.min(matrix.length, 8);
  for (let r = 0; r < Math.min(matrix.length, 40); r++) {
    const row = matrix[r];
    if (Array.isArray(row) && row.length > maxCol) {
      maxCol = row.length;
    }
  }

  const colHeaders: string[] = Array.from({ length: maxCol }, () => '');
  for (let r = 0; r < headerScanLimit; r++) {
    const row = matrix[r] || [];
    // Hentikan penggabungan header bila baris sudah memiliki nilai pergerakan valid di kolom AJ
    if (classifyDelinquencyMovement(row[DELINQ_COL_AJ_KETERANGAN]) !== null) {
      break;
    }
    for (let c = 0; c < Math.min(row.length, maxCol); c++) {
      const h = normalizeHeaderCell(row[c]);
      if (h && !colHeaders[c].includes(h)) {
        colHeaders[c] = colHeaders[c] ? `${colHeaders[c]} ${h}` : h;
      }
    }
  }

  // Deteksi kolom Bulan / Tanggal pelaporan (hindari tanggal cair / jatuh tempo / tanggal lahir)
  const isExcludedDateHeader = (h: string) =>
    h.includes('CAIR') ||
    h.includes('DISBURSE') ||
    h.includes('LAHIR') ||
    h.includes('TEMPO') ||
    h.includes('MULAI') ||
    h.includes('AKHIR') ||
    h.includes('JOINT') ||
    h.includes('GABUNG');

  const isExplicitMonthHeader = (h: string) =>
    !isExcludedDateHeader(h) &&
    (h === 'BULAN' ||
      h === 'BLN' ||
      h === 'MONTH' ||
      h === 'PERIODE' ||
      h.includes('BULAN ') ||
      h.includes(' BULAN') ||
      h.includes('PERIODE'));

  const isReportDateHeader = (h: string) =>
    !isExcludedDateHeader(h) &&
    (h.includes('TANGGAL PERUBAHAN') ||
      h.includes('TGL PERUBAHAN') ||
      h.includes('TANGGAL LAPORAN') ||
      h.includes('TGL LAPORAN') ||
      h.includes('TANGGAL UPDATE') ||
      h.includes('TGL UPDATE') ||
      h.includes('TANGGAL REKAP') ||
      h.includes('TGL REKAP') ||
      h.includes('REPORT DATE') ||
      h === 'TANGGAL' ||
      h === 'TGL' ||
      h === 'DATE');

  // Kandidat kolom bulan/tanggal: prioritaskan sekitar AK..AP (36..43), kolom Q (16), & kolom A..C (0..2) serta seluruh kolom lain
  const nearbyCols = [36, 37, 39, 40, 41, 42, 43, DELINQ_COL_Q_PERUBAHAN, 0, 1, 2];
  let monthColIdx = -1;
  let monthColIsNumericMonth = false;

  // 1. Cek header BULAN / PERIODE di sekitar kolom AI..AP & Q dulu, lalu seluruh kolom
  for (const c of nearbyCols) {
    if (c < colHeaders.length && isExplicitMonthHeader(colHeaders[c])) {
      monthColIdx = c;
      monthColIsNumericMonth = true;
      break;
    }
  }
  if (monthColIdx < 0) {
    for (let c = 0; c < colHeaders.length; c++) {
      if (
        c === DELINQ_COL_AI_NOMINAL ||
        c === DELINQ_COL_AJ_KETERANGAN ||
        c === DELINQ_COL_AM_NAMA_STAF
      ) {
        continue;
      }
      if (isExplicitMonthHeader(colHeaders[c])) {
        monthColIdx = c;
        monthColIsNumericMonth = true;
        break;
      }
    }
  }

  // 2. Cek header TANGGAL PERUBAHAN / TANGGAL LAPORAN / TANGGAL
  if (monthColIdx < 0) {
    for (const c of nearbyCols) {
      if (c < colHeaders.length && isReportDateHeader(colHeaders[c])) {
        monthColIdx = c;
        break;
      }
    }
  }
  if (monthColIdx < 0) {
    for (let c = 0; c < colHeaders.length; c++) {
      if (
        c === DELINQ_COL_AI_NOMINAL ||
        c === DELINQ_COL_AJ_KETERANGAN ||
        c === DELINQ_COL_AM_NAMA_STAF
      ) {
        continue;
      }
      if (isReportDateHeader(colHeaders[c])) {
        monthColIdx = c;
        break;
      }
    }
  }

  // 3. Fallback scan nilai: cari kolom di sekitar AK..AP, Q (16), atau A..E yang berisi nama bulan / tanggal pada baris data
  if (monthColIdx < 0) {
    const candidateCols = [
      DELINQ_COL_Q_PERUBAHAN,
      36,
      37,
      39,
      40,
      41,
      42,
      0,
      1,
      2,
      3,
      4,
    ];
    let bestCol = -1;
    let bestScore = 0;
    for (const c of candidateCols) {
      if (c < colHeaders.length && isExcludedDateHeader(colHeaders[c])) {
        continue;
      }
      let score = 0;
      let checked = 0;
      for (let r = 0; r < matrix.length && checked < 60; r++) {
        const row = matrix[r];
        if (!Array.isArray(row)) continue;
        if (
          classifyDelinquencyMovement(row[DELINQ_COL_AJ_KETERANGAN]) === null &&
          classifyDelinquencyMovement(row[DELINQ_COL_Q_PERUBAHAN]) === null
        ) {
          continue;
        }
        checked += 1;
        const cell = row[c];
        if (matchMonthLabelValue(cell)) {
          score += 3;
        } else if (extractMonthFromAnyCell(cell, false, false)) {
          score += 1;
        }
      }
      if (score > bestScore) {
        bestScore = score;
        bestCol = c;
      }
    }
    if (bestCol >= 0 && bestScore > 0) {
      monthColIdx = bestCol;
    }
  }

  // Kolom default standar sheet PERUBAHAN DELINKUENSI: AJ (35), AI (34), AM (38), Q (16)
  // Jika kolom AJ & Q tidak mengandung baris pergerakan (mis. akibat sisipan kolom), deteksi otomatis kolom keterangan, nominal, dan nama staf.
  let keteranganCol = DELINQ_COL_AJ_KETERANGAN;
  let nominalCol = DELINQ_COL_AI_NOMINAL;
  let staffCol = DELINQ_COL_AM_NAMA_STAF;

  let defaultMovementHits = 0;
  for (let r = 0; r < Math.min(matrix.length, 150); r++) {
    const row = matrix[r];
    if (!Array.isArray(row)) continue;
    if (
      classifyDelinquencyMovement(row[DELINQ_COL_AJ_KETERANGAN]) !== null ||
      classifyDelinquencyMovement(row[DELINQ_COL_Q_PERUBAHAN]) !== null
    ) {
      defaultMovementHits += 1;
    }
  }

  if (defaultMovementHits === 0) {
    let bestKetCol = -1;
    let bestKetHits = 0;
    for (let c = 0; c < maxCol; c++) {
      let hits = 0;
      for (let r = 0; r < Math.min(matrix.length, 150); r++) {
        const row = matrix[r];
        if (!Array.isArray(row) || c >= row.length) continue;
        if (classifyDelinquencyMovement(row[c]) !== null) hits += 1;
      }
      if (hits > bestKetHits) {
        bestKetHits = hits;
        bestKetCol = c;
      }
    }
    if (bestKetCol >= 0 && bestKetHits > 0) {
      const shift = bestKetCol - DELINQ_COL_AJ_KETERANGAN;
      keteranganCol = bestKetCol;
      nominalCol = bestKetCol > 0 ? bestKetCol - 1 : DELINQ_COL_AI_NOMINAL;
      const shiftedStaff = DELINQ_COL_AM_NAMA_STAF + shift;
      const headerStaffIdx = colHeaders.findIndex(
        (h) =>
          h === 'NAMA STAF' ||
          h === 'NAMA FO' ||
          h === 'STAF' ||
          h === 'FO' ||
          h.includes('NAMA STAF') ||
          h.includes('NAMA FO') ||
          h.includes('OFFICER')
      );
      staffCol =
        headerStaffIdx >= 0
          ? headerStaffIdx
          : shiftedStaff >= 0 && shiftedStaff < maxCol
          ? shiftedStaff
          : DELINQ_COL_AM_NAMA_STAF;
    }
  }

  const overallTotal = createEmptyDelinquencyBucket();
  const overallStaffMap = new Map<string, AnnualDelinquencyStaffBucket>();
  const monthMap = new Map<
    AnnualMonthKey,
    {
      branchTotal: AnnualDelinquencyBucket;
      staffMap: Map<string, AnnualDelinquencyStaffBucket>;
    }
  >();

  let totalMatchedRows = 0;
  let monthMappedRows = 0;
  let currentSectionMonth: AnnualMonthMeta | null = null;

  const ensureStaffBucket = (
    map: Map<string, AnnualDelinquencyStaffBucket>,
    staffName: string
  ): AnnualDelinquencyStaffBucket | null => {
    const cleanName = staffName.trim();
    if (!cleanName || isSummaryRow(cleanName) || isNonStaffNoteRow(cleanName)) {
      return null;
    }
    const norm = normalizeStaffName(cleanName);
    if (!norm) return null;
    let existing = map.get(norm);
    if (!existing) {
      existing = {
        staffName: cleanName,
        normalizedName: norm,
        ...createEmptyDelinquencyBucket(),
      };
      map.set(norm, existing);
    }
    return existing;
  };

  for (let r = 0; r < matrix.length; r++) {
    const row = matrix[r];
    if (!Array.isArray(row) || row.length === 0) continue;

    // Utamakan keterangan jenis pergerakan dari kolom AJ (35 / terdeteksi), fallback ke kolom Q (16) bila AJ kosong
    const movement =
      classifyDelinquencyMovement(row[keteranganCol]) ??
      classifyDelinquencyMovement(row[DELINQ_COL_Q_PERUBAHAN]);

    // Jika bukan baris pergerakan, cek apakah ini baris penanda blok bulan (mis. "BULAN DESEMBER")
    if (!movement) {
      const col0Month = extractMonthFromAnyCell(row[0], false, false);
      const col1Month = extractMonthFromAnyCell(row[1], false, false);
      const colQMonth = extractMonthFromAnyCell(
        row[DELINQ_COL_Q_PERUBAHAN],
        false,
        false
      );
      const marker = col0Month || col1Month || colQMonth;
      if (marker && !row[nominalCol]) {
        currentSectionMonth = marker;
      }
      continue;
    }

    // Hindari double-count baris TOTAL/GRAND TOTAL di bawah tabel
    const col0Text = String(row[0] ?? '').trim();
    const col1Text = String(row[1] ?? '').trim();
    const rawStaff = String(row[staffCol] ?? '').trim();
    if (
      isSummaryRow(col0Text) ||
      isSummaryRow(col1Text) ||
      isSummaryRow(rawStaff)
    ) {
      continue;
    }

    // Nominal utama dari kolom AI (34 / terdeteksi); jika AI kosong/0 dan kolom Q bukan kolom tanggal/bulan, pakai nilai numerik kolom Q (16)
    const aiNominal = Math.abs(safeParseNumber(row[nominalCol]));
    const qRaw = row[DELINQ_COL_Q_PERUBAHAN];
    const qIsDateOrMonth =
      monthColIdx === DELINQ_COL_Q_PERUBAHAN ||
      qRaw instanceof Date ||
      extractMonthFromAnyCell(qRaw, false, false) !== null;
    const qNominal = !qIsDateOrMonth ? Math.abs(safeParseNumber(qRaw)) : 0;
    const nominal = aiNominal > 0 ? aiNominal : qNominal;
    totalMatchedRows += 1;

    addToDelinquencyBucket(overallTotal, movement, nominal);
    const overallStaff = ensureStaffBucket(overallStaffMap, rawStaff);
    if (overallStaff) {
      addToDelinquencyBucket(overallStaff, movement, nominal);
    }

    // Tentukan bulan baris dari kolom bulan/tanggal terdeteksi, fallback kolom Q (bila berisi tanggal/bulan), atau section marker
    let rowMonth: AnnualMonthMeta | null = null;
    if (monthColIdx >= 0 && monthColIdx < row.length) {
      rowMonth = extractMonthFromAnyCell(
        row[monthColIdx],
        monthColIsNumericMonth,
        true
      );
    }
    if (!rowMonth && DELINQ_COL_Q_PERUBAHAN < row.length) {
      rowMonth = extractMonthFromAnyCell(
        row[DELINQ_COL_Q_PERUBAHAN],
        false,
        true
      );
    }
    if (!rowMonth) {
      rowMonth = currentSectionMonth;
    }

    if (rowMonth) {
      monthMappedRows += 1;
      let mEntry = monthMap.get(rowMonth.key);
      if (!mEntry) {
        mEntry = {
          branchTotal: createEmptyDelinquencyBucket(),
          staffMap: new Map(),
        };
        monthMap.set(rowMonth.key, mEntry);
      }
      addToDelinquencyBucket(mEntry.branchTotal, movement, nominal);
      const mStaff = ensureStaffBucket(mEntry.staffMap, rawStaff);
      if (mStaff) {
        addToDelinquencyBucket(mStaff, movement, nominal);
      }
    }
  }

  if (totalMatchedRows === 0) return undefined;

  const byMonth: Partial<Record<AnnualMonthKey, AnnualDelinquencyMonthSummary>> =
    {};
  for (const [mKey, val] of monthMap.entries()) {
    byMonth[mKey] = {
      monthKey: mKey,
      branchTotal: val.branchTotal,
      staffBuckets: Array.from(val.staffMap.values()).sort((a, b) =>
        a.staffName.localeCompare(b.staffName)
      ),
    };
  }

  return {
    sheetName,
    totalMatchedRows,
    hasMonthMapping: monthMappedRows > 0,
    overallTotal,
    overallByStaff: Array.from(overallStaffMap.values()).sort((a, b) =>
      a.staffName.localeCompare(b.staffName)
    ),
    byMonth,
  };
}

function isSplSheetName(sheetName: string): boolean {
  const norm = sheetName
    .trim()
    .toUpperCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ');
  return (
    norm === 'SPL' ||
    norm.startsWith('SPL ') ||
    norm.endsWith(' SPL')
  );
}

const SPL_HEADER_KEYWORDS = [
  'DUSUN NAME',
  'NAMA DUSUN',
  'NAMA STAF',
  'NAMA STAF LAPANG',
  'NAMA OFFICER',
  'OFFICER NAME',
  'JUMLAH CENTER',
  'JUMLAH GROUP',
  'JUMLAH MEMBER',
  'JUMLAH CLIENT',
  'JUMLAH KLIEN',
  'ANGGOTA TIDAK BAYAR',
  'DISBURSE',
  'OUTSTANDING',
  'OUTSTANDING BERMASALAH',
  'OS BERMASALAH',
  'PAR',
  'PAR %',
  '% PAR',
  'SEHARUSNYA',
  'RIIL DI BAYAR',
  'RIIL DIBAYAR',
  'SIMPANAN WAJIB',
  'SIMPANAN SUKARELA',
  'SIMPANAN HARI RAYA',
  'SAVER',
];

function cleanSplHeaderCell(val: unknown): string {
  return String(val ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function parseSplWorksheet(ws: XLSX.WorkSheet): {
  headers: string[];
  rows: AnnualRekapStafTableRow[];
} {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
    header: 1,
    defval: '',
    raw: true,
  });
  if (!Array.isArray(matrix) || matrix.length === 0) {
    return { headers: [], rows: [] };
  }

  const maxScanRows = Math.min(6, matrix.length);
  let headerRowIdx = 0;
  let bestScore = -1;

  for (let r = 0; r < maxScanRows; r++) {
    const row = matrix[r];
    if (!Array.isArray(row)) continue;
    let score = 0;
    for (const cell of row) {
      const upper = cleanSplHeaderCell(cell).toUpperCase();
      if (!upper) continue;
      if (SPL_HEADER_KEYWORDS.includes(upper)) {
        score += 3;
      } else if (
        upper.includes('OUTSTANDING') ||
        upper.includes('DISBURSE') ||
        upper.includes('SIMPANAN') ||
        upper.includes('MEMBER') ||
        upper.includes('CLIENT') ||
        upper.includes('KLIEN') ||
        upper.includes('DUSUN')
      ) {
        score += 1;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      headerRowIdx = r;
    }
  }

  if (bestScore < 2) {
    // Fallback: baris pertama dengan minimal 4 sel teks terisi
    for (let r = 0; r < maxScanRows; r++) {
      const row = matrix[r];
      if (!Array.isArray(row)) continue;
      const nonEmptyText = row.filter((c) => {
        const t = cleanSplHeaderCell(c);
        return t.length > 0 && /[A-Za-z]/.test(t);
      }).length;
      if (nonEmptyText >= 4) {
        headerRowIdx = r;
        break;
      }
    }
  }

  let maxCols = 33; // Minimal A..AG
  for (let r = headerRowIdx; r < matrix.length; r++) {
    const row = matrix[r];
    if (Array.isArray(row) && row.length > maxCols) {
      maxCols = row.length;
    }
  }
  maxCols = Math.min(60, maxCols);

  const headerRawRow = Array.isArray(matrix[headerRowIdx])
    ? matrix[headerRowIdx]
    : [];
  const prevRawRow =
    headerRowIdx > 0 && Array.isArray(matrix[headerRowIdx - 1])
      ? matrix[headerRowIdx - 1]
      : null;
  const prevRowHasMultipleHeaders =
    prevRawRow !== null &&
    prevRawRow.filter((c) => cleanSplHeaderCell(c).length > 0).length >= 3;

  const headers: string[] = [];
  for (let c = 0; c < maxCols; c++) {
    let h = cleanSplHeaderCell(headerRawRow[c]);
    if (!h && prevRowHasMultipleHeaders && prevRawRow) {
      h = cleanSplHeaderCell(prevRawRow[c]);
    }
    headers.push(h);
  }

  // Pangkas kolom kosong di ujung kanan (pertahankan minimal 33 kolom A..AG)
  let lastUsedCol = Math.min(32, maxCols - 1);
  for (let c = maxCols - 1; c > lastUsedCol; c--) {
    if (headers[c]) {
      lastUsedCol = c;
      break;
    }
  }

  const rows: AnnualRekapStafTableRow[] = [];
  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const rawRow = matrix[r];
    if (!Array.isArray(rawRow) || rawRow.length === 0) continue;

    let hasAnyValue = false;
    const cols: (string | number)[] = [];
    const rowWidth = Math.min(maxCols, Math.max(lastUsedCol + 1, rawRow.length));
    for (let c = 0; c < rowWidth; c++) {
      const cell = rawRow[c];
      if (cell === null || cell === undefined || cell === '') {
        cols.push('');
      } else if (typeof cell === 'number') {
        if (Number.isFinite(cell)) {
          cols.push(cell);
          hasAnyValue = true;
        } else {
          cols.push('');
        }
      } else if (cell instanceof Date) {
        const s = cell.toISOString().slice(0, 10);
        cols.push(s);
        hasAnyValue = true;
      } else {
        const s = String(cell).trim();
        if (!s || isExcelErrorString(s)) {
          cols.push('');
        } else {
          cols.push(s);
          hasAnyValue = true;
        }
      }
      if (c > lastUsedCol && cols[c] !== '') {
        lastUsedCol = c;
      }
    }

    if (!hasAnyValue) continue;
    rows.push({
      rowIndex: r + 1,
      cols,
    });
  }

  const finalWidth = lastUsedCol + 1;
  const finalHeaders = headers.slice(0, finalWidth);
  const finalRows = rows.map((tr) => ({
    rowIndex: tr.rowIndex,
    cols:
      tr.cols.length >= finalWidth
        ? tr.cols.slice(0, finalWidth)
        : [
            ...tr.cols,
            ...Array<string>(finalWidth - tr.cols.length).fill(''),
          ],
  }));

  return { headers: finalHeaders, rows: finalRows };
}

export function buildAnnualSplGenericRows(
  annualData?: AnnualProgressData | null
): GenericSheetRow[] {
  if (
    !annualData ||
    !Array.isArray(annualData.splTableRows) ||
    annualData.splTableRows.length === 0
  ) {
    return [];
  }

  const headers = Array.isArray(annualData.splTableHeaders)
    ? annualData.splTableHeaders
    : [];

  return annualData.splTableRows.map((entry, idx) => {
    const cols = Array.isArray(entry.cols) ? entry.cols : [];
    const obj: GenericSheetRow = {
      _rowIndex: entry.rowIndex || idx + 2,
      _cols: cols,
      _colHeaders: headers,
    };

    const usedKeys = new Set<string>();
    headers.forEach((h, colIdx) => {
      const clean = cleanSplHeaderCell(h);
      if (!clean) return;
      let key = clean;
      if (usedKeys.has(key.toUpperCase())) {
        key = `${clean}_${colIdx + 1}`;
      }
      usedKeys.add(key.toUpperCase());
      obj[key] = cols[colIdx] ?? '';
    });

    return obj;
  });
}

export function parseAnnualProgressWorkbook(
  buffer: ArrayBuffer,
  fileName: string,
  uploadedAt: string
): AnnualProgressData {
  const wb = XLSX.read(buffer, {
    type: 'array',
    cellDates: true,
    cellFormula: false,
  });

  const detectedYear = extractYearHint(fileName, wb.SheetNames);
  const parsedByMonth = new Map<AnnualMonthKey, AnnualMonthSummary>();
  const rekapSheets: AnnualRekapSheetInfo[] = [];
  let rekapBulananMap = new Map<
    AnnualMonthKey,
    { rec: AnnualStaffMonthRecord; colZHeader: string; hasMetrics: boolean }
  >();
  let rekapBulananSheetName = '';
  let rekapStafSheetName = '';
  let rekapStafResult: ParsedRekapStafResult = {
    summaryItems: [],
    summaryRows: [],
    perMonthByKey: new Map(),
    tableHeaders: [],
    tableHeaderRow: 2,
    tableRows: [],
  };
  let splSheetName = '';
  let splTableHeaders: string[] = [];
  let splTableRows: AnnualRekapStafTableRow[] = [];
  let delinquencySummary: AnnualDelinquencySummary | undefined = undefined;

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;

    if (isSplSheetName(sheetName)) {
      const parsedSpl = parseSplWorksheet(ws);
      if (
        parsedSpl.rows.length > splTableRows.length ||
        (!splSheetName && parsedSpl.headers.length > 0)
      ) {
        splSheetName = sheetName;
        splTableHeaders = parsedSpl.headers;
        splTableRows = parsedSpl.rows;
      }
      continue;
    }

    if (isDelinquencyChangesSheetName(sheetName)) {
      const parsedDelinq = parseDelinquencyChangesWorksheet(ws, sheetName);
      if (
        parsedDelinq &&
        (!delinquencySummary ||
          parsedDelinq.totalMatchedRows >= delinquencySummary.totalMatchedRows)
      ) {
        delinquencySummary = parsedDelinq;
      }
      continue;
    }

    if (isRekapSheetName(sheetName)) {
      const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
        header: 1,
        defval: '',
        raw: true,
      });
      const nonEmptyRows = matrix.filter(
        (row) =>
          Array.isArray(row) &&
          row.some(
            (cell) => cell !== '' && cell !== null && cell !== undefined
          )
      ).length;
      rekapSheets.push({
        sheetName,
        rowCount: nonEmptyRows,
      });

      if (isRekapStafSheetName(sheetName)) {
        const parsedStaf = parseRekapStafWorksheet(ws);
        if (
          parsedStaf.tableRows.length > 0 ||
          parsedStaf.summaryItems.length > 0 ||
          parsedStaf.perMonthByKey.size > 0 ||
          !rekapStafSheetName
        ) {
          rekapStafResult = parsedStaf;
          rekapStafSheetName = sheetName;
        }
      } else if (isRekapBulananSheetName(sheetName)) {
        const parsedRekap = parseRekapBulananWorksheet(ws);
        if (parsedRekap.size > rekapBulananMap.size || !rekapBulananSheetName) {
          rekapBulananMap = parsedRekap;
          rekapBulananSheetName = sheetName;
        }
      }
      continue;
    }

    const monthMeta = matchMonthSheetName(sheetName);
    if (!monthMeta) continue;

    const summary = parseMonthlyWorksheet(ws, sheetName, monthMeta);
    const existing = parsedByMonth.get(monthMeta.key);
    // Jika ada lebih dari 1 sheet dengan nama bulan sama, prioritaskan yang berisi data
    if (!existing || (!existing.hasData && summary.hasData)) {
      parsedByMonth.set(monthMeta.key, summary);
    }
  }

  const pickNonZero = (primary: number, fallback: number): number =>
    Math.abs(primary) > 1e-9 ? primary : fallback;

  const hydrateZeroFields = (
    primary: AnnualStaffMonthRecord,
    fallback: AnnualStaffMonthRecord
  ): AnnualStaffMonthRecord => {
    const osPar = pickNonZero(primary.osPar, fallback.osPar);
    const outstanding = pickNonZero(primary.outstanding, fallback.outstanding);
    return {
      ...primary,
      team: primary.team || fallback.team,
      parBaru: pickNonZero(primary.parBaru, fallback.parBaru),
      osBerkurang: pickNonZero(primary.osBerkurang, fallback.osBerkurang),
      parSelesai: pickNonZero(primary.parSelesai, fallback.parSelesai),
      osPerubahan: pickNonZero(primary.osPerubahan, fallback.osPerubahan),
      nonUmum: pickNonZero(primary.nonUmum, fallback.nonUmum),
      tpk: pickNonZero(primary.tpk, fallback.tpk),
      osPokokTpk: pickNonZero(primary.osPokokTpk, fallback.osPokokTpk),
      netAnggota: pickNonZero(primary.netAnggota, fallback.netAnggota),
      jumlahMonitoring: pickNonZero(
        primary.jumlahMonitoring,
        fallback.jumlahMonitoring
      ),
      transPar: pickNonZero(primary.transPar, fallback.transPar),
      totalPoin: pickNonZero(primary.totalPoin, fallback.totalPoin),
      targetPar: pickNonZero(primary.targetPar, fallback.targetPar),
      osPar,
      disburse: pickNonZero(primary.disburse, fallback.disburse),
      outstanding,
      klien: pickNonZero(primary.klien, fallback.klien),
      pctOsPar: computeValidParPercent(
        osPar,
        outstanding,
        pickNonZero(primary.pctOsPar, fallback.pctOsPar)
      ),
      colZValue: primary.colZValue ?? fallback.colZValue,
    };
  };

  const months: AnnualMonthSummary[] = ANNUAL_MONTH_LIST.map((m) => {
    const found = parsedByMonth.get(m.key);
    const rekapEntry = rekapBulananMap.get(m.key);
    const rekapStafMonthRows = rekapStafResult.perMonthByKey.get(m.key) || [];

    const summary: AnnualMonthSummary = found
      ? { ...found, staffRows: found.staffRows.map((s) => ({ ...s })) }
      : {
          monthKey: m.key,
          monthIndex: m.index,
          monthLabel: m.label,
          shortLabel: m.shortLabel,
          sheetName: '',
          hasData: false,
          staffCount: 0,
          branchTotal: createEmptyStaffMonthRecord(),
          staffRows: [],
          colZHeader: '',
        };

    // Skala Cabang: gunakan sheet REKAP sebagai acuan utama lintas bulan (JANUARI–DESEMBER);
    // bila sel formula pada REKAP kosong/0 (belum dihitung ulang di Excel), fallback ke hasil sheet bulanan JANUARI–DESEMBER.
    if (rekapEntry) {
      if (rekapEntry.hasMetrics) {
        summary.branchTotal = summary.hasData
          ? hydrateZeroFields(rekapEntry.rec, summary.branchTotal)
          : rekapEntry.rec;
        summary.hasData = true;
        summary.sheetName =
          summary.sheetName || rekapBulananSheetName || 'REKAP';
        summary.rekapOsPerubahan = pickNonZero(
          rekapEntry.rec.osPerubahan,
          summary.branchTotal.osPerubahan
        );
        summary.rekapHasRow = true;
        if (rekapEntry.colZHeader) {
          summary.colZHeader = rekapEntry.colZHeader;
        }
      } else if (summary.hasData) {
        // Baris REKAP ada namun seluruh formulanya 0/kosong → fallback penuh ke sheet bulan JANUARI–DESEMBER
        summary.rekapOsPerubahan = summary.branchTotal.osPerubahan;
        summary.rekapHasRow = false;
      }
    }

    // Performa Per Staf: gunakan baris langsung dari sheet bulanan JANUARI–DESEMBER sebagai acuan utama;
    // REKAP STAF hanya dipakai sebagai pelengkap bila ada sel bulanan yang kosong/0 atau staf belum ada di sheet bulanan.
    if (rekapStafMonthRows.length > 0) {
      for (const rs of rekapStafMonthRows) {
        const rsNorm = normalizeStaffName(rs.staffName);
        const matchIdx = summary.staffRows.findIndex(
          (s) => normalizeStaffName(s.staffName) === rsNorm && rsNorm !== ''
        );
        if (matchIdx >= 0) {
          const existingStaff = summary.staffRows[matchIdx];
          const enriched = hydrateZeroFields(existingStaff, rs);
          summary.staffRows[matchIdx] = {
            ...enriched,
            rekapStafOsPerubahan: pickNonZero(
              existingStaff.osPerubahan,
              rs.osPerubahan
            ),
          };
        } else {
          summary.staffRows.push(rs);
        }
      }
      if (!summary.hasData && summary.staffRows.length > 0) {
        summary.hasData = true;
        summary.staffCount = summary.staffRows.length;
        summary.sheetName = summary.sheetName || rekapStafSheetName || 'REKAP STAF';
      } else if (summary.staffRows.length > summary.staffCount) {
        summary.staffCount = summary.staffRows.length;
      }
    }

    return summary;
  });

  // Fallback lintas sheet bulan (JANUARI–DESEMBER) untuk REKAP STAF:
  // Jika sel formula pada REKAP STAF kosong/0, hitung agregasi langsung dari sheet bulan terisi
  // dengan normalisasi nama staf (trim + case-insensitive) dan dukungan penanda bulan terakhir di kolom AA.
  const staffMonthlyAgg = new Map<
    string,
    {
      flowSum: AnnualStaffMonthRecord;
      byMonth: Map<AnnualMonthKey, AnnualStaffMonthRecord>;
      latestMonthKey: AnnualMonthKey;
      latestRec: AnnualStaffMonthRecord;
    }
  >();

  for (const m of months) {
    if (!m.hasData) continue;
    for (const s of m.staffRows) {
      const norm = normalizeStaffName(s.staffName);
      if (!norm) continue;
      let agg = staffMonthlyAgg.get(norm);
      if (!agg) {
        agg = {
          flowSum: createEmptyStaffMonthRecord(s.staffName, s.team),
          byMonth: new Map(),
          latestMonthKey: m.monthKey,
          latestRec: s,
        };
        staffMonthlyAgg.set(norm, agg);
      }
      agg.flowSum.team = agg.flowSum.team || s.team;
      agg.flowSum.parBaru += s.parBaru;
      agg.flowSum.osBerkurang += s.osBerkurang;
      agg.flowSum.parSelesai += s.parSelesai;
      agg.flowSum.osPerubahan += s.osPerubahan;
      agg.flowSum.nonUmum += s.nonUmum;
      agg.flowSum.tpk += s.tpk;
      agg.flowSum.osPokokTpk += s.osPokokTpk;
      agg.flowSum.netAnggota += s.netAnggota;
      agg.flowSum.jumlahMonitoring += s.jumlahMonitoring;
      agg.flowSum.transPar += s.transPar;
      agg.flowSum.totalPoin += s.totalPoin;
      agg.flowSum.disburse += s.disburse;
      agg.byMonth.set(m.monthKey, s);
      agg.latestMonthKey = m.monthKey;
      agg.latestRec = s;
    }
  }

  const buildStaffFallbackRec = (
    agg: {
      flowSum: AnnualStaffMonthRecord;
      byMonth: Map<AnnualMonthKey, AnnualStaffMonthRecord>;
      latestMonthKey: AnnualMonthKey;
      latestRec: AnnualStaffMonthRecord;
    },
    preferredMonthKey?: AnnualMonthKey
  ): AnnualStaffMonthRecord => {
    const posRec =
      (preferredMonthKey ? agg.byMonth.get(preferredMonthKey) : undefined) ||
      agg.latestRec;
    const osPar = posRec.osPar;
    const outstanding = posRec.outstanding;
    return {
      ...agg.flowSum,
      osPar,
      outstanding,
      klien: posRec.klien,
      targetPar: posRec.targetPar,
      pctOsPar: computeValidParPercent(osPar, outstanding, posRec.pctOsPar),
      rekapStafOsPerubahan: agg.flowSum.osPerubahan,
    };
  };

  const hydratedRekapStafRows: AnnualStaffMonthRecord[] = [];
  const seenStaffNorm = new Set<string>();

  for (const item of rekapStafResult.summaryItems) {
    const norm = normalizeStaffName(item.rec.staffName);
    if (!norm || seenStaffNorm.has(norm)) continue;
    seenStaffNorm.add(norm);
    const agg = staffMonthlyAgg.get(norm);
    let finalRec = item.rec;
    if (agg) {
      const fallbackRec = buildStaffFallbackRec(agg, item.lastMonthKey);
      finalRec = hydrateZeroFields(item.rec, fallbackRec);
      finalRec.rekapStafOsPerubahan = pickNonZero(
        item.rec.osPerubahan,
        fallbackRec.osPerubahan
      );
    }
    if (recordHasMeaningfulMetric(finalRec)) {
      hydratedRekapStafRows.push(finalRec);
    }
  }

  for (const [norm, agg] of staffMonthlyAgg.entries()) {
    if (seenStaffNorm.has(norm)) continue;
    const fallbackRec = buildStaffFallbackRec(agg);
    if (recordHasMeaningfulMetric(fallbackRec)) {
      hydratedRekapStafRows.push(fallbackRec);
    }
  }

  // Sumber tunggal murni sheet REKAP STAF (header baris 2, data baris 3+) apa adanya (as-is):
  // Dilarang melakukan fallback atau menimpa sel 0/kosong dari sheet JANUARI–DESEMBER maupun sheet lain.
  const rekapStafTableHeaders = rekapStafResult.tableHeaders;
  const rekapStafTableHeaderRow = rekapStafResult.tableHeaderRow || 2;
  const rekapColMap = rekapStafResult.tableColMap;
  const rekapStafTableRows: AnnualRekapStafTableRow[] =
    rekapStafResult.tableRows.map((entry) => {
      const colsArr = [...entry.cols];

      // Khusus kolom RASIO PAR / % PAR: jika sel di REKAP STAF terisi (bukan kosong dan bukan 0),
      // konversi format desimal Excel (mis. 0.1059 -> 10.59) murni dari baris REKAP STAF itu sendiri tanpa fallback sheet lain.
      if (
        rekapColMap &&
        rekapColMap.pctOsPar >= 0 &&
        rekapColMap.pctOsPar < colsArr.length
      ) {
        const rawPct = colsArr[rekapColMap.pctOsPar];
        const rawPctStr =
          rawPct === null || rawPct === undefined ? '' : String(rawPct).trim();
        if (rawPctStr !== '') {
          const isExplicitZero =
            (typeof rawPct === 'number' && rawPct === 0) ||
            rawPctStr === '0' ||
            rawPctStr === '0%' ||
            rawPctStr === '0,00%' ||
            rawPctStr === '0.00%';
          if (isExplicitZero) {
            colsArr[rekapColMap.pctOsPar] = 0;
          } else {
            const osParVal =
              rekapColMap.osPar >= 0 && rekapColMap.osPar < colsArr.length
                ? parseNumericValue(colsArr[rekapColMap.osPar])
                : 0;
            const outstandingVal =
              rekapColMap.outstanding >= 0 &&
              rekapColMap.outstanding < colsArr.length
                ? parseNumericValue(colsArr[rekapColMap.outstanding])
                : 0;
            const parsedRawPct = safeParsePercent(
              rawPct,
              osParVal,
              outstandingVal
            );
            colsArr[rekapColMap.pctOsPar] = computeValidParPercent(
              osParVal,
              outstandingVal,
              parsedRawPct
            );
          }
        }
      }

      return {
        rowIndex: entry.rowIndex,
        cols: colsArr,
      };
    });

  const populatedMonthKeys = months
    .filter((m) => m.hasData)
    .map((m) => m.monthKey);

  return {
    fileName,
    uploadedAt,
    shareRevision: 0,
    sharedAtLabel: '',
    sharedByName: '',
    detectedYear,
    months,
    populatedMonthKeys,
    rekapSheets,
    rekapBulananSheetName,
    rekapStafSheetName,
    rekapStafRows: hydratedRekapStafRows,
    ...(rekapStafTableHeaders.length > 0
      ? {
          rekapStafTableHeaders,
          rekapStafTableHeaderRow,
          rekapStafTableRows,
        }
      : {}),
    ...(splTableRows.length > 0 || splSheetName
      ? {
          splSheetName,
          splTableHeaders,
          splTableRows,
        }
      : {}),
    ...(delinquencySummary ? { delinquencySummary } : {}),
  };
}

/**
 * Serialisasi ringkas ke array map datar agar 100% sesuai schema `branchSheets/PROGRES_TAHUNAN`
 * (`isValidBranchSheet` di firestore.rules: <= 2000 rows, tiap item adalah map).
 */
export function serializeAnnualProgressToCloudRows(
  data: AnnualProgressData
): Record<string, unknown>[] {
  const rows: Record<string, unknown>[] = [];

  rows.push({
    _rt: 'META',
    fy: String(data.detectedYear || '').slice(0, 16),
    sr: Number(data.shareRevision || 0),
    sh: String(data.sharedAtLabel || '').slice(0, 100),
    sb: String(data.sharedByName || '').slice(0, 100),
    rb: String(data.rekapBulananSheetName || '').slice(0, 60),
    rs: String(data.rekapStafSheetName || '').slice(0, 60),
    spn: String(data.splSheetName || '').slice(0, 60),
    rk: JSON.stringify(
      (data.rekapSheets || []).slice(0, 10).map((r) => ({
        s: String(r.sheetName || '').slice(0, 60),
        c: Number(r.rowCount || 0),
      }))
    ).slice(0, 800),
  });

  const packMetrics = (rec: AnnualStaffMonthRecord): Record<string, unknown> => {
    const out: Record<string, unknown> = {
      pb: Number(rec.parBaru || 0),
      ob: Number(rec.osBerkurang || 0),
      ps: Number(rec.parSelesai || 0),
      op: Number(rec.osPerubahan || 0),
      nu: Number(rec.nonUmum || 0),
      tp: Number(rec.tpk || 0),
      ot: Number(rec.osPokokTpk || 0),
      na: Number(rec.netAnggota || 0),
      jm: Number(rec.jumlahMonitoring || 0),
      tr: Number(rec.transPar || 0),
      po: Number(rec.totalPoin || 0),
      pp: Number(rec.pctOsPar || 0),
      tg: Number(rec.targetPar || 0),
      sp: Number(rec.osPar || 0),
      ds: Number(rec.disburse || 0),
      os: Number(rec.outstanding || 0),
      kl: Number(rec.klien || 0),
    };
    if (
      typeof rec.rekapStafOsPerubahan === 'number' &&
      Number.isFinite(rec.rekapStafOsPerubahan)
    ) {
      out.rsop = rec.rekapStafOsPerubahan;
    }
    if (rec.colZValue !== null && rec.colZValue !== undefined) {
      out.cz =
        typeof rec.colZValue === 'number'
          ? rec.colZValue
          : String(rec.colZValue).slice(0, 80);
    }
    return out;
  };

  for (const m of data.months || []) {
    if (!m.hasData) continue;
    const monthRow: Record<string, unknown> = {
      _rt: 'M',
      mk: m.monthKey,
      sn: String(m.sheetName || m.monthKey).slice(0, 60),
      sc: Number(m.staffCount || 0),
      zh: String(m.colZHeader || '').slice(0, 60),
      ...packMetrics(m.branchTotal),
    };
    if (m.rekapHasRow) {
      monthRow.rh = 1;
      monthRow.rop = Number(m.rekapOsPerubahan ?? m.branchTotal.osPerubahan ?? 0);
    }
    rows.push(monthRow);

    for (const s of m.staffRows || []) {
      if (rows.length >= 1950) break;
      rows.push({
        _rt: 'S',
        mk: m.monthKey,
        nm: String(s.staffName || '').slice(0, 80),
        tm: String(s.team || '').slice(0, 40),
        ...packMetrics(s),
      });
    }
  }

  for (const rs of data.rekapStafRows || []) {
    if (rows.length >= 1650) break;
    rows.push({
      _rt: 'RS',
      nm: String(rs.staffName || '').slice(0, 80),
      tm: String(rs.team || '').slice(0, 40),
      ...packMetrics(rs),
    });
  }

  // Serialisasi tabel mentah sheet REKAP STAF (header baris 2 + data baris 3+) sebagai map datar tanpa nested array
  if (
    Array.isArray(data.rekapStafTableHeaders) &&
    data.rekapStafTableHeaders.length > 0 &&
    rows.length < 1850
  ) {
    rows.push({
      _rt: 'RSH',
      hr: Number(data.rekapStafTableHeaderRow || 2),
      h: JSON.stringify(
        data.rekapStafTableHeaders.map((h) => String(h || '').slice(0, 80))
      ),
    });
    for (const tr of data.rekapStafTableRows || []) {
      if (rows.length >= 1860) break;
      rows.push({
        _rt: 'RSR',
        ri: Number(tr.rowIndex || 0),
        c: JSON.stringify(tr.cols || []),
      });
    }
  }

  // Serialisasi tabel mentah sheet SPL dari file Progres Tahunan sebagai map datar tanpa nested array
  if (
    Array.isArray(data.splTableRows) &&
    data.splTableRows.length > 0 &&
    rows.length < 1940
  ) {
    rows.push({
      _rt: 'SPLH',
      h: JSON.stringify(
        (data.splTableHeaders || []).map((h) => String(h || '').slice(0, 80))
      ),
    });
    for (const sr of data.splTableRows) {
      if (rows.length >= 1950) break;
      rows.push({
        _rt: 'SPLR',
        ri: Number(sr.rowIndex || 0),
        c: JSON.stringify(sr.cols || []),
      });
    }
  }

  // Serialisasi ringkas sheet PERUBAHAN DELINKUENSI (AI, AJ, AM + bulan/staf)
  const delinq = data.delinquencySummary;
  if (delinq && delinq.totalMatchedRows > 0 && rows.length < 1990) {
    const packDelinq = (b: AnnualDelinquencyBucket) => ({
      nc: Number(b.naikParCount || 0),
      no: Number(b.naikParOs || 0),
      tc: Number(b.turunParCount || 0),
      to: Number(b.turunParOs || 0),
      bc: Number(b.osBerkurangCount || 0),
      bo: Number(b.osBerkurangOs || 0),
    });

    rows.push({
      _rt: 'DMETA',
      sn: String(delinq.sheetName || 'PERUBAHAN DELINKUENSI').slice(0, 60),
      tr: Number(delinq.totalMatchedRows || 0),
      hm: delinq.hasMonthMapping ? 1 : 0,
      ...packDelinq(delinq.overallTotal),
    });

    for (const st of delinq.overallByStaff || []) {
      if (rows.length >= 1995) break;
      rows.push({
        _rt: 'DS',
        nm: String(st.staffName || '').slice(0, 80),
        ...packDelinq(st),
      });
    }

    for (const mMeta of ANNUAL_MONTH_LIST) {
      const mDel = delinq.byMonth?.[mMeta.key];
      if (!mDel) continue;
      if (rows.length >= 1995) break;
      rows.push({
        _rt: 'DMB',
        mk: mMeta.key,
        ...packDelinq(mDel.branchTotal),
      });
      for (const st of mDel.staffBuckets || []) {
        if (rows.length >= 1995) break;
        rows.push({
          _rt: 'DMS',
          mk: mMeta.key,
          nm: String(st.staffName || '').slice(0, 80),
          ...packDelinq(st),
        });
      }
    }
  }

  return rows;
}

export function deserializeAnnualProgressFromCloudDoc(docData: {
  fileName?: unknown;
  uploadedAtLabel?: unknown;
  rows?: unknown;
}): AnnualProgressData | null {
  const rows = Array.isArray(docData?.rows)
    ? (docData.rows as Record<string, unknown>[])
    : [];
  const fileName = String(docData?.fileName || '').trim();
  const uploadedAt = String(docData?.uploadedAtLabel || '').trim();

  if (!fileName && rows.length === 0) {
    return null;
  }

  const base = createEmptyAnnualProgressData();
  base.fileName = fileName;
  base.uploadedAt = uploadedAt;

  const monthMap = new Map<AnnualMonthKey, AnnualMonthSummary>();
  for (const m of base.months) {
    monthMap.set(m.monthKey, m);
  }

  const unpackMetrics = (
    row: Record<string, unknown>,
    staffName: string,
    team: string
  ): AnnualStaffMonthRecord => {
    const osParVal = Number(row.sp || 0);
    const outstandingVal = Number(row.os || 0);
    return {
      staffName,
      normalizedName: normalizeStaffName(staffName),
      team,
      parBaru: Number(row.pb || 0),
      osBerkurang: Number(row.ob || 0),
      parSelesai: Number(row.ps || 0),
      osPerubahan: Number(row.op || 0),
      nonUmum: Number(row.nu || 0),
      tpk: Number(row.tp || 0),
      osPokokTpk: Number(row.ot || 0),
      netAnggota: Number(row.na || 0),
      jumlahMonitoring: Number(row.jm || 0),
      transPar: Number(row.tr || 0),
      totalPoin: Number(row.po || 0),
      pctOsPar: computeValidParPercent(
        osParVal,
        outstandingVal,
        Number(row.pp || 0)
      ),
      targetPar: Number(row.tg || 0),
      osPar: osParVal,
      disburse: Number(row.ds || 0),
      outstanding: outstandingVal,
      klien: Number(row.kl || 0),
      colZValue:
        row.cz === undefined || row.cz === null
          ? null
          : typeof row.cz === 'number'
          ? row.cz
          : String(row.cz),
      ...(typeof row.rsop === 'number' && Number.isFinite(row.rsop)
        ? { rekapStafOsPerubahan: row.rsop }
        : {}),
    };
  };

  const rekapStafRows: AnnualStaffMonthRecord[] = [];
  let rekapStafTableHeaders: string[] = [];
  let rekapStafTableHeaderRow = 2;
  const rekapStafTableRows: AnnualRekapStafTableRow[] = [];
  let splTableHeaders: string[] = [];
  const splTableRows: AnnualRekapStafTableRow[] = [];
  let delinquencySummary: AnnualDelinquencySummary | undefined = undefined;
  const unpackDelinqBucket = (
    row: Record<string, unknown>
  ): AnnualDelinquencyBucket => ({
    naikParCount: Number(row.nc || 0),
    naikParOs: Number(row.no || 0),
    turunParCount: Number(row.tc || 0),
    turunParOs: Number(row.to || 0),
    osBerkurangCount: Number(row.bc || 0),
    osBerkurangOs: Number(row.bo || 0),
  });
  const ensureDelinq = (): AnnualDelinquencySummary => {
    if (!delinquencySummary) {
      delinquencySummary = {
        sheetName: 'PERUBAHAN DELINKUENSI',
        totalMatchedRows: 0,
        hasMonthMapping: false,
        overallTotal: createEmptyDelinquencyBucket(),
        overallByStaff: [],
        byMonth: {},
      };
    }
    return delinquencySummary;
  };

  for (const row of rows) {
    if (!row || typeof row !== 'object') continue;
    const rt = String(row._rt || '');
    if (rt === 'META') {
      base.detectedYear = String(row.fy || '');
      base.shareRevision = Number(row.sr || 0);
      base.sharedAtLabel = String(row.sh || '');
      base.sharedByName = String(row.sb || '');
      base.rekapBulananSheetName = String(row.rb || '');
      base.rekapStafSheetName = String(row.rs || '');
      base.splSheetName = String(row.spn || '');
      if (typeof row.rk === 'string' && row.rk) {
        try {
          const parsedRk = JSON.parse(row.rk) as Array<{
            s?: string;
            c?: number;
          }>;
          if (Array.isArray(parsedRk)) {
            base.rekapSheets = parsedRk
              .filter((r) => Boolean(r?.s))
              .map((r) => ({
                sheetName: String(r.s || ''),
                rowCount: Number(r.c || 0),
              }));
          }
        } catch {
          // ignore invalid rekap metadata
        }
      }
      continue;
    }

    if (rt === 'DMETA') {
      const target = ensureDelinq();
      target.sheetName = String(row.sn || 'PERUBAHAN DELINKUENSI');
      target.totalMatchedRows = Number(row.tr || 0);
      target.hasMonthMapping = Number(row.hm || 0) === 1;
      target.overallTotal = unpackDelinqBucket(row);
      continue;
    }

    if (rt === 'DS') {
      const staffName = String(row.nm || '').trim();
      if (staffName) {
        ensureDelinq().overallByStaff.push({
          staffName,
          normalizedName: normalizeStaffName(staffName),
          ...unpackDelinqBucket(row),
        });
      }
      continue;
    }

    if (rt === 'DMB' || rt === 'DMS') {
      const mk = String(row.mk || '') as AnnualMonthKey;
      if (!ANNUAL_MONTH_BY_KEY[mk]) continue;
      const target = ensureDelinq();
      let monthEntry = target.byMonth[mk];
      if (!monthEntry) {
        monthEntry = {
          monthKey: mk,
          branchTotal: createEmptyDelinquencyBucket(),
          staffBuckets: [],
        };
        target.byMonth[mk] = monthEntry;
      }
      if (rt === 'DMB') {
        monthEntry.branchTotal = unpackDelinqBucket(row);
      } else {
        const staffName = String(row.nm || '').trim();
        if (staffName) {
          monthEntry.staffBuckets.push({
            staffName,
            normalizedName: normalizeStaffName(staffName),
            ...unpackDelinqBucket(row),
          });
        }
      }
      continue;
    }

    if (rt === 'RS') {
      const staffName = String(row.nm || '').trim();
      if (staffName) {
        rekapStafRows.push(unpackMetrics(row, staffName, String(row.tm || '')));
      }
      continue;
    }

    if (rt === 'RSH') {
      rekapStafTableHeaderRow = Number(row.hr || 2) || 2;
      if (typeof row.h === 'string' && row.h) {
        try {
          const parsedH = JSON.parse(row.h) as unknown[];
          if (Array.isArray(parsedH)) {
            rekapStafTableHeaders = parsedH.map((h) => String(h ?? ''));
          }
        } catch {
          // ignore malformed table header payload
        }
      }
      continue;
    }

    if (rt === 'RSR') {
      const ri = Number(row.ri || 0);
      if (typeof row.c === 'string' && row.c) {
        try {
          const parsedC = JSON.parse(row.c) as unknown[];
          if (Array.isArray(parsedC)) {
            rekapStafTableRows.push({
              rowIndex: ri > 0 ? ri : rekapStafTableRows.length + 3,
              cols: parsedC.map((v) =>
                typeof v === 'number' && Number.isFinite(v)
                  ? v
                  : v === null || v === undefined
                  ? ''
                  : String(v)
              ),
            });
          }
        } catch {
          // ignore malformed table row payload
        }
      }
      continue;
    }

    if (rt === 'SPLH') {
      if (typeof row.h === 'string' && row.h) {
        try {
          const parsedH = JSON.parse(row.h) as unknown[];
          if (Array.isArray(parsedH)) {
            splTableHeaders = parsedH.map((h) => String(h ?? ''));
          }
        } catch {
          // ignore malformed SPL header payload
        }
      }
      continue;
    }

    if (rt === 'SPLR') {
      const ri = Number(row.ri || 0);
      if (typeof row.c === 'string' && row.c) {
        try {
          const parsedC = JSON.parse(row.c) as unknown[];
          if (Array.isArray(parsedC)) {
            splTableRows.push({
              rowIndex: ri > 0 ? ri : splTableRows.length + 2,
              cols: parsedC.map((v) =>
                typeof v === 'number' && Number.isFinite(v)
                  ? v
                  : v === null || v === undefined
                  ? ''
                  : String(v)
              ),
            });
          }
        } catch {
          // ignore malformed SPL row payload
        }
      }
      continue;
    }

    const mk = String(row.mk || '') as AnnualMonthKey;
    const targetMonth = monthMap.get(mk);
    if (!targetMonth) continue;

    if (rt === 'M') {
      targetMonth.hasData = true;
      targetMonth.sheetName = String(row.sn || mk);
      targetMonth.staffCount = Number(row.sc || 0);
      targetMonth.colZHeader = String(row.zh || '');
      targetMonth.branchTotal = unpackMetrics(row, 'TOTAL CABANG', '');
      if (Number(row.rh || 0) === 1) {
        targetMonth.rekapHasRow = true;
        targetMonth.rekapOsPerubahan = Number(
          row.rop ?? targetMonth.branchTotal.osPerubahan ?? 0
        );
      }
    } else if (rt === 'S') {
      targetMonth.hasData = true;
      const staffName = String(row.nm || '').trim();
      if (staffName) {
        targetMonth.staffRows.push(
          unpackMetrics(row, staffName, String(row.tm || ''))
        );
      }
    }
  }

  for (const m of base.months) {
    if (m.hasData && m.staffRows.length > 0 && m.staffCount === 0) {
      m.staffCount = m.staffRows.length;
    }
  }
  base.populatedMonthKeys = base.months
    .filter((m) => m.hasData)
    .map((m) => m.monthKey);
  base.rekapStafRows = rekapStafRows;
  if (rekapStafTableHeaders.length > 0) {
    base.rekapStafTableHeaders = rekapStafTableHeaders;
    base.rekapStafTableHeaderRow = rekapStafTableHeaderRow;
    base.rekapStafTableRows = rekapStafTableRows;
  }
  if (splTableRows.length > 0 || splTableHeaders.length > 0) {
    base.splTableHeaders = splTableHeaders;
    base.splTableRows = splTableRows;
  }
  if (delinquencySummary) {
    base.delinquencySummary = delinquencySummary;
  }

  return base;
}

export function getAnnualMonthMeta(key: AnnualMonthKey): AnnualMonthMeta {
  return ANNUAL_MONTH_BY_KEY[key];
}

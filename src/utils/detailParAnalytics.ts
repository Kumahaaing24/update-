import type { GenericSheetRow } from '../types/branch';
import {
  isSummaryRow,
  matchesStaffFilter,
  normalizeStaffName,
} from './excelParser';

// Pemetaan kolom baku sheet CTAP (rentang A = 0 sampai BL = 63, Baris 1 & 2 Header, Baris 3+ Data Staf)
export const CTAP_COL = {
  no: 0, // A
  namaStaf: 1, // B (NAMA SAF)
  // C (2) tidak dipakai
  jmlRekeningPar: 3, // D (JUMLAH REK PAR)
  jmlAnggotaPar: 4, // E (JUMLAH AGT PAR)
  tahap1Setor: 5, // F (Minggu Ke-1 Setor)
  tahap1Tab: 6, // G (Minggu Ke-1 Tab)
  tahap2Setor: 7, // H (Minggu Ke-2 Setor)
  tahap2Tab: 8, // I (Minggu Ke-2 Tab)
  tahap3Setor: 9, // J (Minggu Ke-3 Setor)
  tahap3Tab: 10, // K (Minggu Ke-3 Tab)
  tahap4Setor: 11, // L (Minggu Ke-4 Setor)
  tahap4Tab: 12, // M (Minggu Ke-4 Tab)
  tahap5Setor: 13, // N (Minggu Ke-5 Setor)
  tahap5Tab: 14, // O (Minggu Ke-5 Tab)
  tidakBergerakClient: 15, // P
  tidakBergerakOs: 16, // Q
  belumKetutupClient: 17, // R
  belumKetutupOs: 18, // S
  tidakFullClient: 19, // T
  tidakFullOs: 20, // U
  belumBayarClient: 21, // V
  belumBayarOs: 22, // W
  sulitKetemuClient: 23, // X
  sulitKetemuOs: 24, // Y
  belumTauClient: 25, // Z
  belumTauOs: 26, // AA
  kaburPindahClient: 27, // AB
  kaburPindahOs: 28, // AC
  baruClient: 29, // AD
  baruOs: 30, // AE
  totalStatusClient: 31, // AF (TOTAL Status Client)
  totalStatusOs: 32, // AG (TOTAL Status Outstanding)
  // AH (33) dilewati
  seninClient: 34, // AI
  seninOs: 35, // AJ
  selasaClient: 36, // AK
  selasaOs: 37, // AL
  rabuClient: 38, // AM
  rabuOs: 39, // AN
  kamisClient: 40, // AO
  kamisOs: 41, // AP
  jumatClient: 42, // AQ
  jumatOs: 43, // AR
  khususClient: 44, // AS
  khususOs: 45, // AT
  nonTopUpClient: 46, // AU
  nonTopUpOs: 47, // AV
  regulerClient: 48, // AW
  regulerOs: 49, // AX
  totalJenisClient: 50, // AY (TOTAL Kategori Top-Up / Reguler Client)
  totalJenisOs: 51, // AZ (TOTAL Kategori Top-Up / Reguler Outstanding)
  pUmumClient: 52, // BA (P.Umum Client)
  pUmumOs: 53, // BB (P.Umum OS)
  pMikroBisnisClient: 54, // BC (P.Mikro Bisnis Client)
  pMikroBisnisOs: 55, // BD (P.Mikro Bisnis OS)
  pArtaClient: 56, // BE (P.Arta Client)
  pArtaOs: 57, // BF (P.Arta OS)
  pRenovasiClient: 58, // BG (P.Renovasi Client)
  pRenovasiOs: 59, // BH (P.Renovasi OS)
  ppdClient: 60, // BI (PPD Client)
  ppdOs: 61, // BJ (PPD OS)
  pSanitasiClient: 62, // BK (P.Sanitasi Client)
  pSanitasiOs: 63, // BL (P.Sanitasi OS)
} as const;

export const DETAIL_PAR_COL = CTAP_COL;

export interface DetailParStaffRow {
  rowKey: string;
  no: string;
  namaStaf: string;
  jmlRekeningPar: number;
  jmlAnggotaPar: number;
  tahap1Setor: number;
  tahap1Tab: number;
  tahap2Setor: number;
  tahap2Tab: number;
  tahap3Setor: number;
  tahap3Tab: number;
  tahap4Setor: number;
  tahap4Tab: number;
  tahap5Setor: number;
  tahap5Tab: number;
  totalSetor: number;
  totalTab: number;
  tidakBergerakClient: number;
  tidakBergerakOs: number;
  belumKetutupClient: number;
  belumKetutupOs: number;
  tidakFullClient: number;
  tidakFullOs: number;
  belumBayarClient: number;
  belumBayarOs: number;
  sulitKetemuClient: number;
  sulitKetemuOs: number;
  belumTauClient: number;
  belumTauOs: number;
  kaburPindahClient: number;
  kaburPindahOs: number;
  baruClient: number;
  baruOs: number;
  totalStatusClient: number;
  totalStatusOs: number;
  seninClient: number;
  seninOs: number;
  selasaClient: number;
  selasaOs: number;
  rabuClient: number;
  rabuOs: number;
  kamisClient: number;
  kamisOs: number;
  jumatClient: number;
  jumatOs: number;
  khususClient: number;
  khususOs: number;
  nonTopUpClient: number;
  nonTopUpOs: number;
  regulerClient: number;
  regulerOs: number;
  totalJenisClient: number;
  totalJenisOs: number;
  pUmumClient: number;
  pUmumOs: number;
  pMikroBisnisClient: number;
  pMikroBisnisOs: number;
  pArtaClient: number;
  pArtaOs: number;
  pRenovasiClient: number;
  pRenovasiOs: number;
  ppdClient: number;
  ppdOs: number;
  pSanitasiClient: number;
  pSanitasiOs: number;
}

export function stripCtapStaffCodePrefix(rawName: string): string {
  const trimmed = String(rawName || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!trimmed) return '';

  const parts = trimmed
    .split(/\s*[-–—:]\s*/)
    .map((p) => p.trim())
    .filter(Boolean);
  if (parts.length > 1) {
    const alphaParts = parts.filter((p) => /[A-Za-z]/.test(p));
    if (alphaParts.length > 0) {
      return alphaParts.join(' ');
    }
  }
  return trimmed;
}

function escapeRegExp(val: string): string {
  return val.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function containsWholeToken(haystack: string, needle: string): boolean {
  if (!haystack || !needle) return false;
  const re = new RegExp(`(^|[^a-z0-9])${escapeRegExp(needle)}($|[^a-z0-9])`);
  return re.test(haystack);
}

/**
 * Pencocokan nama fleksibel khusus kolom B (NAMA SAF) sheet CTAP.
 * Mendukung format dengan kode/NIK di depan nama (misal: "014276/2025 - ASMAD")
 * menggunakan contains / partial match case-insensitive & trimmed serta pencocokan token fleksibel.
 */
export function matchesCtapStaffFilter(
  rowNamaStaf: unknown,
  filterName: string | string[] | null | undefined,
  staffNik?: string | null
): boolean {
  const rawCell = normalizeStaffName(rowNamaStaf);
  if (!rawCell || rawCell === '-' || isSummaryRow(rawCell)) return false;

  const filterList = Array.isArray(filterName)
    ? filterName
    : filterName
    ? [filterName]
    : [];
  const validCandidates = filterList
    .map((v) => normalizeStaffName(v))
    .filter((v) => Boolean(v) && v !== '-' && v !== 'all');
  const normNik = normalizeStaffName(staffNik);

  if (validCandidates.length === 0 && !normNik) return true;

  if (normNik && normNik.length >= 4 && rawCell.includes(normNik)) {
    return true;
  }

  const nameOnly = normalizeStaffName(
    stripCtapStaffCodePrefix(String(rowNamaStaf ?? ''))
  );

  for (const cand of validCandidates) {
    if (
      rawCell === cand ||
      nameOnly === cand ||
      containsWholeToken(rawCell, cand) ||
      (nameOnly.length >= 3 && containsWholeToken(cand, nameOnly)) ||
      (cand.length >= 4 && rawCell.includes(cand)) ||
      (nameOnly.length >= 4 && cand.includes(nameOnly))
    ) {
      return true;
    }

    if (
      (nameOnly && matchesStaffFilter(nameOnly, cand)) ||
      matchesStaffFilter(rawCell, cand)
    ) {
      return true;
    }
  }

  return false;
}

export function parseParNumericValue(val: unknown): number {
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : 0;
  }
  if (val === null || val === undefined) return 0;

  const raw = String(val).trim();
  if (!raw || raw === '-') return 0;

  const cleaned = raw.replace(/Rp\.?|IDR|\s+/gi, '');
  if (!cleaned || cleaned === '-') return 0;

  // Handle Excel scientific notation such as 2,7E+07, 1,4E+08, 2.7e+07
  if (/^[+-]?[\d.,]+[eE][+-]?\d+$/.test(cleaned)) {
    const [mantissaRaw, expRaw] = cleaned.split(/[eE]/);
    let mantissa = mantissaRaw;
    if (mantissa.includes(',') && mantissa.includes('.')) {
      const lastComma = mantissa.lastIndexOf(',');
      const lastDot = mantissa.lastIndexOf('.');
      if (lastComma > lastDot) {
        mantissa = mantissa.replace(/\./g, '').replace(',', '.');
      } else {
        mantissa = mantissa.replace(/,/g, '');
      }
    } else if (mantissa.includes(',')) {
      mantissa = mantissa.replace(',', '.');
    }
    const parsedSci = Number(`${mantissa}e${expRaw}`);
    return Number.isFinite(parsedSci) ? parsedSci : 0;
  }

  // Indonesian thousands separator with optional comma decimal: 27.000.000 or 1.250,5
  if (/^[+-]?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
    const num = parseFloat(cleaned.replace(/\./g, '').replace(',', '.'));
    return Number.isFinite(num) ? num : 0;
  }

  // US thousands separator with optional dot decimal: 27,000,000 or 1,250.5
  if (/^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(cleaned)) {
    const num = parseFloat(cleaned.replace(/,/g, ''));
    return Number.isFinite(num) ? num : 0;
  }

  // Single comma decimal such as 2,5
  if (cleaned.includes(',') && !cleaned.includes('.')) {
    const num = parseFloat(cleaned.replace(',', '.').replace(/[^0-9.-]/g, ''));
    return Number.isFinite(num) ? num : 0;
  }

  const normalized = cleaned.replace(/[^0-9.-]/g, '');
  const parsed = parseFloat(normalized);
  return Number.isFinite(parsed) ? parsed : 0;
}

function isNonStaffHeaderOrTotal(val: unknown): boolean {
  const s = String(val || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (!s || s === '-' || isSummaryRow(s)) return true;

  const bannedExact = new Set([
    'NO',
    'NO.',
    'NAMA',
    'NAMA SAF',
    'NAMA STAF',
    'NAMA STAFF',
    'NAMA OFFICER',
    'OFFICER',
    'OFFICER NAME',
    'SAF',
    'STAF',
    'STAFF',
    'TEAM',
    'TIM',
    'CABANG',
    'TOTAL CABANG',
    'SETOR',
    'TAB',
    'CLIENT',
    'OUTSTANDING',
    'OS',
    'JUMLAH REK PAR',
    'JUMLAH AGT PAR',
    'JUMLAH REKENING PAR',
    'JUMLAH ANGGOTA PAR',
    'REK PAR',
    'AGT PAR',
    'KETERANGAN',
    'REKAP',
  ]);
  if (bannedExact.has(s)) return true;

  return (
    s.startsWith('TOTAL ') ||
    s.startsWith('SUBTOTAL ') ||
    s.startsWith('GRAND TOTAL') ||
    s.startsWith('JUMLAH ') ||
    s.startsWith('REKAP ')
  );
}

type CtapSubheaderKind = 'client' | 'os' | 'setor' | 'tab' | null;

type CtapColumnMap = {
  -readonly [K in keyof typeof CTAP_COL]: number;
};

type CtapPairGroupKey =
  | 'tahap1'
  | 'tahap2'
  | 'tahap3'
  | 'tahap4'
  | 'tahap5'
  | 'tidakBergerak'
  | 'belumKetutup'
  | 'tidakFull'
  | 'belumBayar'
  | 'sulitKetemu'
  | 'belumTau'
  | 'kaburPindah'
  | 'baru'
  | 'senin'
  | 'selasa'
  | 'rabu'
  | 'kamis'
  | 'jumat'
  | 'khusus'
  | 'nonTopUp'
  | 'reguler'
  | 'pUmum'
  | 'pMikroBisnis'
  | 'pArta'
  | 'pRenovasi'
  | 'ppd'
  | 'pSanitasi';

function cleanHeaderText(val: unknown): string {
  const s = String(val ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s || /^COL_\d+$/i.test(s)) return '';
  return s;
}

function normalizeHeaderUpper(val: unknown): string {
  return cleanHeaderText(val).toUpperCase();
}

/**
 * Mengklasifikasikan sub-header baris bawah sheet CTAP.
 * Mengenali variasi penulisan seperti CLIEN / CLIENT / KLIEN
 * dan OSTANDNG / OTSTANDING / OUTSTANDING / OS, serta SETOR / TAB.
 */
function classifyCtapSubheader(val: unknown): CtapSubheaderKind {
  const upper = normalizeHeaderUpper(val);
  if (!upper) return null;

  const compact = upper.replace(/[^A-Z0-9]/g, '');
  if (!compact) return null;

  if (
    compact === 'SETOR' ||
    compact === 'SETORAN' ||
    compact === 'BAYAR' ||
    /\bSETOR(?:AN)?\b/.test(upper)
  ) {
    return 'setor';
  }

  if (
    compact === 'TAB' ||
    compact === 'TABUNGAN' ||
    /\bTAB(?:UNGAN)?\b/.test(upper)
  ) {
    return 'tab';
  }

  const isOsToken =
    compact === 'OS' ||
    compact === 'OSPAR' ||
    compact === 'RP' ||
    compact === 'RUPIAH' ||
    compact === 'NOMINAL' ||
    compact === 'SALDO' ||
    /O[UT]*ST[AEI]*ND/.test(compact) ||
    /OUTST/.test(compact) ||
    /OTST/.test(compact) ||
    /OSTND/.test(compact);

  const isClientToken =
    compact === 'CLIENT' ||
    compact === 'CLIEN' ||
    compact === 'CLIENTS' ||
    compact === 'CLNT' ||
    compact === 'CLN' ||
    compact === 'CLEN' ||
    compact === 'KLIEN' ||
    compact === 'KLIENS' ||
    compact === 'JMLCLIENT' ||
    compact === 'JMLCLIEN' ||
    compact === 'JUMLAHCLIENT' ||
    compact === 'JUMLAHCLIEN' ||
    compact === 'CLIENTPAR' ||
    compact === 'CLIENPAR' ||
    compact === 'ORANG' ||
    compact === 'ORG' ||
    compact === 'NASABAH' ||
    compact === 'QTY' ||
    /\b(CLIEN[TS]?|KLIEN[S]?|CLNT|CLEN)\b/.test(upper);

  if (isOsToken && !isClientToken) return 'os';
  if (isClientToken && !isOsToken) return 'client';
  if (isOsToken) return 'os';
  if (isClientToken) return 'client';

  return null;
}

function isSubheaderCell(val: unknown): boolean {
  if (classifyCtapSubheader(val) !== null) return true;
  const s = normalizeHeaderUpper(val);
  return s === 'JUMLAH' || s === 'NO' || s === 'NO.';
}

function matchCtapGroupKey(rawGroup: string): CtapPairGroupKey | 'total' | null {
  const upper = normalizeHeaderUpper(rawGroup);
  if (!upper) return null;

  const noQuotes = upper.replace(/[’`']/g, '');
  const compact = noQuotes.replace(/[^A-Z0-9]/g, '');

  // Minggu / Tahap 1 s/d 5
  const weekMatch = noQuotes.match(
    /\b(?:MINGGU|MGG|TAHAP|THP|WEEK)\s*(?:KE)?[\s.-]*([1-5])\b/
  );
  if (weekMatch) {
    return `tahap${weekMatch[1]}` as CtapPairGroupKey;
  }
  if (/^[TW]([1-5])$/.test(compact)) {
    return `tahap${compact[1]}` as CtapPairGroupKey;
  }

  // 8 Kondisi / Status PAR
  if (
    /\b(TIDAK|TDK)\s*(BER)?GERAK\b/.test(noQuotes) ||
    compact.includes('TIDAKBERGERAK') ||
    compact.includes('TDKBERGERAK')
  ) {
    return 'tidakBergerak';
  }
  if (
    /\b(BELUM|BLM)\s*(KE|TER)?TUTUP\b/.test(noQuotes) ||
    noQuotes.includes('KETUTUP') ||
    noQuotes.includes('TERTUTUP')
  ) {
    return 'belumKetutup';
  }
  if (
    /\b(TIDAK|TDK)\s*FULL?\b/.test(noQuotes) ||
    noQuotes.includes('MASIH NABUNG') ||
    /\bNABUNG\b/.test(noQuotes)
  ) {
    return 'tidakFull';
  }
  if (
    /\b(BELUM|BLM)\s*(BAYAR|BYR)\b/.test(noQuotes) ||
    compact.includes('BELUMBAYAR') ||
    compact.includes('BLMBAYAR')
  ) {
    return 'belumBayar';
  }
  if (
    /\b(SULIT|SUSAH)\s*(DI)?(KETEMU|TEMUI)\b/.test(noQuotes) ||
    noQuotes.includes('SULIT KETEMU')
  ) {
    return 'sulitKetemu';
  }
  if (
    /\b(BELUM|BLM|TIDAK|TDK)\s*(TAU|TAHU)\b/.test(noQuotes) ||
    compact === 'BELUMTAU' ||
    compact === 'BELUMTAHU'
  ) {
    return 'belumTau';
  }
  if (noQuotes.includes('KABUR') || noQuotes.includes('PINDAH')) {
    return 'kaburPindah';
  }
  if (/\bBARU\b/.test(noQuotes)) {
    return 'baru';
  }

  // 5 Hari (Senin - Jumat)
  if (/\bSENIN\b/.test(noQuotes) || noQuotes === 'SEN') return 'senin';
  if (/\bSELASA\b/.test(noQuotes) || noQuotes === 'SEL') return 'selasa';
  if (/\bRABU\b/.test(noQuotes) || noQuotes === 'RAB') return 'rabu';
  if (/\bKAMIS\b/.test(noQuotes) || noQuotes === 'KAM') return 'kamis';
  if (/\bJUMAT\b/.test(noQuotes) || noQuotes === 'JUM') return 'jumat';

  // 3 Kategori Top-Up / Reguler
  if (/\bNON[\s-]*TOP[\s-]*UP\b/.test(noQuotes) || /\bNON[\s-]*TOPUP\b/.test(noQuotes) || /\bNON[\s-]*TU\b/.test(noQuotes)) {
    return 'nonTopUp';
  }
  if (/\bKHUSUS\b/.test(noQuotes)) {
    return 'khusus';
  }
  if (/\bREGUL[AE]R\b/.test(noQuotes) || noQuotes === 'REG') {
    return 'reguler';
  }

  // 6 Produk Pinjaman
  if (
    (/\bP\.?\s*UMUM\b/.test(noQuotes) ||
      noQuotes === 'UMUM' ||
      noQuotes === 'PINJAMAN UMUM') &&
    !/\bNON[\s-]*UMUM\b/.test(noQuotes)
  ) {
    return 'pUmum';
  }
  if (
    /\b(?:P\.?\s*)?MIKRO(?:\s*BISNIS)?\b/.test(noQuotes) ||
    /\bP\.?\s*MB\b/.test(noQuotes) ||
    compact === 'PMB' ||
    compact === 'PMIKROBISNIS'
  ) {
    return 'pMikroBisnis';
  }
  if (/\b(?:P\.?\s*)?ARTA\b/.test(noQuotes) || compact === 'PARTA') {
    return 'pArta';
  }
  if (/\b(?:P\.?\s*)?RENOV(?:ASI)?\b/.test(noQuotes)) {
    return 'pRenovasi';
  }
  if (
    /\bP\.?\s*PD\b/.test(noQuotes) ||
    /\bPPD\b/.test(noQuotes) ||
    /\b(?:P\.?\s*)?PENDIDIKAN\b/.test(noQuotes)
  ) {
    return 'ppd';
  }
  if (
    /\b(?:P\.?\s*)?SANITASI\b/.test(noQuotes) ||
    /\bP\.?\s*SAN\b/.test(noQuotes)
  ) {
    return 'pSanitasi';
  }

  // Grup TOTAL (bisa muncul setelah Status PAR maupun setelah Kategori Top-Up/Reguler)
  if (
    /\bTOTAL\b/.test(noQuotes) ||
    noQuotes === 'JUMLAH' ||
    noQuotes === 'JML'
  ) {
    return 'total';
  }

  return null;
}

interface ResolvedPairCols {
  firstCol: number;
  secondCol: number;
  startCol: number;
  endCol: number;
}

interface CtapHeaderResolution {
  colMap: CtapColumnMap;
  dataStartRowIndex: number;
  detectedHeaderLayout: boolean;
  hasExplicitTotalStatus: boolean;
  hasExplicitTotalJenis: boolean;
}

function getHeaderMatrixFromRawRows(rawRows: GenericSheetRow[]): {
  headerRows: Array<{ excelRowIndex: number; cells: string[] }>;
  maxCols: number;
} {
  const headerRows: Array<{ excelRowIndex: number; cells: string[] }> = [];
  let maxCols = 0;

  const firstWithColHeaders = rawRows.find(
    (r) => Array.isArray(r._colHeaders) && r._colHeaders.length > 0
  );
  if (firstWithColHeaders && Array.isArray(firstWithColHeaders._colHeaders)) {
    const cells = firstWithColHeaders._colHeaders.map((h) => cleanHeaderText(h));
    maxCols = Math.max(maxCols, cells.length);
    headerRows.push({ excelRowIndex: 1, cells });
  }

  const maxCandidateInspect = Math.min(rawRows.length, 6);
  for (let i = 0; i < maxCandidateInspect; i++) {
    const row = rawRows[i];
    const rowIdx = typeof row._rowIndex === 'number' ? row._rowIndex : i + 2;
    if (rowIdx > 6) break;
    const cols = Array.isArray(row._cols) ? row._cols : [];
    const cells = cols.map((v) => cleanHeaderText(v));
    maxCols = Math.max(maxCols, cells.length);
    headerRows.push({ excelRowIndex: rowIdx, cells });
  }

  return { headerRows, maxCols };
}

function resolvePairColumnsInSpan(
  startCol: number,
  endCol: number,
  subTypes: CtapSubheaderKind[],
  expectedFirst: 'client' | 'setor',
  expectedSecond: 'os' | 'tab'
): { firstCol: number; secondCol: number } {
  let firstCol = -1;
  let secondCol = -1;

  for (let c = startCol; c <= endCol; c++) {
    const st = subTypes[c];
    if (st === expectedFirst && firstCol === -1) {
      firstCol = c;
    } else if (st === expectedSecond && secondCol === -1) {
      secondCol = c;
    }
  }

  if (firstCol !== -1 && secondCol !== -1) {
    return { firstCol, secondCol };
  }

  // Jika hanya salah satu sub-header terdeteksi dalam pasangan 2 kolom, pasangkan dengan kolom sebelahnya
  if (firstCol !== -1 && secondCol === -1) {
    for (let c = startCol; c <= endCol; c++) {
      if (c !== firstCol) {
        secondCol = c;
        break;
      }
    }
  } else if (secondCol !== -1 && firstCol === -1) {
    for (let c = startCol; c <= endCol; c++) {
      if (c !== secondCol) {
        firstCol = c;
        break;
      }
    }
  } else {
    firstCol = startCol;
    secondCol = endCol > startCol ? startCol + 1 : startCol + 1;
  }

  return { firstCol, secondCol };
}

/**
 * Memetakan kolom sheet CTAP secara dinamis berdasarkan header bertingkat
 * (Baris Header Grup + Baris Sub-header CLIENT/OUTSTANDING & SETOR/TAB).
 * Mencegah pergeseran 1 kolom maupun tertukarnya Client dan Outstanding
 * pada blok Status, Hari (Senin–Jumat), Kategori Top-Up/Reguler, dan Produk.
 */
function resolveCtapColumnMap(rawRows: GenericSheetRow[]): CtapHeaderResolution {
  const defaultMap: CtapColumnMap = { ...CTAP_COL };
  const { headerRows, maxCols } = getHeaderMatrixFromRawRows(rawRows);

  if (headerRows.length === 0 || maxCols === 0) {
    return {
      colMap: defaultMap,
      dataStartRowIndex: 3,
      detectedHeaderLayout: false,
      hasExplicitTotalStatus: true,
      hasExplicitTotalJenis: true,
    };
  }

  // 1. Cari baris sub-header (baris dengan jumlah sel SETOR/TAB/CLIEN/CLIENT/OSTANDNG/OTSTANDING/OUTSTANDING terbanyak)
  let subHeaderIdx = -1;
  let bestSubScore = 0;
  headerRows.forEach((hr, idx) => {
    let score = 0;
    for (let c = 0; c < hr.cells.length; c++) {
      if (classifyCtapSubheader(hr.cells[c]) !== null) {
        score += 1;
      }
    }
    if (score >= 4 && score > bestSubScore) {
      bestSubScore = score;
      subHeaderIdx = idx;
    }
  });

  if (subHeaderIdx < 1) {
    return {
      colMap: defaultMap,
      dataStartRowIndex: 3,
      detectedHeaderLayout: false,
      hasExplicitTotalStatus: true,
      hasExplicitTotalJenis: true,
    };
  }

  const subRow = headerRows[subHeaderIdx];
  const groupRow = headerRows[subHeaderIdx - 1];
  const subTypes: CtapSubheaderKind[] = Array.from({ length: maxCols }, (_, c) =>
    classifyCtapSubheader(subRow.cells[c] ?? '')
  );

  // 2. Identifikasi kolom identitas & ringkasan kiri (No, Nama Staf, Rek PAR, Agt PAR) dari semua baris header
  const resolved: CtapColumnMap = { ...defaultMap };
  const singleColDetected: Partial<
    Record<'no' | 'namaStaf' | 'jmlRekeningPar' | 'jmlAnggotaPar', number>
  > = {};

  for (let c = 0; c < Math.min(maxCols, 10); c++) {
    const combinedLabels = headerRows
      .slice(0, subHeaderIdx + 1)
      .map((hr) => normalizeHeaderUpper(hr.cells[c] ?? ''))
      .filter(Boolean);
    const joined = combinedLabels.join(' ');
    if (!joined) continue;

    if (
      singleColDetected.no === undefined &&
      (combinedLabels.some((l) => l === 'NO' || l === 'NO.') || /\bNO\.?\b/.test(joined)) &&
      !joined.includes('NAMA') &&
      !joined.includes('TOP')
    ) {
      singleColDetected.no = c;
    } else if (
      singleColDetected.namaStaf === undefined &&
      (/\bNAMA\b/.test(joined) ||
        /\bSAF\b/.test(joined) ||
        /\bSTAF[F]?\b/.test(joined) ||
        /\bOFFICER\b/.test(joined))
    ) {
      singleColDetected.namaStaf = c;
    } else if (
      singleColDetected.jmlRekeningPar === undefined &&
      (/\bREK(?:ENING)?\b/.test(joined) && (/\bPAR\b/.test(joined) || /\bJ(?:U?ML|UMLAH)\b/.test(joined)))
    ) {
      singleColDetected.jmlRekeningPar = c;
    } else if (
      singleColDetected.jmlAnggotaPar === undefined &&
      (/\b(AGT|ANGGOTA)\b/.test(joined) && (/\bPAR\b/.test(joined) || /\bJ(?:U?ML|UMLAH)\b/.test(joined)))
    ) {
      singleColDetected.jmlAnggotaPar = c;
    }
  }

  if (singleColDetected.no !== undefined) resolved.no = singleColDetected.no;
  if (singleColDetected.namaStaf !== undefined) resolved.namaStaf = singleColDetected.namaStaf;
  if (singleColDetected.jmlRekeningPar !== undefined) {
    resolved.jmlRekeningPar = singleColDetected.jmlRekeningPar;
  }
  if (singleColDetected.jmlAnggotaPar !== undefined) {
    resolved.jmlAnggotaPar = singleColDetected.jmlAnggotaPar;
  }

  // 3. Bangun blok rentang (span) untuk setiap header grup pada groupRow (mengatasi sel merge maupun non-merge)
  interface RawGroupSpan {
    label: string;
    key: CtapPairGroupKey | 'total' | null;
    startCol: number;
    endCol: number;
  }

  const rawAnchors: Array<{ col: number; label: string }> = [];
  for (let c = 0; c < maxCols; c++) {
    const label = cleanHeaderText(groupRow.cells[c] ?? '');
    if (label) {
      rawAnchors.push({ col: c, label });
    }
  }

  // Gabungkan kolom bersebelahan dengan teks grup identik (misal file tidak di-merge)
  const mergedAnchors: Array<{ startCol: number; endCol: number; label: string }> = [];
  for (const anchor of rawAnchors) {
    const prev = mergedAnchors[mergedAnchors.length - 1];
    if (
      prev &&
      prev.endCol + 1 === anchor.col &&
      normalizeHeaderUpper(prev.label) === normalizeHeaderUpper(anchor.label)
    ) {
      prev.endCol = anchor.col;
    } else {
      mergedAnchors.push({
        startCol: anchor.col,
        endCol: anchor.col,
        label: anchor.label,
      });
    }
  }

  const groupSpans: RawGroupSpan[] = [];
  const claimedCols = new Set<number>();

  for (let i = 0; i < mergedAnchors.length; i++) {
    const curr = mergedAnchors[i];
    const nextAnchorStart =
      i + 1 < mergedAnchors.length ? mergedAnchors[i + 1].startCol : maxCols;
    const key = matchCtapGroupKey(curr.label);

    let startCol = curr.startCol;
    let endCol = curr.endCol;

    if (key !== null) {
      const isTahap = key.startsWith('tahap');
      const expectedFirst: 'client' | 'setor' = isTahap ? 'setor' : 'client';
      const expectedSecond: 'os' | 'tab' = isTahap ? 'tab' : 'os';

      // Kasus 1: teks grup berada di kolom kanan dari pasangan 2 kolom (sub-header adalah OS/Tab, sedangkan kolom kiri kosong & belum diklaim serta sub-headernya Client/Setor)
      const currSub = subTypes[startCol];
      if (
        endCol === startCol &&
        currSub === expectedSecond &&
        startCol > 0 &&
        !claimedCols.has(startCol - 1) &&
        cleanHeaderText(groupRow.cells[startCol - 1] ?? '') === '' &&
        subTypes[startCol - 1] === expectedFirst
      ) {
        startCol = startCol - 1;
      }

      // Kasus 2 (baku Excel merge): teks grup di kolom kiri, perluas ke kanan 1 kolom bila kolom kanan masih dalam batas anchor berikutnya
      if (endCol === startCol && startCol + 1 < nextAnchorStart) {
        const nextSub = subTypes[startCol + 1];
        const nextRawSub = cleanHeaderText(subRow.cells[startCol + 1] ?? '');

        if (
          nextSub === expectedFirst ||
          nextSub === expectedSecond ||
          (currSub !== null && nextRawSub !== '')
        ) {
          endCol = startCol + 1;
        }
      }

      // Kasus 3: fallback kiri jika kanan adalah anchor baru atau kosong, sedangkan kiri kosong & belum diklaim
      if (
        endCol === startCol &&
        startCol > 0 &&
        !claimedCols.has(startCol - 1) &&
        cleanHeaderText(groupRow.cells[startCol - 1] ?? '') === ''
      ) {
        const leftSub = subTypes[startCol - 1];
        if (
          (leftSub === expectedFirst && currSub === expectedSecond) ||
          (leftSub === expectedSecond && currSub === expectedFirst)
        ) {
          startCol = startCol - 1;
        }
      }

      // Pastikan rentang minimal 2 kolom jika kolom kanan masih kosong di baris grup dan memiliki sub-header
      if (endCol === startCol && startCol + 1 < nextAnchorStart) {
        const nextHasSub = cleanHeaderText(subRow.cells[startCol + 1] ?? '') !== '';
        if (nextHasSub) {
          endCol = startCol + 1;
        }
      }

      for (let c = startCol; c <= endCol; c++) {
        claimedCols.add(c);
      }
    }

    groupSpans.push({
      label: curr.label,
      key,
      startCol,
      endCol,
    });
  }

  const matchedPairs = new Map<CtapPairGroupKey, ResolvedPairCols>();
  const totalCandidates: ResolvedPairCols[] = [];

  for (const span of groupSpans) {
    if (!span.key) continue;
    const isTahap = span.key !== 'total' && span.key.startsWith('tahap');
    const pair = resolvePairColumnsInSpan(
      span.startCol,
      span.endCol,
      subTypes,
      isTahap ? 'setor' : 'client',
      isTahap ? 'tab' : 'os'
    );

    const entry: ResolvedPairCols = {
      firstCol: pair.firstCol,
      secondCol: pair.secondCol,
      startCol: span.startCol,
      endCol: span.endCol,
    };

    if (span.key === 'total') {
      totalCandidates.push(entry);
    } else if (!matchedPairs.has(span.key)) {
      matchedPairs.set(span.key, entry);
    }
  }

  // Fallback khusus untuk 5 pasangan SETOR/TAB berurutan jika header grup tahap hanya berupa angka/romawi
  const setorTabPairs: Array<{ setorCol: number; tabCol: number }> = [];
  for (let c = 0; c < maxCols - 1; c++) {
    if (subTypes[c] === 'setor' && subTypes[c + 1] === 'tab') {
      setorTabPairs.push({ setorCol: c, tabCol: c + 1 });
      c += 1;
    } else if (subTypes[c] === 'tab' && subTypes[c + 1] === 'setor') {
      setorTabPairs.push({ setorCol: c + 1, tabCol: c });
      c += 1;
    }
  }
  const tahapKeys: CtapPairGroupKey[] = [
    'tahap1',
    'tahap2',
    'tahap3',
    'tahap4',
    'tahap5',
  ];
  tahapKeys.forEach((tk, idx) => {
    if (!matchedPairs.has(tk) && setorTabPairs[idx]) {
      const st = setorTabPairs[idx];
      matchedPairs.set(tk, {
        firstCol: st.setorCol,
        secondCol: st.tabCol,
        startCol: Math.min(st.setorCol, st.tabCol),
        endCol: Math.max(st.setorCol, st.tabCol),
      });
    }
  });

  if (matchedPairs.size < 5) {
    return {
      colMap: defaultMap,
      dataStartRowIndex: subRow.excelRowIndex + 1,
      detectedHeaderLayout: false,
      hasExplicitTotalStatus: true,
      hasExplicitTotalJenis: true,
    };
  }

  // 4. Terapkan pemetaan pasangan yang terdeteksi
  const pairToFields: Record<
    CtapPairGroupKey,
    [keyof typeof CTAP_COL, keyof typeof CTAP_COL]
  > = {
    tahap1: ['tahap1Setor', 'tahap1Tab'],
    tahap2: ['tahap2Setor', 'tahap2Tab'],
    tahap3: ['tahap3Setor', 'tahap3Tab'],
    tahap4: ['tahap4Setor', 'tahap4Tab'],
    tahap5: ['tahap5Setor', 'tahap5Tab'],
    tidakBergerak: ['tidakBergerakClient', 'tidakBergerakOs'],
    belumKetutup: ['belumKetutupClient', 'belumKetutupOs'],
    tidakFull: ['tidakFullClient', 'tidakFullOs'],
    belumBayar: ['belumBayarClient', 'belumBayarOs'],
    sulitKetemu: ['sulitKetemuClient', 'sulitKetemuOs'],
    belumTau: ['belumTauClient', 'belumTauOs'],
    kaburPindah: ['kaburPindahClient', 'kaburPindahOs'],
    baru: ['baruClient', 'baruOs'],
    senin: ['seninClient', 'seninOs'],
    selasa: ['selasaClient', 'selasaOs'],
    rabu: ['rabuClient', 'rabuOs'],
    kamis: ['kamisClient', 'kamisOs'],
    jumat: ['jumatClient', 'jumatOs'],
    khusus: ['khususClient', 'khususOs'],
    nonTopUp: ['nonTopUpClient', 'nonTopUpOs'],
    reguler: ['regulerClient', 'regulerOs'],
    pUmum: ['pUmumClient', 'pUmumOs'],
    pMikroBisnis: ['pMikroBisnisClient', 'pMikroBisnisOs'],
    pArta: ['pArtaClient', 'pArtaOs'],
    pRenovasi: ['pRenovasiClient', 'pRenovasiOs'],
    ppd: ['ppdClient', 'ppdOs'],
    pSanitasi: ['pSanitasiClient', 'pSanitasiOs'],
  };

  (Object.keys(pairToFields) as CtapPairGroupKey[]).forEach((groupKey) => {
    const [firstField, secondField] = pairToFields[groupKey];
    const matched = matchedPairs.get(groupKey);
    if (matched) {
      resolved[firstField] = matched.firstCol;
      resolved[secondField] = matched.secondCol;
    } else {
      resolved[firstField] = -1;
      resolved[secondField] = -1;
    }
  });

  // 5. Petakan TOTAL Status PAR dan TOTAL Kategori Top-Up/Reguler berdasarkan posisi relatif antar blok
  const statusCols = [
    'tidakBergerak',
    'belumKetutup',
    'tidakFull',
    'belumBayar',
    'sulitKetemu',
    'belumTau',
    'kaburPindah',
    'baru',
  ]
    .map((k) => matchedPairs.get(k as CtapPairGroupKey)?.endCol ?? -1)
    .filter((c) => c >= 0);
  const maxStatusCol = statusCols.length > 0 ? Math.max(...statusCols) : -1;

  const dayCols = ['senin', 'selasa', 'rabu', 'kamis', 'jumat']
    .map((k) => matchedPairs.get(k as CtapPairGroupKey)?.startCol ?? -1)
    .filter((c) => c >= 0);
  const minDayCol = dayCols.length > 0 ? Math.min(...dayCols) : Number.POSITIVE_INFINITY;

  const jenisEndCols = ['khusus', 'nonTopUp', 'reguler']
    .map((k) => matchedPairs.get(k as CtapPairGroupKey)?.endCol ?? -1)
    .filter((c) => c >= 0);
  const maxJenisCol = jenisEndCols.length > 0 ? Math.max(...jenisEndCols) : -1;

  const productStartCols = [
    'pUmum',
    'pMikroBisnis',
    'pArta',
    'pRenovasi',
    'ppd',
    'pSanitasi',
  ]
    .map((k) => matchedPairs.get(k as CtapPairGroupKey)?.startCol ?? -1)
    .filter((c) => c >= 0);
  const minProductCol =
    productStartCols.length > 0
      ? Math.min(...productStartCols)
      : Number.POSITIVE_INFINITY;

  const statusTotalMatch =
    maxStatusCol >= 0
      ? totalCandidates.find(
          (tc) => tc.startCol > maxStatusCol && tc.endCol < minDayCol
        )
      : undefined;
  const jenisTotalMatch =
    maxJenisCol >= 0
      ? totalCandidates.find(
          (tc) =>
            tc !== statusTotalMatch &&
            tc.startCol > maxJenisCol &&
            tc.endCol < minProductCol
        )
      : undefined;

  let hasExplicitTotalStatus = false;
  if (statusTotalMatch) {
    resolved.totalStatusClient = statusTotalMatch.firstCol;
    resolved.totalStatusOs = statusTotalMatch.secondCol;
    hasExplicitTotalStatus = true;
  } else {
    resolved.totalStatusClient = -1;
    resolved.totalStatusOs = -1;
  }

  let hasExplicitTotalJenis = false;
  if (jenisTotalMatch) {
    resolved.totalJenisClient = jenisTotalMatch.firstCol;
    resolved.totalJenisOs = jenisTotalMatch.secondCol;
    hasExplicitTotalJenis = true;
  } else {
    resolved.totalJenisClient = -1;
    resolved.totalJenisOs = -1;
  }

  return {
    colMap: resolved,
    dataStartRowIndex: subRow.excelRowIndex + 1,
    detectedHeaderLayout: true,
    hasExplicitTotalStatus,
    hasExplicitTotalJenis,
  };
}

export function extractDetailParRows(rawRows: GenericSheetRow[]): DetailParStaffRow[] {
  if (!Array.isArray(rawRows) || rawRows.length === 0) return [];

  const {
    colMap,
    dataStartRowIndex,
    hasExplicitTotalStatus,
    hasExplicitTotalJenis,
  } = resolveCtapColumnMap(rawRows);

  const result: DetailParStaffRow[] = [];

  rawRows.forEach((row, idx) => {
    // Lewati baris header bertingkat CTAP (umumnya Baris 1 & Baris 2, atau sesuai hasil deteksi header)
    if (typeof row._rowIndex === 'number' && row._rowIndex < dataStartRowIndex) {
      return;
    }

    const cols = Array.isArray(row._cols) ? row._cols : [];
    if (cols.length <= colMap.namaStaf) return;

    const namaRaw = String(cols[colMap.namaStaf] ?? '')
      .replace(/\u00A0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();

    if (isNonStaffHeaderOrTotal(namaRaw)) return;

    // Guard against subheader rows when _rowIndex is missing from older cache
    if (
      (colMap.tahap1Setor >= 0 && isSubheaderCell(cols[colMap.tahap1Setor])) ||
      (colMap.tahap1Tab >= 0 && isSubheaderCell(cols[colMap.tahap1Tab])) ||
      (colMap.tidakBergerakClient >= 0 &&
        isSubheaderCell(cols[colMap.tidakBergerakClient])) ||
      (colMap.tidakBergerakOs >= 0 &&
        isSubheaderCell(cols[colMap.tidakBergerakOs])) ||
      (colMap.seninClient >= 0 && isSubheaderCell(cols[colMap.seninClient])) ||
      (colMap.seninOs >= 0 && isSubheaderCell(cols[colMap.seninOs]))
    ) {
      return;
    }

    const noVal = colMap.no >= 0 ? String(cols[colMap.no] ?? '').trim() : '';
    const n = (colIdx: number) =>
      colIdx >= 0 && colIdx < cols.length ? parseParNumericValue(cols[colIdx]) : 0;

    const tahap1Setor = n(colMap.tahap1Setor);
    const tahap1Tab = n(colMap.tahap1Tab);
    const tahap2Setor = n(colMap.tahap2Setor);
    const tahap2Tab = n(colMap.tahap2Tab);
    const tahap3Setor = n(colMap.tahap3Setor);
    const tahap3Tab = n(colMap.tahap3Tab);
    const tahap4Setor = n(colMap.tahap4Setor);
    const tahap4Tab = n(colMap.tahap4Tab);
    const tahap5Setor = n(colMap.tahap5Setor);
    const tahap5Tab = n(colMap.tahap5Tab);

    const tidakBergerakClient = n(colMap.tidakBergerakClient);
    const tidakBergerakOs = n(colMap.tidakBergerakOs);
    const belumKetutupClient = n(colMap.belumKetutupClient);
    const belumKetutupOs = n(colMap.belumKetutupOs);
    const tidakFullClient = n(colMap.tidakFullClient);
    const tidakFullOs = n(colMap.tidakFullOs);
    const belumBayarClient = n(colMap.belumBayarClient);
    const belumBayarOs = n(colMap.belumBayarOs);
    const sulitKetemuClient = n(colMap.sulitKetemuClient);
    const sulitKetemuOs = n(colMap.sulitKetemuOs);
    const belumTauClient = n(colMap.belumTauClient);
    const belumTauOs = n(colMap.belumTauOs);
    const kaburPindahClient = n(colMap.kaburPindahClient);
    const kaburPindahOs = n(colMap.kaburPindahOs);
    const baruClient = n(colMap.baruClient);
    const baruOs = n(colMap.baruOs);

    const sumStatusClient =
      tidakBergerakClient +
      belumKetutupClient +
      tidakFullClient +
      belumBayarClient +
      sulitKetemuClient +
      belumTauClient +
      kaburPindahClient +
      baruClient;
    const sumStatusOs =
      tidakBergerakOs +
      belumKetutupOs +
      tidakFullOs +
      belumBayarOs +
      sulitKetemuOs +
      belumTauOs +
      kaburPindahOs +
      baruOs;

    const totalStatusClient = hasExplicitTotalStatus
      ? n(colMap.totalStatusClient)
      : sumStatusClient;
    const totalStatusOs = hasExplicitTotalStatus
      ? n(colMap.totalStatusOs)
      : sumStatusOs;

    const khususClient = n(colMap.khususClient);
    const khususOs = n(colMap.khususOs);
    const nonTopUpClient = n(colMap.nonTopUpClient);
    const nonTopUpOs = n(colMap.nonTopUpOs);
    const regulerClient = n(colMap.regulerClient);
    const regulerOs = n(colMap.regulerOs);

    const totalJenisClient = hasExplicitTotalJenis
      ? n(colMap.totalJenisClient)
      : khususClient + nonTopUpClient + regulerClient;
    const totalJenisOs = hasExplicitTotalJenis
      ? n(colMap.totalJenisOs)
      : khususOs + nonTopUpOs + regulerOs;

    result.push({
      rowKey: `${idx}_${namaRaw}`,
      no: noVal || String(result.length + 1),
      namaStaf: namaRaw,
      jmlRekeningPar: n(colMap.jmlRekeningPar),
      jmlAnggotaPar: n(colMap.jmlAnggotaPar),
      tahap1Setor,
      tahap1Tab,
      tahap2Setor,
      tahap2Tab,
      tahap3Setor,
      tahap3Tab,
      tahap4Setor,
      tahap4Tab,
      tahap5Setor,
      tahap5Tab,
      totalSetor: tahap1Setor + tahap2Setor + tahap3Setor + tahap4Setor + tahap5Setor,
      totalTab: tahap1Tab + tahap2Tab + tahap3Tab + tahap4Tab + tahap5Tab,
      tidakBergerakClient,
      tidakBergerakOs,
      belumKetutupClient,
      belumKetutupOs,
      tidakFullClient,
      tidakFullOs,
      belumBayarClient,
      belumBayarOs,
      sulitKetemuClient,
      sulitKetemuOs,
      belumTauClient,
      belumTauOs,
      kaburPindahClient,
      kaburPindahOs,
      baruClient,
      baruOs,
      totalStatusClient,
      totalStatusOs,
      seninClient: n(colMap.seninClient),
      seninOs: n(colMap.seninOs),
      selasaClient: n(colMap.selasaClient),
      selasaOs: n(colMap.selasaOs),
      rabuClient: n(colMap.rabuClient),
      rabuOs: n(colMap.rabuOs),
      kamisClient: n(colMap.kamisClient),
      kamisOs: n(colMap.kamisOs),
      jumatClient: n(colMap.jumatClient),
      jumatOs: n(colMap.jumatOs),
      khususClient,
      khususOs,
      nonTopUpClient,
      nonTopUpOs,
      regulerClient,
      regulerOs,
      totalJenisClient,
      totalJenisOs,
      pUmumClient: n(colMap.pUmumClient),
      pUmumOs: n(colMap.pUmumOs),
      pMikroBisnisClient: n(colMap.pMikroBisnisClient),
      pMikroBisnisOs: n(colMap.pMikroBisnisOs),
      pArtaClient: n(colMap.pArtaClient),
      pArtaOs: n(colMap.pArtaOs),
      pRenovasiClient: n(colMap.pRenovasiClient),
      pRenovasiOs: n(colMap.pRenovasiOs),
      ppdClient: n(colMap.ppdClient),
      ppdOs: n(colMap.ppdOs),
      pSanitasiClient: n(colMap.pSanitasiClient),
      pSanitasiOs: n(colMap.pSanitasiOs),
    });
  });

  return result;
}

export function sumDetailParRows(
  rows: DetailParStaffRow[]
): Omit<DetailParStaffRow, 'rowKey' | 'no' | 'namaStaf'> {
  return rows.reduce(
    (acc, r) => ({
      jmlRekeningPar: acc.jmlRekeningPar + r.jmlRekeningPar,
      jmlAnggotaPar: acc.jmlAnggotaPar + r.jmlAnggotaPar,
      tahap1Setor: acc.tahap1Setor + r.tahap1Setor,
      tahap1Tab: acc.tahap1Tab + r.tahap1Tab,
      tahap2Setor: acc.tahap2Setor + r.tahap2Setor,
      tahap2Tab: acc.tahap2Tab + r.tahap2Tab,
      tahap3Setor: acc.tahap3Setor + r.tahap3Setor,
      tahap3Tab: acc.tahap3Tab + r.tahap3Tab,
      tahap4Setor: acc.tahap4Setor + r.tahap4Setor,
      tahap4Tab: acc.tahap4Tab + r.tahap4Tab,
      tahap5Setor: acc.tahap5Setor + r.tahap5Setor,
      tahap5Tab: acc.tahap5Tab + r.tahap5Tab,
      totalSetor: acc.totalSetor + r.totalSetor,
      totalTab: acc.totalTab + r.totalTab,
      tidakBergerakClient: acc.tidakBergerakClient + r.tidakBergerakClient,
      tidakBergerakOs: acc.tidakBergerakOs + r.tidakBergerakOs,
      belumKetutupClient: acc.belumKetutupClient + r.belumKetutupClient,
      belumKetutupOs: acc.belumKetutupOs + r.belumKetutupOs,
      tidakFullClient: acc.tidakFullClient + r.tidakFullClient,
      tidakFullOs: acc.tidakFullOs + r.tidakFullOs,
      belumBayarClient: acc.belumBayarClient + r.belumBayarClient,
      belumBayarOs: acc.belumBayarOs + r.belumBayarOs,
      sulitKetemuClient: acc.sulitKetemuClient + r.sulitKetemuClient,
      sulitKetemuOs: acc.sulitKetemuOs + r.sulitKetemuOs,
      belumTauClient: acc.belumTauClient + r.belumTauClient,
      belumTauOs: acc.belumTauOs + r.belumTauOs,
      kaburPindahClient: acc.kaburPindahClient + r.kaburPindahClient,
      kaburPindahOs: acc.kaburPindahOs + r.kaburPindahOs,
      baruClient: acc.baruClient + r.baruClient,
      baruOs: acc.baruOs + r.baruOs,
      totalStatusClient: acc.totalStatusClient + r.totalStatusClient,
      totalStatusOs: acc.totalStatusOs + r.totalStatusOs,
      seninClient: acc.seninClient + r.seninClient,
      seninOs: acc.seninOs + r.seninOs,
      selasaClient: acc.selasaClient + r.selasaClient,
      selasaOs: acc.selasaOs + r.selasaOs,
      rabuClient: acc.rabuClient + r.rabuClient,
      rabuOs: acc.rabuOs + r.rabuOs,
      kamisClient: acc.kamisClient + r.kamisClient,
      kamisOs: acc.kamisOs + r.kamisOs,
      jumatClient: acc.jumatClient + r.jumatClient,
      jumatOs: acc.jumatOs + r.jumatOs,
      khususClient: acc.khususClient + r.khususClient,
      khususOs: acc.khususOs + r.khususOs,
      nonTopUpClient: acc.nonTopUpClient + r.nonTopUpClient,
      nonTopUpOs: acc.nonTopUpOs + r.nonTopUpOs,
      regulerClient: acc.regulerClient + r.regulerClient,
      regulerOs: acc.regulerOs + r.regulerOs,
      totalJenisClient: acc.totalJenisClient + r.totalJenisClient,
      totalJenisOs: acc.totalJenisOs + r.totalJenisOs,
      pUmumClient: acc.pUmumClient + r.pUmumClient,
      pUmumOs: acc.pUmumOs + r.pUmumOs,
      pMikroBisnisClient: acc.pMikroBisnisClient + r.pMikroBisnisClient,
      pMikroBisnisOs: acc.pMikroBisnisOs + r.pMikroBisnisOs,
      pArtaClient: acc.pArtaClient + r.pArtaClient,
      pArtaOs: acc.pArtaOs + r.pArtaOs,
      pRenovasiClient: acc.pRenovasiClient + r.pRenovasiClient,
      pRenovasiOs: acc.pRenovasiOs + r.pRenovasiOs,
      ppdClient: acc.ppdClient + r.ppdClient,
      ppdOs: acc.ppdOs + r.ppdOs,
      pSanitasiClient: acc.pSanitasiClient + r.pSanitasiClient,
      pSanitasiOs: acc.pSanitasiOs + r.pSanitasiOs,
    }),
    {
      jmlRekeningPar: 0,
      jmlAnggotaPar: 0,
      tahap1Setor: 0,
      tahap1Tab: 0,
      tahap2Setor: 0,
      tahap2Tab: 0,
      tahap3Setor: 0,
      tahap3Tab: 0,
      tahap4Setor: 0,
      tahap4Tab: 0,
      tahap5Setor: 0,
      tahap5Tab: 0,
      totalSetor: 0,
      totalTab: 0,
      tidakBergerakClient: 0,
      tidakBergerakOs: 0,
      belumKetutupClient: 0,
      belumKetutupOs: 0,
      tidakFullClient: 0,
      tidakFullOs: 0,
      belumBayarClient: 0,
      belumBayarOs: 0,
      sulitKetemuClient: 0,
      sulitKetemuOs: 0,
      belumTauClient: 0,
      belumTauOs: 0,
      kaburPindahClient: 0,
      kaburPindahOs: 0,
      baruClient: 0,
      baruOs: 0,
      totalStatusClient: 0,
      totalStatusOs: 0,
      seninClient: 0,
      seninOs: 0,
      selasaClient: 0,
      selasaOs: 0,
      rabuClient: 0,
      rabuOs: 0,
      kamisClient: 0,
      kamisOs: 0,
      jumatClient: 0,
      jumatOs: 0,
      khususClient: 0,
      khususOs: 0,
      nonTopUpClient: 0,
      nonTopUpOs: 0,
      regulerClient: 0,
      regulerOs: 0,
      totalJenisClient: 0,
      totalJenisOs: 0,
      pUmumClient: 0,
      pUmumOs: 0,
      pMikroBisnisClient: 0,
      pMikroBisnisOs: 0,
      pArtaClient: 0,
      pArtaOs: 0,
      pRenovasiClient: 0,
      pRenovasiOs: 0,
      ppdClient: 0,
      ppdOs: 0,
      pSanitasiClient: 0,
      pSanitasiOs: 0,
    }
  );
}

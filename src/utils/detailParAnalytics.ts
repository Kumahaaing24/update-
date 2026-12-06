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

function isSubheaderCell(val: unknown): boolean {
  const s = String(val || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  return (
    s === 'SETOR' ||
    s === 'TAB' ||
    s === 'CLIENT' ||
    s === 'OUTSTANDING' ||
    s === 'OS' ||
    s === 'JUMLAH' ||
    s === 'NO'
  );
}

export function extractDetailParRows(rawRows: GenericSheetRow[]): DetailParStaffRow[] {
  if (!Array.isArray(rawRows) || rawRows.length === 0) return [];

  const result: DetailParStaffRow[] = [];

  rawRows.forEach((row, idx) => {
    // Sheet CTAP: Baris 1 & Baris 2 adalah Header, Baris 3 ke bawah adalah data staf
    if (typeof row._rowIndex === 'number' && row._rowIndex < 3) {
      return;
    }

    const cols = Array.isArray(row._cols) ? row._cols : [];
    if (cols.length <= CTAP_COL.namaStaf) return;

    const namaRaw = String(cols[CTAP_COL.namaStaf] ?? '')
      .replace(/\u00A0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();

    if (isNonStaffHeaderOrTotal(namaRaw)) return;

    // Guard against row-2 subheader rows when _rowIndex is missing from older cache
    if (
      isSubheaderCell(cols[CTAP_COL.tahap1Setor]) ||
      isSubheaderCell(cols[CTAP_COL.tahap1Tab]) ||
      isSubheaderCell(cols[CTAP_COL.tidakBergerakClient]) ||
      isSubheaderCell(cols[CTAP_COL.tidakBergerakOs])
    ) {
      return;
    }

    const noVal = String(cols[CTAP_COL.no] ?? '').trim();
    const n = (colIdx: number) => parseParNumericValue(cols[colIdx]);

    const tahap1Setor = n(CTAP_COL.tahap1Setor);
    const tahap1Tab = n(CTAP_COL.tahap1Tab);
    const tahap2Setor = n(CTAP_COL.tahap2Setor);
    const tahap2Tab = n(CTAP_COL.tahap2Tab);
    const tahap3Setor = n(CTAP_COL.tahap3Setor);
    const tahap3Tab = n(CTAP_COL.tahap3Tab);
    const tahap4Setor = n(CTAP_COL.tahap4Setor);
    const tahap4Tab = n(CTAP_COL.tahap4Tab);
    const tahap5Setor = n(CTAP_COL.tahap5Setor);
    const tahap5Tab = n(CTAP_COL.tahap5Tab);

    result.push({
      rowKey: `${idx}_${namaRaw}`,
      no: noVal || String(result.length + 1),
      namaStaf: namaRaw,
      jmlRekeningPar: n(CTAP_COL.jmlRekeningPar),
      jmlAnggotaPar: n(CTAP_COL.jmlAnggotaPar),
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
      tidakBergerakClient: n(CTAP_COL.tidakBergerakClient),
      tidakBergerakOs: n(CTAP_COL.tidakBergerakOs),
      belumKetutupClient: n(CTAP_COL.belumKetutupClient),
      belumKetutupOs: n(CTAP_COL.belumKetutupOs),
      tidakFullClient: n(CTAP_COL.tidakFullClient),
      tidakFullOs: n(CTAP_COL.tidakFullOs),
      belumBayarClient: n(CTAP_COL.belumBayarClient),
      belumBayarOs: n(CTAP_COL.belumBayarOs),
      sulitKetemuClient: n(CTAP_COL.sulitKetemuClient),
      sulitKetemuOs: n(CTAP_COL.sulitKetemuOs),
      belumTauClient: n(CTAP_COL.belumTauClient),
      belumTauOs: n(CTAP_COL.belumTauOs),
      kaburPindahClient: n(CTAP_COL.kaburPindahClient),
      kaburPindahOs: n(CTAP_COL.kaburPindahOs),
      baruClient: n(CTAP_COL.baruClient),
      baruOs: n(CTAP_COL.baruOs),
      totalStatusClient: n(CTAP_COL.totalStatusClient),
      totalStatusOs: n(CTAP_COL.totalStatusOs),
      seninClient: n(CTAP_COL.seninClient),
      seninOs: n(CTAP_COL.seninOs),
      selasaClient: n(CTAP_COL.selasaClient),
      selasaOs: n(CTAP_COL.selasaOs),
      rabuClient: n(CTAP_COL.rabuClient),
      rabuOs: n(CTAP_COL.rabuOs),
      kamisClient: n(CTAP_COL.kamisClient),
      kamisOs: n(CTAP_COL.kamisOs),
      jumatClient: n(CTAP_COL.jumatClient),
      jumatOs: n(CTAP_COL.jumatOs),
      khususClient: n(CTAP_COL.khususClient),
      khususOs: n(CTAP_COL.khususOs),
      nonTopUpClient: n(CTAP_COL.nonTopUpClient),
      nonTopUpOs: n(CTAP_COL.nonTopUpOs),
      regulerClient: n(CTAP_COL.regulerClient),
      regulerOs: n(CTAP_COL.regulerOs),
      totalJenisClient: n(CTAP_COL.totalJenisClient),
      totalJenisOs: n(CTAP_COL.totalJenisOs),
      pUmumClient: n(CTAP_COL.pUmumClient),
      pUmumOs: n(CTAP_COL.pUmumOs),
      pMikroBisnisClient: n(CTAP_COL.pMikroBisnisClient),
      pMikroBisnisOs: n(CTAP_COL.pMikroBisnisOs),
      pArtaClient: n(CTAP_COL.pArtaClient),
      pArtaOs: n(CTAP_COL.pArtaOs),
      pRenovasiClient: n(CTAP_COL.pRenovasiClient),
      pRenovasiOs: n(CTAP_COL.pRenovasiOs),
      ppdClient: n(CTAP_COL.ppdClient),
      ppdOs: n(CTAP_COL.ppdOs),
      pSanitasiClient: n(CTAP_COL.pSanitasiClient),
      pSanitasiOs: n(CTAP_COL.pSanitasiOs),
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

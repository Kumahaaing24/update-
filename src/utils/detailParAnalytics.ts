import type { GenericSheetRow } from '../types/branch';
import { isSummaryRow } from './excelParser';

export const DETAIL_PAR_COL = {
  no: 52, // BA
  namaStaf: 53, // BB
  // BC (54) TEAM intentionally ignored
  jmlRekeningPar: 55, // BD
  jmlAnggotaPar: 56, // BE
  tahap1Setor: 57, // BF
  tahap1Tab: 58, // BG
  tahap2Setor: 59, // BH
  tahap2Tab: 60, // BI
  tahap3Setor: 61, // BJ
  tahap3Tab: 62, // BK
  tahap4Setor: 63, // BL
  tahap4Tab: 64, // BM
  tahap5Setor: 65, // BN
  tahap5Tab: 66, // BO
  tidakBergerakClient: 67, // BP
  tidakBergerakOs: 68, // BQ
  belumKetutupClient: 69, // BR
  belumKetutupOs: 70, // BS
  tidakFullClient: 71, // BT
  tidakFullOs: 72, // BU
  belumBayarClient: 73, // BV
  belumBayarOs: 74, // BW
  sulitKetemuClient: 75, // BX
  sulitKetemuOs: 76, // BY
  belumTauClient: 77, // BZ
  belumTauOs: 78, // CA
  kaburPindahClient: 79, // CB
  kaburPindahOs: 80, // CC
  baruClient: 81, // CD
  baruOs: 82, // CE
  totalStatusClient: 83, // CF
  totalStatusOs: 84, // CG
  seninClient: 85, // CH
  seninOs: 86, // CI
  selasaClient: 87, // CJ
  selasaOs: 88, // CK
  rabuClient: 89, // CL
  rabuOs: 90, // CM
  kamisClient: 91, // CN
  kamisOs: 92, // CO
  jumatClient: 93, // CP
  jumatOs: 94, // CQ
  khususClient: 95, // CR
  khususOs: 96, // CS
  nonTopUpClient: 97, // CT
  nonTopUpOs: 98, // CU
  regulerClient: 99, // CV
  regulerOs: 100, // CW
  totalJenisClient: 101, // CX
  totalJenisOs: 102, // CY
} as const;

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
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (!s || s === '-' || isSummaryRow(s)) return true;

  const bannedExact = new Set([
    'NO',
    'NO.',
    'NAMA',
    'NAMA STAF',
    'NAMA STAFF',
    'NAMA OFFICER',
    'OFFICER',
    'OFFICER NAME',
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
    'JUMLAH REKENING PAR',
    'JUMLAH ANGGOTA PAR',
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
    // Only read from Excel row 3 downward when _rowIndex is tracked
    if (typeof row._rowIndex === 'number' && row._rowIndex < 3) {
      return;
    }

    const cols = Array.isArray(row._cols) ? row._cols : [];
    if (cols.length <= DETAIL_PAR_COL.namaStaf) return;

    const namaRaw = String(cols[DETAIL_PAR_COL.namaStaf] ?? '')
      .replace(/\s+/g, ' ')
      .trim();

    if (isNonStaffHeaderOrTotal(namaRaw)) return;

    // Guard against row-2 subheader rows when _rowIndex is missing from older cache
    if (
      isSubheaderCell(cols[DETAIL_PAR_COL.tahap1Setor]) ||
      isSubheaderCell(cols[DETAIL_PAR_COL.tahap1Tab]) ||
      isSubheaderCell(cols[DETAIL_PAR_COL.tidakBergerakClient]) ||
      isSubheaderCell(cols[DETAIL_PAR_COL.tidakBergerakOs])
    ) {
      return;
    }

    const noVal = String(cols[DETAIL_PAR_COL.no] ?? '').trim();
    const n = (colIdx: number) => parseParNumericValue(cols[colIdx]);

    const tahap1Setor = n(DETAIL_PAR_COL.tahap1Setor);
    const tahap1Tab = n(DETAIL_PAR_COL.tahap1Tab);
    const tahap2Setor = n(DETAIL_PAR_COL.tahap2Setor);
    const tahap2Tab = n(DETAIL_PAR_COL.tahap2Tab);
    const tahap3Setor = n(DETAIL_PAR_COL.tahap3Setor);
    const tahap3Tab = n(DETAIL_PAR_COL.tahap3Tab);
    const tahap4Setor = n(DETAIL_PAR_COL.tahap4Setor);
    const tahap4Tab = n(DETAIL_PAR_COL.tahap4Tab);
    const tahap5Setor = n(DETAIL_PAR_COL.tahap5Setor);
    const tahap5Tab = n(DETAIL_PAR_COL.tahap5Tab);

    result.push({
      rowKey: `${idx}_${namaRaw}`,
      no: noVal || String(result.length + 1),
      namaStaf: namaRaw,
      jmlRekeningPar: n(DETAIL_PAR_COL.jmlRekeningPar),
      jmlAnggotaPar: n(DETAIL_PAR_COL.jmlAnggotaPar),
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
      tidakBergerakClient: n(DETAIL_PAR_COL.tidakBergerakClient),
      tidakBergerakOs: n(DETAIL_PAR_COL.tidakBergerakOs),
      belumKetutupClient: n(DETAIL_PAR_COL.belumKetutupClient),
      belumKetutupOs: n(DETAIL_PAR_COL.belumKetutupOs),
      tidakFullClient: n(DETAIL_PAR_COL.tidakFullClient),
      tidakFullOs: n(DETAIL_PAR_COL.tidakFullOs),
      belumBayarClient: n(DETAIL_PAR_COL.belumBayarClient),
      belumBayarOs: n(DETAIL_PAR_COL.belumBayarOs),
      sulitKetemuClient: n(DETAIL_PAR_COL.sulitKetemuClient),
      sulitKetemuOs: n(DETAIL_PAR_COL.sulitKetemuOs),
      belumTauClient: n(DETAIL_PAR_COL.belumTauClient),
      belumTauOs: n(DETAIL_PAR_COL.belumTauOs),
      kaburPindahClient: n(DETAIL_PAR_COL.kaburPindahClient),
      kaburPindahOs: n(DETAIL_PAR_COL.kaburPindahOs),
      baruClient: n(DETAIL_PAR_COL.baruClient),
      baruOs: n(DETAIL_PAR_COL.baruOs),
      totalStatusClient: n(DETAIL_PAR_COL.totalStatusClient),
      totalStatusOs: n(DETAIL_PAR_COL.totalStatusOs),
      seninClient: n(DETAIL_PAR_COL.seninClient),
      seninOs: n(DETAIL_PAR_COL.seninOs),
      selasaClient: n(DETAIL_PAR_COL.selasaClient),
      selasaOs: n(DETAIL_PAR_COL.selasaOs),
      rabuClient: n(DETAIL_PAR_COL.rabuClient),
      rabuOs: n(DETAIL_PAR_COL.rabuOs),
      kamisClient: n(DETAIL_PAR_COL.kamisClient),
      kamisOs: n(DETAIL_PAR_COL.kamisOs),
      jumatClient: n(DETAIL_PAR_COL.jumatClient),
      jumatOs: n(DETAIL_PAR_COL.jumatOs),
      khususClient: n(DETAIL_PAR_COL.khususClient),
      khususOs: n(DETAIL_PAR_COL.khususOs),
      nonTopUpClient: n(DETAIL_PAR_COL.nonTopUpClient),
      nonTopUpOs: n(DETAIL_PAR_COL.nonTopUpOs),
      regulerClient: n(DETAIL_PAR_COL.regulerClient),
      regulerOs: n(DETAIL_PAR_COL.regulerOs),
      totalJenisClient: n(DETAIL_PAR_COL.totalJenisClient),
      totalJenisOs: n(DETAIL_PAR_COL.totalJenisOs),
    });
  });

  return result;
}

export function sumDetailParRows(rows: DetailParStaffRow[]): Omit<DetailParStaffRow, 'rowKey' | 'no' | 'namaStaf'> {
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
    }
  );
}

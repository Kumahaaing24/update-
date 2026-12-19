import * as XLSX from 'xlsx';
import { REKAP_COL_MAP } from '../constants/loanMargins';
import { parseAndFormatDateParts } from './formatters';
import type {
  AdmChecklistItem,
  AdmChecklistMap,
  BulananColumnsConfig,
  ExcelSheetsMap,
  GenericSheetRow,
  LainLainRangeConfig,
  MonitoringColumnsConfig,
  MonitoringCompletedEntry,
  MonitoringCompletedMap,
  ParColumnsConfig,
  ParThresholdsConfig,
  PencairanColumnsConfig,
  ProgresPeriod,
  RekapRow,
  RekapSheetConfig,
  TableCustomizationEntry,
  TableCustomizationsMap,
  UserProfile,
} from '../types/branch';

export const DEFAULT_MONITORING_COLUMNS: MonitoringColumnsConfig = {
  center: 'F',
  namaAnggota: 'E',
  jenisPinjaman: 'I',
  tanggalPencairan: 'H',
  namaStaf: 'N',
  poin: 'U',
  catatanAdmin: 'W',
  statusMonitoring: 'Q',
};

export const DEFAULT_PAR_COLUMNS: ParColumnsConfig = {
  client: 'E',
  center: 'C',
  produk: 'G',
  tanggalCair: 'K',
  loanAmount: 'I',
  totalBalance: 'AI',
  ketPar: 'AJ',
  meetingDay: 'AK',
  officerName: 'AM',
  poin: 'AS',
  tanggal: 'AV',
  alasanPar: 'AT',
};

export const DEFAULT_PENCAIRAN_COLUMNS: PencairanColumnsConfig = {
  center: 'A',
  namaAnggota: 'F',
  jenisPinjaman: 'I',
  jenisTopUp: 'S',
  statusPinjaman: 'L',
  namaStaf: 'J',
  jangkaWaktu: 'Q',
  tanggalCair: 'H',
  jumlahPencairan: 'T',
  outstandingPokok: 'V',
  netDisburse: 'W',
  poin: 'AO',
};

export const DEFAULT_BULANAN_COLUMNS: BulananColumnsConfig = {
  namaStaf: 'A',
  parBaru: 'C',
  osBerkurang: 'D',
  parSelesai: 'E',
  osPerubahan: 'F',
  nonUmum: 'H',
  tpk: 'I',
  osPokokTpk: 'J',
  netAnggota: 'L',
  jumlahMonitoring: 'M',
  transParTab: 'N',
  totalPoinStaf: 'P',
  pctOutstandingPar: 'Q',
  targetPar: 'R',
  outstandingPar: 'S',
  pctOutstandingLoan: 'T',
  totalOutstanding: 'U',
  targetAgt: 'V',
  keterangan: 'W',
  clien: 'X',
  outstanding: 'Y',
};

export const DEFAULT_REKAP_SHEET_CONFIG: RekapSheetConfig = {
  startCol: 'A',
  endCol: 'Y',
  headerRow: 1,
  dataStartRow: 2,
  namaStaf: 'A',
  parSelesai: 'E',
  osPerubahan: 'F',
  osPokokTpk: 'J',
  netAnggota: 'L',
  totalPoin: 'P',
};

export const DEFAULT_LAIN_LAIN_RANGE: LainLainRangeConfig = {
  startCol: 'A',
  endCol: 'Q',
  headerRow: 1,
  dataStartRow: 2,
  dataEndRow: 0,
};

export function excelColLetterToIndex(colRef: string): number {
  const clean = String(colRef || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z]/g, '');
  if (!clean) return -1;
  let result = 0;
  for (let i = 0; i < clean.length; i++) {
    result = result * 26 + (clean.charCodeAt(i) - 64);
  }
  return result - 1;
}

export function indexToExcelColLetter(idx: number): string {
  if (!Number.isFinite(idx) || idx < 0) return 'A';
  let n = Math.floor(idx);
  let out = '';
  while (n >= 0) {
    out = String.fromCharCode((n % 26) + 65) + out;
    n = Math.floor(n / 26) - 1;
  }
  return out;
}

export function sanitizeLainLainRange(
  raw?: Partial<LainLainRangeConfig> | null
): LainLainRangeConfig {
  const cleanCol = (val: unknown, fallback: string): string => {
    const letters = String(val ?? '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    if (!letters) return fallback;
    const idx = excelColLetterToIndex(letters);
    if (idx < 0 || idx > 119) return fallback;
    return letters;
  };

  let startCol = cleanCol(raw?.startCol, DEFAULT_LAIN_LAIN_RANGE.startCol);
  let endCol = cleanCol(raw?.endCol, DEFAULT_LAIN_LAIN_RANGE.endCol);
  if (excelColLetterToIndex(endCol) < excelColLetterToIndex(startCol)) {
    const tmp = startCol;
    startCol = endCol;
    endCol = tmp;
  }

  const parsedHeader = Number(raw?.headerRow);
  const headerRow =
    Number.isFinite(parsedHeader) && parsedHeader >= 1
      ? Math.min(1000, Math.floor(parsedHeader))
      : DEFAULT_LAIN_LAIN_RANGE.headerRow;

  const parsedDataStart = Number(raw?.dataStartRow);
  const dataStartRow =
    Number.isFinite(parsedDataStart) && parsedDataStart >= 1
      ? Math.min(5000, Math.floor(parsedDataStart))
      : DEFAULT_LAIN_LAIN_RANGE.dataStartRow;

  const parsedDataEnd = Number(raw?.dataEndRow);
  let dataEndRow =
    Number.isFinite(parsedDataEnd) && parsedDataEnd > 0
      ? Math.min(5000, Math.floor(parsedDataEnd))
      : 0;
  if (dataEndRow > 0 && dataEndRow < dataStartRow) {
    dataEndRow = dataStartRow;
  }

  return {
    startCol,
    endCol,
    headerRow,
    dataStartRow,
    dataEndRow,
  };
}

export function sanitizeMonitoringColumns(
  raw?: Partial<MonitoringColumnsConfig> | null
): MonitoringColumnsConfig {
  const cleanCol = (val: unknown, fallback: string): string => {
    const letters = String(val ?? '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    if (!letters) return fallback;
    const idx = excelColLetterToIndex(letters);
    if (idx < 0 || idx > 119) return fallback;
    return letters;
  };

  return {
    center: cleanCol(raw?.center, DEFAULT_MONITORING_COLUMNS.center),
    namaAnggota: cleanCol(
      raw?.namaAnggota,
      DEFAULT_MONITORING_COLUMNS.namaAnggota
    ),
    jenisPinjaman: cleanCol(
      raw?.jenisPinjaman,
      DEFAULT_MONITORING_COLUMNS.jenisPinjaman
    ),
    tanggalPencairan: cleanCol(
      raw?.tanggalPencairan,
      DEFAULT_MONITORING_COLUMNS.tanggalPencairan
    ),
    namaStaf: cleanCol(raw?.namaStaf, DEFAULT_MONITORING_COLUMNS.namaStaf),
    poin: cleanCol(raw?.poin, DEFAULT_MONITORING_COLUMNS.poin),
    catatanAdmin: cleanCol(
      raw?.catatanAdmin,
      DEFAULT_MONITORING_COLUMNS.catatanAdmin
    ),
    statusMonitoring: cleanCol(
      raw?.statusMonitoring,
      DEFAULT_MONITORING_COLUMNS.statusMonitoring
    ),
  };
}

function getMonitoringCellByCol(
  r: GenericSheetRow,
  colLetter: string,
  defaultLetter: string,
  fallbackKeys: string[] = []
): unknown {
  const cleanLetter =
    String(colLetter || defaultLetter)
      .trim()
      .toUpperCase()
      .replace(/[^A-Z]/g, '') || defaultLetter;
  const colIdx = excelColLetterToIndex(cleanLetter);
  const cols = Array.isArray(r._cols) ? r._cols : null;
  if (cols !== null && colIdx >= 0) {
    const cellVal = cols[colIdx];
    if (
      cellVal !== undefined &&
      cellVal !== null &&
      String(cellVal).trim() !== ''
    ) {
      return cellVal;
    }
  }
  if (colIdx >= 0) {
    const colKeyVal = r[`COL_${colIdx}`];
    if (
      colKeyVal !== undefined &&
      colKeyVal !== null &&
      String(colKeyVal).trim() !== ''
    ) {
      return colKeyVal;
    }
  }
  if (cleanLetter === defaultLetter && fallbackKeys.length > 0) {
    for (const k of fallbackKeys) {
      if (
        r[k] !== undefined &&
        r[k] !== null &&
        String(r[k]).trim() !== ''
      ) {
        return r[k];
      }
    }
    const normFallbacks = new Set(
      fallbackKeys.map((k) => k.replace(/\s+/g, ' ').trim().toLowerCase())
    );
    for (const [objKey, objVal] of Object.entries(r)) {
      if (objKey.startsWith('_')) continue;
      const normKey = objKey.replace(/\s+/g, ' ').trim().toLowerCase();
      if (
        normFallbacks.has(normKey) &&
        objVal !== undefined &&
        objVal !== null &&
        String(objVal).trim() !== ''
      ) {
        return objVal;
      }
    }
    if (cols !== null && Array.isArray(r._colHeaders) && colIdx >= cols.length) {
      const hdrIdx = r._colHeaders.findIndex((h) =>
        normFallbacks.has(
          String(h ?? '').replace(/\s+/g, ' ').trim().toLowerCase()
        )
      );
      if (hdrIdx >= 0 && cols[hdrIdx] !== undefined && cols[hdrIdx] !== null) {
        return cols[hdrIdx];
      }
    }
  }
  return '';
}

export function getMonitoringColQStatus(
  r: GenericSheetRow,
  statusColLetter: string = DEFAULT_MONITORING_COLUMNS.statusMonitoring
): string {
  const raw = getMonitoringCellByCol(
    r,
    statusColLetter,
    DEFAULT_MONITORING_COLUMNS.statusMonitoring,
    ['Status Monitoring', 'STATUS MONITORING', 'COL_16']
  );
  return String(raw ?? '').replace(/\s+/g, ' ').trim();
}

export function getMonitoringColRNote(
  r: GenericSheetRow,
  noteColLetter: string = DEFAULT_MONITORING_COLUMNS.catatanAdmin
): string {
  const raw = getMonitoringCellByCol(
    r,
    noteColLetter,
    DEFAULT_MONITORING_COLUMNS.catatanAdmin,
    ['Catatan Admin', 'CATATAN ADMIN', 'COL_22']
  );
  return String(raw ?? '')
    .replace(/^dikembalikan\s+admin\s*[:\-–—]?\s*/i, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function getMonitoringAdminNoteExcel(
  r: GenericSheetRow,
  adminNoteColLetter: string = 'W'
): string {
  const raw = getMonitoringCellByCol(
    r,
    adminNoteColLetter,
    'W',
    ['Catatan Admin', 'CATATAN ADMIN', 'COL_22']
  );
  return String(raw ?? '')
    .replace(/^dikembalikan\s+admin\s*[:\-–—]?\s*/i, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function getMonitoringCompletedAtExcel(
  r: GenericSheetRow,
  completedAtColLetter: string = 'V'
): unknown {
  return getMonitoringCellByCol(
    r,
    completedAtColLetter,
    'V',
    [
      'TANGGAL PENYELESAIAN',
      'Tanggal Penyelesaian',
      'Tgl Penyelesaian',
      'TGL PENYELESAIAN',
      'Tgl. Penyelesaian',
      'COL_21',
    ]
  );
}

export function getMonitoringKeteranganExcel(
  r: GenericSheetRow,
  keteranganColLetter: string = 'R'
): string {
  const raw = getMonitoringCellByCol(
    r,
    keteranganColLetter,
    'R',
    ['Keterangan', 'KETERANGAN', 'Catatan', 'CATATAN', 'COL_17']
  );
  return String(raw ?? '').replace(/\s+/g, ' ').trim();
}

export function getMonitoringIdAnggota(
  r: GenericSheetRow,
  idAnggotaColLetter: string = 'C'
): string {
  const raw = getMonitoringCellByCol(r, idAnggotaColLetter, 'C', [
    'ID Anggota',
    'ID ANGGOTA',
    'Id Anggota',
    'No. Anggota',
    'NO. ANGGOTA',
    'Client ID',
    'COL_2',
  ]);
  return String(raw ?? '').replace(/\s+/g, ' ').trim();
}

export function getMonitoringNoPinjaman(
  r: GenericSheetRow,
  noPinjamanColLetter: string = 'D'
): string {
  const raw = getMonitoringCellByCol(r, noPinjamanColLetter, 'D', [
    'No. Pinjaman',
    'NO. PINJAMAN',
    'No Pinjaman',
    'NO PINJAMAN',
    'No.Pinjaman',
    'Account No',
    'Loan ID',
    'COL_3',
  ]);
  return String(raw ?? '').replace(/\s+/g, ' ').trim();
}

export function getMonitoringRowFields(
  r: GenericSheetRow,
  columns?: Partial<MonitoringColumnsConfig> | null
) {
  const cfg = sanitizeMonitoringColumns(columns);
  const idAnggota = getMonitoringIdAnggota(r, 'C');
  const noPinjaman = getMonitoringNoPinjaman(r, 'D');
  const center =
    String(
      getMonitoringCellByCol(r, cfg.center, DEFAULT_MONITORING_COLUMNS.center, [
        'Ctr.',
        'Ctr',
      ]) ?? ''
    ).trim() || '-';
  const namaAnggota = String(
    getMonitoringCellByCol(
      r,
      cfg.namaAnggota,
      DEFAULT_MONITORING_COLUMNS.namaAnggota,
      ['Nama Anggota']
    ) ?? ''
  ).trim();
  const jenisPinjaman =
    String(
      getMonitoringCellByCol(
        r,
        cfg.jenisPinjaman,
        DEFAULT_MONITORING_COLUMNS.jenisPinjaman,
        ['Jenis Pinjaman', 'Product Name', 'Produk']
      ) ?? ''
    ).trim() || '-';
  const rawTglCair = getMonitoringCellByCol(
    r,
    cfg.tanggalPencairan,
    DEFAULT_MONITORING_COLUMNS.tanggalPencairan,
    ['Tgl. Pencairan']
  );
  const cols = Array.isArray(r._cols) ? r._cols : null;
  const hari = String(
    cols !== null && cols[14] !== undefined && cols[14] !== ''
      ? cols[14]
      : r['HARI MINGGON'] || '-'
  ).trim();
  const namaStaf =
    String(
      getMonitoringCellByCol(
        r,
        cfg.namaStaf,
        DEFAULT_MONITORING_COLUMNS.namaStaf,
        ['Nama Staf', 'NAMA STAF', 'Officer Name']
      ) ?? ''
    ).trim() || '-';
  const poin = String(
    getMonitoringCellByCol(r, cfg.poin, DEFAULT_MONITORING_COLUMNS.poin, [
      'Poin',
      'POIN',
    ]) ?? ''
  )
    .replace(/\s+/g, ' ')
    .trim();
  const colRNote = getMonitoringColRNote(r, cfg.catatanAdmin);
  const statusMonitoring = getMonitoringColQStatus(r, cfg.statusMonitoring);

  return {
    idAnggota,
    noPinjaman,
    center,
    namaAnggota,
    jenisPinjaman,
    rawTglCair,
    hari,
    namaStaf,
    poin,
    colRNote,
    statusMonitoring,
  };
}

export function sanitizeParColumns(
  raw?: Partial<ParColumnsConfig> | null
): ParColumnsConfig {
  const cleanCol = (val: unknown, fallback: string): string => {
    const letters = String(val ?? '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    if (!letters) return fallback;
    const idx = excelColLetterToIndex(letters);
    if (idx < 0 || idx > 119) return fallback;
    return letters;
  };

  return {
    client: cleanCol(raw?.client, DEFAULT_PAR_COLUMNS.client),
    center: cleanCol(raw?.center, DEFAULT_PAR_COLUMNS.center),
    produk: cleanCol(raw?.produk, DEFAULT_PAR_COLUMNS.produk),
    tanggalCair: cleanCol(raw?.tanggalCair, DEFAULT_PAR_COLUMNS.tanggalCair),
    loanAmount: cleanCol(raw?.loanAmount, DEFAULT_PAR_COLUMNS.loanAmount),
    totalBalance: cleanCol(raw?.totalBalance, DEFAULT_PAR_COLUMNS.totalBalance),
    ketPar: cleanCol(raw?.ketPar, DEFAULT_PAR_COLUMNS.ketPar),
    meetingDay: cleanCol(raw?.meetingDay, DEFAULT_PAR_COLUMNS.meetingDay),
    officerName: cleanCol(raw?.officerName, DEFAULT_PAR_COLUMNS.officerName),
    poin: cleanCol(raw?.poin, DEFAULT_PAR_COLUMNS.poin),
    tanggal: cleanCol(raw?.tanggal, DEFAULT_PAR_COLUMNS.tanggal),
    alasanPar: cleanCol(raw?.alasanPar, DEFAULT_PAR_COLUMNS.alasanPar),
  };
}

export function getParRowFields(
  r: GenericSheetRow,
  columns?: Partial<ParColumnsConfig> | null
) {
  const cfg = sanitizeParColumns(columns);
  const ctr =
    String(
      getMonitoringCellByCol(r, cfg.center, DEFAULT_PAR_COLUMNS.center, [
        'Center ID',
      ]) ?? ''
    ).trim() || '-';
  const clientName = String(
    getMonitoringCellByCol(r, cfg.client, DEFAULT_PAR_COLUMNS.client, [
      'Client Name',
    ]) ?? ''
  ).trim();
  const produk =
    String(
      getMonitoringCellByCol(r, cfg.produk, DEFAULT_PAR_COLUMNS.produk, [
        'Product Name',
      ]) ?? ''
    ).trim() || '-';
  const rawLoanAmt = getMonitoringCellByCol(
    r,
    cfg.loanAmount,
    DEFAULT_PAR_COLUMNS.loanAmount,
    ['Loan Amount']
  );
  const rawTglCair = getMonitoringCellByCol(
    r,
    cfg.tanggalCair,
    DEFAULT_PAR_COLUMNS.tanggalCair,
    ['Disburse Date', 'Disburse\nDate']
  );
  const rawTotalBalance = getMonitoringCellByCol(
    r,
    cfg.totalBalance,
    DEFAULT_PAR_COLUMNS.totalBalance,
    [
      'Total Balance',
      'TOTAL BALANCE',
      'Nilai Perubahan',
      'NILAI PERUBAHAN',
      'Perubahan OS',
      'OS Perubahan',
    ]
  );
  const ketPar =
    String(
      getMonitoringCellByCol(r, cfg.ketPar, DEFAULT_PAR_COLUMNS.ketPar, [
        'Ket PAR',
        'KET PAR',
        'Keterangan',
        'KETERANGAN',
        'Perubahan',
        'PERUBAHAN',
      ]) ?? ''
    ).trim() || '-';
  const meetingDay =
    String(
      getMonitoringCellByCol(
        r,
        cfg.meetingDay,
        DEFAULT_PAR_COLUMNS.meetingDay,
        ['Meeting Day', 'MEETING DAY']
      ) ?? ''
    ).trim() || '-';
  const officerName =
    String(
      getMonitoringCellByCol(
        r,
        cfg.officerName,
        DEFAULT_PAR_COLUMNS.officerName,
        ['Officer Name', 'OFFICER NAME', 'Nama Staf', 'NAMA STAF']
      ) ?? ''
    )
      .replace(/\u00A0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim() || '-';
  const poin = String(
    getMonitoringCellByCol(r, cfg.poin, DEFAULT_PAR_COLUMNS.poin, [
      'Poin',
      'POIN',
    ]) ?? ''
  )
    .replace(/\s+/g, ' ')
    .trim();
  const rawTanggal = getMonitoringCellByCol(
    r,
    cfg.tanggal,
    DEFAULT_PAR_COLUMNS.tanggal,
    ['Tanggal', 'TANGGAL', 'Tanggal PAR', 'TANGGAL PAR', 'Tgl PAR', 'Date']
  );
  const alasanPar = String(
    getMonitoringCellByCol(r, cfg.alasanPar, DEFAULT_PAR_COLUMNS.alasanPar, [
      'Alasan PAR',
      'ALASAN PAR',
      'Alasan',
      'ALASAN',
      'Penyebab PAR',
      'PENYEBAB PAR',
    ]) ?? ''
  )
    .replace(/\s+/g, ' ')
    .trim();

  return {
    clientName,
    ctr,
    produk,
    rawTglCair,
    rawLoanAmt,
    rawTotalBalance,
    ketPar,
    meetingDay,
    officerName,
    poin,
    rawTanggal,
    alasanPar,
  };
}

export function sanitizePencairanColumns(
  raw?: Partial<PencairanColumnsConfig> | null
): PencairanColumnsConfig {
  const cleanCol = (val: unknown, fallback: string): string => {
    const letters = String(val ?? '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    if (!letters) return fallback;
    const idx = excelColLetterToIndex(letters);
    if (idx < 0 || idx > 119) return fallback;
    return letters;
  };

  return {
    center: cleanCol(raw?.center, DEFAULT_PENCAIRAN_COLUMNS.center),
    namaAnggota: cleanCol(
      raw?.namaAnggota,
      DEFAULT_PENCAIRAN_COLUMNS.namaAnggota
    ),
    jenisPinjaman: cleanCol(
      raw?.jenisPinjaman,
      DEFAULT_PENCAIRAN_COLUMNS.jenisPinjaman
    ),
    jenisTopUp: cleanCol(
      raw?.jenisTopUp,
      DEFAULT_PENCAIRAN_COLUMNS.jenisTopUp
    ),
    statusPinjaman: cleanCol(
      raw?.statusPinjaman,
      DEFAULT_PENCAIRAN_COLUMNS.statusPinjaman
    ),
    namaStaf: cleanCol(raw?.namaStaf, DEFAULT_PENCAIRAN_COLUMNS.namaStaf),
    jangkaWaktu: cleanCol(
      raw?.jangkaWaktu,
      DEFAULT_PENCAIRAN_COLUMNS.jangkaWaktu
    ),
    tanggalCair: cleanCol(
      raw?.tanggalCair,
      DEFAULT_PENCAIRAN_COLUMNS.tanggalCair
    ),
    jumlahPencairan: cleanCol(
      raw?.jumlahPencairan,
      DEFAULT_PENCAIRAN_COLUMNS.jumlahPencairan
    ),
    outstandingPokok: cleanCol(
      raw?.outstandingPokok,
      DEFAULT_PENCAIRAN_COLUMNS.outstandingPokok
    ),
    netDisburse: cleanCol(
      raw?.netDisburse,
      DEFAULT_PENCAIRAN_COLUMNS.netDisburse
    ),
    poin: cleanCol(raw?.poin, DEFAULT_PENCAIRAN_COLUMNS.poin),
  };
}

export function sanitizeBulananColumns(
  raw?: Partial<BulananColumnsConfig> | null
): BulananColumnsConfig {
  const cleanCol = (val: unknown, fallback: string): string => {
    const letters = String(val ?? '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    if (!letters) return fallback;
    const idx = excelColLetterToIndex(letters);
    if (idx < 0 || idx > 119) return fallback;
    return letters;
  };

  return {
    namaStaf: cleanCol(raw?.namaStaf, DEFAULT_BULANAN_COLUMNS.namaStaf),
    parBaru: cleanCol(raw?.parBaru, DEFAULT_BULANAN_COLUMNS.parBaru),
    osBerkurang: cleanCol(
      raw?.osBerkurang,
      DEFAULT_BULANAN_COLUMNS.osBerkurang
    ),
    parSelesai: cleanCol(raw?.parSelesai, DEFAULT_BULANAN_COLUMNS.parSelesai),
    osPerubahan: cleanCol(
      raw?.osPerubahan,
      DEFAULT_BULANAN_COLUMNS.osPerubahan
    ),
    nonUmum: cleanCol(raw?.nonUmum, DEFAULT_BULANAN_COLUMNS.nonUmum),
    tpk: cleanCol(raw?.tpk, DEFAULT_BULANAN_COLUMNS.tpk),
    osPokokTpk: cleanCol(raw?.osPokokTpk, DEFAULT_BULANAN_COLUMNS.osPokokTpk),
    netAnggota: cleanCol(raw?.netAnggota, DEFAULT_BULANAN_COLUMNS.netAnggota),
    jumlahMonitoring: cleanCol(
      raw?.jumlahMonitoring,
      DEFAULT_BULANAN_COLUMNS.jumlahMonitoring
    ),
    transParTab: cleanCol(
      raw?.transParTab,
      DEFAULT_BULANAN_COLUMNS.transParTab
    ),
    totalPoinStaf: cleanCol(
      raw?.totalPoinStaf,
      DEFAULT_BULANAN_COLUMNS.totalPoinStaf
    ),
    pctOutstandingPar: cleanCol(
      raw?.pctOutstandingPar,
      DEFAULT_BULANAN_COLUMNS.pctOutstandingPar
    ),
    targetPar: cleanCol(raw?.targetPar, DEFAULT_BULANAN_COLUMNS.targetPar),
    outstandingPar: cleanCol(
      raw?.outstandingPar,
      DEFAULT_BULANAN_COLUMNS.outstandingPar
    ),
    pctOutstandingLoan: cleanCol(
      raw?.pctOutstandingLoan,
      DEFAULT_BULANAN_COLUMNS.pctOutstandingLoan
    ),
    totalOutstanding: cleanCol(
      raw?.totalOutstanding,
      DEFAULT_BULANAN_COLUMNS.totalOutstanding
    ),
    targetAgt: cleanCol(raw?.targetAgt, DEFAULT_BULANAN_COLUMNS.targetAgt),
    keterangan: cleanCol(raw?.keterangan, DEFAULT_BULANAN_COLUMNS.keterangan),
    clien: cleanCol(raw?.clien, DEFAULT_BULANAN_COLUMNS.clien),
    outstanding: cleanCol(
      raw?.outstanding,
      DEFAULT_BULANAN_COLUMNS.outstanding
    ),
  };
}

export function sanitizeRekapSheetConfig(
  raw?: Partial<RekapSheetConfig> | null
): RekapSheetConfig {
  const cleanCol = (val: unknown, fallback: string): string => {
    const letters = String(val ?? '')
      .trim()
      .toUpperCase()
      .replace(/[^A-Z]/g, '')
      .slice(0, 3);
    if (!letters) return fallback;
    const idx = excelColLetterToIndex(letters);
    if (idx < 0 || idx > 119) return fallback;
    return letters;
  };

  let startCol = cleanCol(raw?.startCol, DEFAULT_REKAP_SHEET_CONFIG.startCol);
  let endCol = cleanCol(raw?.endCol, DEFAULT_REKAP_SHEET_CONFIG.endCol);
  if (excelColLetterToIndex(endCol) < excelColLetterToIndex(startCol)) {
    const tmp = startCol;
    startCol = endCol;
    endCol = tmp;
  }

  const parsedHeader = Number(raw?.headerRow);
  const headerRow =
    Number.isFinite(parsedHeader) && parsedHeader >= 1
      ? Math.min(1000, Math.floor(parsedHeader))
      : DEFAULT_REKAP_SHEET_CONFIG.headerRow;

  const parsedDataStart = Number(raw?.dataStartRow);
  const dataStartRow =
    Number.isFinite(parsedDataStart) && parsedDataStart >= 1
      ? Math.min(5000, Math.floor(parsedDataStart))
      : DEFAULT_REKAP_SHEET_CONFIG.dataStartRow;

  return {
    startCol,
    endCol,
    headerRow,
    dataStartRow,
    namaStaf: cleanCol(raw?.namaStaf, DEFAULT_REKAP_SHEET_CONFIG.namaStaf),
    parSelesai: cleanCol(
      raw?.parSelesai,
      DEFAULT_REKAP_SHEET_CONFIG.parSelesai
    ),
    osPerubahan: cleanCol(
      raw?.osPerubahan,
      DEFAULT_REKAP_SHEET_CONFIG.osPerubahan
    ),
    osPokokTpk: cleanCol(
      raw?.osPokokTpk,
      DEFAULT_REKAP_SHEET_CONFIG.osPokokTpk
    ),
    netAnggota: cleanCol(
      raw?.netAnggota,
      DEFAULT_REKAP_SHEET_CONFIG.netAnggota
    ),
    totalPoin: cleanCol(raw?.totalPoin, DEFAULT_REKAP_SHEET_CONFIG.totalPoin),
  };
}

const REKAP_SEMANTIC_KEY_BY_INDEX: Record<number, string> = {
  0: 'NAMA STAF',
  1: 'TEAM',
  2: 'PAR BARU',
  3: 'OS BERKURANG',
  4: 'PAR SELESAI',
  5: 'OS PERUBAHAN',
  7: 'NON UMUM',
  8: 'TPK',
  9: 'OS POKOK TPK',
  11: 'AGT',
  12: 'JUMLAH MONITORING',
  15: 'TOTAL POIN STAF',
  16: '% OTSTANDING PAR ',
  17: 'TARGET PAR',
  18: 'OTSTANDING PAR',
};

export function getRekapCellByCol(
  row: RekapRow,
  colLetter: string,
  defaultLetter: string
): unknown {
  const cleanLetter =
    String(colLetter || defaultLetter)
      .trim()
      .toUpperCase()
      .replace(/[^A-Z]/g, '') || defaultLetter;
  const colIdx = excelColLetterToIndex(cleanLetter);
  if (cleanLetter === defaultLetter && colIdx >= 0) {
    const semanticKey = REKAP_SEMANTIC_KEY_BY_INDEX[colIdx];
    if (
      semanticKey &&
      Object.prototype.hasOwnProperty.call(row, semanticKey) &&
      row[semanticKey] !== undefined
    ) {
      return row[semanticKey];
    }
  }
  if (Array.isArray(row._cols) && colIdx >= 0) {
    const val = row._cols[colIdx];
    if (val !== undefined && val !== null && val !== '') {
      return val;
    }
    if (colIdx < row._cols.length && cleanLetter !== defaultLetter) {
      return val ?? '';
    }
  }
  if (cleanLetter === defaultLetter && colIdx >= 0) {
    return getRekapCell(row, colIdx);
  }
  return '';
}

export function getBulananCellByCol(
  row: RekapRow,
  colLetter: string,
  defaultLetter: string
): unknown {
  return getRekapCellByCol(row, colLetter, defaultLetter);
}

export function getPencairanRowFields(
  r: GenericSheetRow,
  columns?: Partial<PencairanColumnsConfig> | null
) {
  const cfg = sanitizePencairanColumns(columns);
  const center =
    String(
      getMonitoringCellByCol(r, cfg.center, DEFAULT_PENCAIRAN_COLUMNS.center, [
        'CenterID',
        'Center ID',
        'Ctr.',
        'Ctr',
      ]) ?? ''
    ).trim() || '-';
  const namaAnggota = String(
    getMonitoringCellByCol(
      r,
      cfg.namaAnggota,
      DEFAULT_PENCAIRAN_COLUMNS.namaAnggota,
      ['Nama Anggota']
    ) ?? ''
  ).trim();
  const jenisPinjaman = String(
    getMonitoringCellByCol(
      r,
      cfg.jenisPinjaman,
      DEFAULT_PENCAIRAN_COLUMNS.jenisPinjaman,
      ['Product Name', 'Jenis Pinjaman']
    ) ?? ''
  ).trim();
  const jenisTopUp = String(
    getMonitoringCellByCol(
      r,
      cfg.jenisTopUp,
      DEFAULT_PENCAIRAN_COLUMNS.jenisTopUp,
      ['Jenis Top Up', 'Top Up']
    ) ?? ''
  ).trim();
  const statusPinjaman = String(
    getMonitoringCellByCol(
      r,
      cfg.statusPinjaman,
      DEFAULT_PENCAIRAN_COLUMNS.statusPinjaman,
      [
        'Status Pinjaman',
        'STATUS PINJAMAN',
        'Status',
        'STATUS',
        'Status Pencairan',
      ]
    ) ?? ''
  )
    .replace(/\s+/g, ' ')
    .trim();
  const namaStaf =
    String(
      getMonitoringCellByCol(
        r,
        cfg.namaStaf,
        DEFAULT_PENCAIRAN_COLUMNS.namaStaf,
        ['Nama Staf', 'NAMA STAF', 'Officer Name', 'OFFICER NAME']
      ) ?? ''
    ).trim() || '-';
  const jangkaWaktu =
    String(
      getMonitoringCellByCol(
        r,
        cfg.jangkaWaktu,
        DEFAULT_PENCAIRAN_COLUMNS.jangkaWaktu,
        ['Jk_Waktu', 'JW', 'Jangka Waktu']
      ) ?? ''
    ).trim() || '-';
  const rawTglCair = getMonitoringCellByCol(
    r,
    cfg.tanggalCair,
    DEFAULT_PENCAIRAN_COLUMNS.tanggalCair,
    ['Disburse Date', 'Disburse \nDate', 'Tanggal Cair']
  );
  const rawJumlahPencairan = getMonitoringCellByCol(
    r,
    cfg.jumlahPencairan,
    DEFAULT_PENCAIRAN_COLUMNS.jumlahPencairan,
    ['Jumlah Pencairan', 'Loan Amount']
  );
  const rawOutstandingPokok = getMonitoringCellByCol(
    r,
    cfg.outstandingPokok,
    DEFAULT_PENCAIRAN_COLUMNS.outstandingPokok,
    ['OS Pokok', 'OS Pokok TPK', 'Outstanding Pokok']
  );
  const rawNetDisburse = getMonitoringCellByCol(
    r,
    cfg.netDisburse,
    DEFAULT_PENCAIRAN_COLUMNS.netDisburse,
    ['Net Disburse']
  );
  const poin = String(
    getMonitoringCellByCol(r, cfg.poin, DEFAULT_PENCAIRAN_COLUMNS.poin, [
      'Poin',
      'POIN',
    ]) ?? ''
  )
    .replace(/\s+/g, ' ')
    .trim();

  return {
    center,
    namaAnggota,
    jenisPinjaman,
    jenisTopUp,
    statusPinjaman,
    namaStaf,
    jangkaWaktu,
    rawTglCair,
    rawJumlahPencairan,
    rawOutstandingPokok,
    rawNetDisburse,
    poin,
  };
}

export function getSheetRowsCaseInsensitive(
  sheets: ExcelSheetsMap | Record<string, unknown> | null | undefined,
  targetSheetName: string
): GenericSheetRow[] {
  if (!sheets || typeof sheets !== 'object') return [];
  const record = sheets as Record<string, unknown>;
  if (Array.isArray(record[targetSheetName])) {
    return record[targetSheetName] as GenericSheetRow[];
  }
  const targetNorm = targetSheetName
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  for (const [key, val] of Object.entries(record)) {
    if (
      key.replace(/\s+/g, ' ').trim().toUpperCase() === targetNorm &&
      Array.isArray(val)
    ) {
      return val as GenericSheetRow[];
    }
  }
  return [];
}

export function isMonitoringStatusOke(statusVal: unknown): boolean {
  const normalized = String(statusVal ?? '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  return normalized === 'OKE';
}

export function isMonitoringItemCompleted(
  statusColQ: unknown,
  checkState?: { done?: boolean; returnedByAdmin?: boolean } | null
): boolean {
  if (checkState?.returnedByAdmin) return false;
  return isMonitoringStatusOke(statusColQ) || Boolean(checkState?.done);
}

export function isSummaryRow(nameVal: unknown): boolean {
  const s = String(nameVal || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  return (
    s === '' ||
    s === '-' ||
    s === 'TOTAL' ||
    s === 'TOTAL CABANG' ||
    s === 'SUBTOTAL' ||
    s === 'SUB TOTAL' ||
    s === 'GRAND TOTAL' ||
    s === 'JUMLAH' ||
    s === 'JUMLAH CABANG' ||
    s === 'KOMULATIF' ||
    s === 'KUMULATIF' ||
    s === 'CABANG' ||
    s.startsWith('TOTAL ') ||
    s.startsWith('SUBTOTAL ') ||
    s.startsWith('SUB TOTAL') ||
    s.startsWith('GRAND TOTAL') ||
    s.startsWith('JUMLAH ')
  );
}

export function isTahunanHeaderOrSummary(val: unknown): boolean {
  const s = String(val || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (isSummaryRow(s)) return true;
  if (
    s === 'NAMA' ||
    s === 'NAMA STAF' ||
    s === 'NAMA STAFF' ||
    s === 'NAMA OFFICER' ||
    s === 'OFFICER' ||
    s === 'OFFICER NAME' ||
    s === 'STAF' ||
    s === 'STAFF' ||
    s === 'NO' ||
    s === 'NO.' ||
    s === 'CABANG' ||
    s === 'TOTAL CABANG' ||
    s === 'BULAN' ||
    s === 'PERIODE' ||
    s === 'TIM' ||
    s === 'TEAM' ||
    s === 'REKAP' ||
    s === 'REKAP STAF' ||
    s === 'REKAP BULANAN'
  ) {
    return true;
  }
  return (
    s.startsWith('TOTAL ') ||
    s.startsWith('SUBTOTAL ') ||
    s.startsWith('GRAND TOTAL') ||
    s.startsWith('JUMLAH ') ||
    s.startsWith('REKAP ') ||
    s.startsWith('PROGRES ')
  );
}

export function isRekapNonStaffLabel(val: unknown): boolean {
  return isTahunanHeaderOrSummary(val);
}

function cleanRekapHeaderLabel(val: unknown): string {
  return val !== undefined && val !== null
    ? String(val)
        .replace(/[\r\n]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
    : '';
}

function scoreRekapHeaderRow(row: unknown[]): number {
  let score = 0;
  for (const cell of row) {
    const h = cleanRekapHeaderLabel(cell).toUpperCase();
    if (!h) continue;
    if (
      h === 'NAMA STAF' ||
      h === 'NAMA STAFF' ||
      h === 'NAMA OFFICER' ||
      h === 'BULAN' ||
      h.includes('PAR BARU') ||
      h.includes('OS BERKURANG') ||
      h.includes('PAR SELESAI') ||
      h.includes('PERUBAHAN OS') ||
      h.includes('OS PERUBAHAN') ||
      h.includes('NON UMUM') ||
      h === 'TPK' ||
      h.includes('OS POKOK TPK') ||
      h.includes('NET ANGGOTA') ||
      h.includes('TOTAL POIN') ||
      h.includes('DISBURSE') ||
      h.includes('JUMLAH ANGGOTA') ||
      h.includes('JUMLAH PINJAMAN') ||
      h.includes('OUTSTANDING PAR') ||
      h.includes('OTSTANDING PAR') ||
      h.includes('RASIO PAR') ||
      h.includes('TARGET PAR') ||
      h.includes('JUMLAH MONITORING')
    ) {
      score++;
    }
  }
  return score;
}

function findRekapColByHeader(
  upperHeaders: string[],
  matchers: ((h: string) => boolean)[],
  fallbackIdx: number
): number {
  for (const matcher of matchers) {
    const idx = upperHeaders.findIndex((h) => h !== '' && matcher(h));
    if (idx >= 0) return idx;
  }
  return fallbackIdx;
}

export function normalizeRekapSheetRows(
  rows: unknown[],
  sheetName: string,
  namaStafColIdx?: number
): RekapRow[] {
  if (!Array.isArray(rows) || rows.length === 0) return [];
  const effectiveNamaIdx =
    typeof namaStafColIdx === 'number' && namaStafColIdx >= 0
      ? namaStafColIdx
      : REKAP_COL_MAP.namaStaf;

  if (rows[0] && !Array.isArray(rows[0]) && typeof rows[0] === 'object') {
    return (rows as RekapRow[]).filter((r) => {
      const cols = Array.isArray(r._cols) ? r._cols : [];
      const namaVal =
        effectiveNamaIdx === REKAP_COL_MAP.namaStaf
          ? cols[effectiveNamaIdx] ?? r['NAMA STAF'] ?? ''
          : cols[effectiveNamaIdx] ?? '';
      return !isTahunanHeaderOrSummary(namaVal);
    });
  }

  // Deteksi baris header dinamis di beberapa baris awal (baris 1..5) agar aman terhadap judul/banner di atas tabel
  let headerRowIdx = 0;
  let bestHeaderScore = Array.isArray(rows[0])
    ? scoreRekapHeaderRow(rows[0] as unknown[])
    : 0;
  const maxHeaderScan = Math.min(rows.length, 5);
  for (let r = 1; r < maxHeaderScan; r++) {
    if (!Array.isArray(rows[r])) continue;
    const sc = scoreRekapHeaderRow(rows[r] as unknown[]);
    if (sc > bestHeaderScore && sc >= 2) {
      bestHeaderScore = sc;
      headerRowIdx = r;
    }
  }

  const rawHeaders = Array.isArray(rows[headerRowIdx])
    ? (rows[headerRowIdx] as unknown[])
    : [];
  const maxCols = rows.reduce<number>(
    (m, r) => Math.max(m, Array.isArray(r) ? r.length : 0),
    rawHeaders.length
  );
  const colHeaders: string[] = [];
  for (let c = 0; c < maxCols; c++) {
    colHeaders.push(cleanRekapHeaderLabel(rawHeaders[c]));
  }
  const upperHeaders = colHeaders.map((h) => h.toUpperCase());

  // Pemetaan kolom fleksibel berbasis nama header dengan fallback ke REKAP_COL_MAP
  const colIdxNama =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [
            (h) =>
              h === 'NAMA STAF' ||
              h === 'NAMA STAFF' ||
              h === 'NAMA OFFICER' ||
              h === 'OFFICER NAME',
            (h) => h === 'NAMA' || h === 'STAF' || h === 'STAFF',
          ],
          REKAP_COL_MAP.namaStaf
        )
      : REKAP_COL_MAP.namaStaf;
  const colIdxTeam =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h === 'TEAM' || h === 'TIM' || h.includes('TEAM')],
          REKAP_COL_MAP.team
        )
      : REKAP_COL_MAP.team;
  const colIdxParBaru =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('PAR BARU') || h.includes('NAIK PAR')],
          REKAP_COL_MAP.parBaru
        )
      : REKAP_COL_MAP.parBaru;
  const colIdxOsBerkurang =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('OS BERKURANG') || h.includes('OUTSTANDING BERKURANG')],
          REKAP_COL_MAP.osBerkurang
        )
      : REKAP_COL_MAP.osBerkurang;
  const colIdxParSelesai =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('PAR SELESAI') || h.includes('TURUN PAR')],
          REKAP_COL_MAP.parSelesai
        )
      : REKAP_COL_MAP.parSelesai;
  const colIdxOsPerubahan =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('PERUBAHAN OS') || h.includes('OS PERUBAHAN')],
          REKAP_COL_MAP.osPerubahan
        )
      : REKAP_COL_MAP.osPerubahan;
  const colIdxNonUmum =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('NON UMUM') || h.includes('NON-UMUM')],
          REKAP_COL_MAP.nonUmum
        )
      : REKAP_COL_MAP.nonUmum;
  const colIdxTpk =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h === 'TPK' || (h.includes('TPK') && !h.includes('POKOK') && !h.includes('OS'))],
          REKAP_COL_MAP.tpk
        )
      : REKAP_COL_MAP.tpk;
  const colIdxOsPokokTpk =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('OS POKOK TPK') || h.includes('POKOK TPK')],
          REKAP_COL_MAP.osPokokTpk
        )
      : REKAP_COL_MAP.osPokokTpk;
  const colIdxAgt =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('NET ANGGOTA') || h === 'AGT' || h === 'NET AGT'],
          REKAP_COL_MAP.agt
        )
      : REKAP_COL_MAP.agt;
  const colIdxMonitoring =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('MONITORING')],
          REKAP_COL_MAP.jumlahMonitoring
        )
      : REKAP_COL_MAP.jumlahMonitoring;
  const colIdxTotalPoin =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('TOTAL POIN') || h === 'POIN STAF' || h === 'POIN'],
          REKAP_COL_MAP.totalPoinStaf
        )
      : REKAP_COL_MAP.totalPoinStaf;
  const colIdxPctOsPar =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [
            (h) =>
              h.includes('RASIO PAR') ||
              h.includes('% PAR') ||
              (h.includes('%') && h.includes('PAR')),
          ],
          REKAP_COL_MAP.pctOsPar
        )
      : REKAP_COL_MAP.pctOsPar;
  const colIdxTargetPar =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [(h) => h.includes('TARGET PAR')],
          REKAP_COL_MAP.targetPar
        )
      : REKAP_COL_MAP.targetPar;
  const colIdxOsPar =
    bestHeaderScore >= 2
      ? findRekapColByHeader(
          upperHeaders,
          [
            (h) =>
              (h.includes('OUTSTANDING PAR') || h.includes('OTSTANDING PAR') || h === 'OS PAR') &&
              !h.includes('PERUBAHAN') &&
              !h.includes('%'),
          ],
          REKAP_COL_MAP.outstandingPar
        )
      : REKAP_COL_MAP.outstandingPar;

  const out: RekapRow[] = [];
  for (let r = 1; r < rows.length; r++) {
    const rowArr = rows[r];
    if (!Array.isArray(rowArr)) continue;

    const cols: (string | number)[] = [];
    let hasAnyValue = false;
    for (let c = 0; c < maxCols; c++) {
      const val = rowArr[c];
      const cell = val !== undefined && val !== null ? (val as string | number) : '';
      cols[c] = cell;
      if (String(cell).trim() !== '') {
        hasAnyValue = true;
      }
    }

    if (!hasAnyValue) continue;
    const namaA = String(cols[colIdxNama] || '').trim();
    if (r !== headerRowIdx && namaA !== '' && isSummaryRow(namaA)) continue;

    out.push({
      _sheet: sheetName,
      _rowIndex: r + 1,
      _cols: cols,
      _colHeaders: colHeaders,
      'NAMA STAF': namaA,
      TEAM: String(cols[colIdxTeam] || '').trim(),
      'PAR BARU': cols[colIdxParBaru],
      'OS BERKURANG': cols[colIdxOsBerkurang],
      'PAR SELESAI': cols[colIdxParSelesai],
      'OS PERUBAHAN': cols[colIdxOsPerubahan],
      'NON UMUM': cols[colIdxNonUmum],
      TPK: cols[colIdxTpk],
      'OS POKOK TPK': cols[colIdxOsPokokTpk],
      AGT: cols[colIdxAgt],
      'JUMLAH MONITORING': cols[colIdxMonitoring],
      'TOTAL POIN STAF': cols[colIdxTotalPoin],
      '% OTSTANDING PAR ': cols[colIdxPctOsPar],
      'TARGET PAR': cols[colIdxTargetPar],
      'OTSTANDING PAR': cols[colIdxOsPar],
    });
  }
  return out;
}

function cleanAutoHeaderCell(val: unknown): string {
  const s = String(val ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s || /^(KOLOM|COL)[_\s]*\d+$/i.test(s)) return '';
  return s;
}

export function extractRekapSheetData(
  rawRows: unknown[],
  sheetName: ProgresPeriod,
  config?: Partial<RekapSheetConfig> | null
): {
  config: RekapSheetConfig;
  headerCells: string[];
  dataRows: RekapRow[];
} {
  const cfg = sanitizeRekapSheetConfig(config);
  if (!Array.isArray(rawRows) || rawRows.length === 0) {
    return { config: cfg, headerCells: [], dataRows: [] };
  }

  const rows: RekapRow[] = Array.isArray(rawRows[0])
    ? normalizeRekapSheetRows(rawRows, sheetName)
    : (rawRows as RekapRow[]);

  if (rows.length === 0) {
    return { config: cfg, headerCells: [], dataRows: [] };
  }

  let topHeadersRaw: unknown[] = [];
  for (const r of rows) {
    if (Array.isArray(r._colHeaders) && r._colHeaders.length > 0) {
      topHeadersRaw = r._colHeaders;
      break;
    }
  }
  const topHeaders = topHeadersRaw.map(cleanAutoHeaderCell);

  const indexedRows = rows.map((row, idx) => ({
    row,
    rowNum:
      typeof row._rowIndex === 'number' && Number.isFinite(row._rowIndex)
        ? row._rowIndex
        : idx + 2,
  }));

  let headerCells: string[] = [];
  if (cfg.headerRow === 1) {
    headerCells = topHeaders;
  } else {
    const matchedHeaderRow = indexedRows.find(
      (entry) => entry.rowNum === cfg.headerRow
    );
    if (matchedHeaderRow && Array.isArray(matchedHeaderRow.row._cols)) {
      headerCells = matchedHeaderRow.row._cols.map(cleanAutoHeaderCell);
    }
  }

  const candidateRows: RekapRow[] = [];
  if (cfg.dataStartRow === 1 && cfg.headerRow !== 1 && topHeaders.length > 0) {
    candidateRows.push({
      _sheet: sheetName,
      _rowIndex: 1,
      _cols: topHeadersRaw.map((v) =>
        v !== undefined && v !== null ? (v as string | number) : ''
      ),
      _colHeaders: topHeaders,
    });
  }

  indexedRows.forEach(({ row, rowNum }) => {
    if (rowNum >= cfg.dataStartRow && rowNum !== cfg.headerRow) {
      candidateRows.push(row);
    }
  });

  const dataRows = candidateRows.filter((r) => {
    const nama = String(
      getRekapCellByCol(r, cfg.namaStaf, DEFAULT_REKAP_SHEET_CONFIG.namaStaf) ??
        ''
    ).trim();
    return Boolean(nama) && !isTahunanHeaderOrSummary(nama);
  });

  return { config: cfg, headerCells, dataRows };
}

export function normalizeGenericSheetRows(rows: unknown[]): GenericSheetRow[] {
  if (!Array.isArray(rows) || rows.length === 0) return [];
  if (rows[0] && !Array.isArray(rows[0]) && typeof rows[0] === 'object') {
    return rows as GenericSheetRow[];
  }

  const countFilledCells = (row: unknown): number => {
    if (!Array.isArray(row)) return 0;
    let count = 0;
    for (const v of row) {
      if (v !== undefined && v !== null && String(v).trim() !== '') {
        count++;
      }
    }
    return count;
  };

  // Jika baris pertama hanya banner/judul (<= 2 sel terisi) sedangkan baris 2..5 punya >= 5 kolom header, gunakan baris header sebenarnya
  let headerRowIdx = 0;
  const row0Filled = countFilledCells(rows[0]);
  if (row0Filled <= 2) {
    const scanLimit = Math.min(rows.length, 5);
    for (let r = 1; r < scanLimit; r++) {
      if (countFilledCells(rows[r]) >= 5) {
        headerRowIdx = r;
        break;
      }
    }
  }

  const headerRow = Array.isArray(rows[headerRowIdx])
    ? (rows[headerRowIdx] as unknown[])
    : [];
  const headers = headerRow.map((h, idx) => {
    const clean =
      h !== undefined && h !== null
        ? String(h).replace(/\s+/g, ' ').trim()
        : '';
    return clean || `COL_${idx}`;
  });

  const out: GenericSheetRow[] = [];
  for (let r = headerRowIdx + 1; r < rows.length; r++) {
    const rowArr = rows[r];
    if (!Array.isArray(rowArr)) continue;
    const hasAnyValue = rowArr.some(
      (v) => v !== undefined && v !== null && String(v).trim() !== ''
    );
    if (!hasAnyValue) continue;

    const obj: GenericSheetRow = {
      _rowIndex: r + 1,
      _cols: rowArr as (string | number)[],
      _colHeaders: headers,
    };
    headers.forEach((h, idx) => {
      if (!(h in obj)) {
        obj[h] =
          rowArr[idx] !== undefined && rowArr[idx] !== null
            ? (rowArr[idx] as string | number)
            : '';
      }
    });
    out.push(obj);
  }
  return out;
}

export function getRekapCell(row: RekapRow, colIndex: number): unknown {
  const semanticKey = REKAP_SEMANTIC_KEY_BY_INDEX[colIndex];
  if (
    semanticKey &&
    Object.prototype.hasOwnProperty.call(row, semanticKey) &&
    row[semanticKey] !== undefined
  ) {
    return row[semanticKey];
  }
  if (
    Array.isArray(row._cols) &&
    row._cols[colIndex] !== undefined &&
    row._cols[colIndex] !== ''
  ) {
    return row._cols[colIndex];
  }
  return semanticKey ? row[semanticKey] : '';
}

function extractPositionSuffixFromIdTitle(idTitle?: string | null): string {
  const raw = String(idTitle || '').trim();
  if (!raw || !raw.includes('·')) return '';
  const parts = raw.split('·');
  return String(parts[parts.length - 1] || '').trim();
}

export function isMsaOrFsaPosition(posOrRole?: string | null): boolean {
  const s = String(posOrRole || '')
    .toUpperCase()
    .trim();
  if (!s) return false;
  return (
    /\b(MSA|FSA)\b/.test(s) ||
    s.includes('MSA/FSA') ||
    s.includes('FSA/MSA') ||
    s.includes('MSAFSA') ||
    s.includes('FSAMSA')
  );
}

export function isMsaOrFsaProfile(profile: Partial<UserProfile>): boolean {
  return (
    isMsaOrFsaPosition(profile.position) ||
    isMsaOrFsaPosition(profile.role) ||
    isMsaOrFsaPosition(extractPositionSuffixFromIdTitle(profile.idTitle))
  );
}

export function isTamuPosition(posOrRole?: string | null): boolean {
  const s = String(posOrRole || '')
    .toUpperCase()
    .trim();
  if (!s) return false;
  return s === 'TAMU' || /\bTAMU\b/.test(s);
}

export function isTamuProfile(profile: Partial<UserProfile>): boolean {
  return isTamuPosition(profile.position) || isTamuPosition(profile.role);
}

export function isAsmenPosition(posOrRole?: string | null): boolean {
  const s = String(posOrRole || '')
    .replace(/\s+/g, ' ')
    .toUpperCase()
    .trim();
  if (!s || isTamuPosition(s)) return false;
  return (
    /\b(ASMEN|ASMAN|ASSMEN|ASSMAN)\b/.test(s) ||
    s.includes('ASISTEN MANAJER') ||
    s.includes('ASISTEN MANAGER') ||
    /\bAS\.?\s*(MANAJER|MANAGER)\b/.test(s) ||
    /\bASST\.?\s*(MANAJER|MANAGER)\b/.test(s)
  );
}

export function isAsmenProfile(profile: Partial<UserProfile>): boolean {
  return (
    isAsmenPosition(profile.position) ||
    isAsmenPosition(profile.role) ||
    isAsmenPosition(extractPositionSuffixFromIdTitle(profile.idTitle))
  );
}

export function isManagerTitlePosition(posOrRole?: string | null): boolean {
  const s = String(posOrRole || '')
    .toUpperCase()
    .trim();
  if (!s || isTamuPosition(s) || isAsmenPosition(s)) return false;
  return (
    s.includes('MANAGER') ||
    s.includes('MANAJER') ||
    s.includes('ADMIN')
  );
}

export function isStafLapangPosition(posOrRole?: string | null): boolean {
  const s = String(posOrRole || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (
    !s ||
    isTamuPosition(s) ||
    isAsmenPosition(s) ||
    isMsaOrFsaPosition(s) ||
    isManagerTitlePosition(s)
  ) {
    return false;
  }
  return (
    s.includes('STAF') ||
    s.includes('STAFF') ||
    s.includes('LAPANG') ||
    s.includes('FIELD') ||
    /\b(AO|FO)\b/.test(s)
  );
}

export function isStafLapangProfile(profile: Partial<UserProfile>): boolean {
  if (
    isTamuProfile(profile) ||
    isAsmenProfile(profile) ||
    isMsaOrFsaProfile(profile) ||
    isManagerTitlePosition(profile.position) ||
    isManagerTitlePosition(profile.role)
  ) {
    return false;
  }
  return (
    isStafLapangPosition(profile.position) || isStafLapangPosition(profile.role)
  );
}

export type UserRoleScope =
  | 'MANAJER'
  | 'ASMEN'
  | 'MSA_FSA'
  | 'TAMU'
  | 'STAF_LAPANG';

export function resolveUserRoleScope(
  profile: Partial<UserProfile>,
  cloudAccessStatus?: string
): UserRoleScope {
  if (isTamuProfile(profile)) return 'TAMU';
  if (
    isManagerTitlePosition(profile.position) ||
    isManagerTitlePosition(profile.role)
  ) {
    return 'MANAJER';
  }
  if (isAsmenProfile(profile)) return 'ASMEN';
  if (isMsaOrFsaProfile(profile)) return 'MSA_FSA';
  if (isStafLapangProfile(profile)) return 'STAF_LAPANG';

  const hasExplicitPosOrRole = Boolean(
    String(profile.position || '').trim() || String(profile.role || '').trim()
  );
  if (!hasExplicitPosOrRole && cloudAccessStatus === 'ADMIN') {
    return 'MANAJER';
  }
  return 'STAF_LAPANG';
}

export function isManagerOrAdminProfile(
  profile: UserProfile,
  cloudAccessStatus?: string
): boolean {
  if (profile.isLocalPreview) return false;
  const scope = resolveUserRoleScope(profile, cloudAccessStatus);
  if (scope === 'TAMU') return false;
  return (
    scope === 'MANAJER' ||
    scope === 'ASMEN' ||
    scope === 'MSA_FSA' ||
    profile.accessMode === 'FULL'
  );
}

export function normalizeStaffName(val: unknown): string {
  return String(val ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function stripStaffPunctuation(normVal: string): string {
  return normVal
    .replace(/[.,/\\_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

const CANONICAL_NAME_GROUPS: ReadonlyArray<ReadonlySet<string>> = [
  new Set([
    'm',
    'moh',
    'muh',
    'moch',
    'mohd',
    'muhd',
    'muhammad',
    'mohammad',
    'mochammad',
    'muhamad',
    'mohamad',
    'mochamad',
  ]),
  new Set(['abd', 'abdul', 'abdur', 'abdulah', 'abdullah']),
  new Set(['ach', 'ahm', 'ahmad', 'achmad', 'akhmad']),
  new Set(['s', 'st', 'siti', 'sri']),
];

function isPrefixGroupToken(tok: string): boolean {
  return (
    tok.length <= 1 ||
    CANONICAL_NAME_GROUPS.some((group) => group.has(tok))
  );
}

function areStaffTokensEquivalent(a: string, b: string): boolean {
  if (!a || !b) return false;
  if (a === b) return true;
  if ((a.length === 1 && b.startsWith(a)) || (b.length === 1 && a.startsWith(b))) {
    return true;
  }
  for (const group of CANONICAL_NAME_GROUPS) {
    if (group.has(a) && group.has(b)) {
      return true;
    }
  }
  if (
    (a.length >= 3 && b.startsWith(a)) ||
    (b.length >= 3 && a.startsWith(b))
  ) {
    return true;
  }
  return false;
}

function matchesSingleStaffCandidate(normRow: string, normFilter: string): boolean {
  if (!normFilter) return true;
  if (!normRow || normRow === '-' || isSummaryRow(normRow)) {
    return false;
  }

  if (normRow === normFilter) {
    return true;
  }

  const cleanRow = stripStaffPunctuation(normRow);
  const cleanFilter = stripStaffPunctuation(normFilter);
  if (!cleanRow || !cleanFilter) return false;

  if (cleanRow === cleanFilter) {
    return true;
  }

  const rowTokens = cleanRow.split(' ').filter(Boolean);
  const filterTokens = cleanFilter.split(' ').filter(Boolean);

  if (rowTokens.length === 0 || filterTokens.length === 0) {
    return false;
  }

  // Exact full-token / clean substring containment (e.g. "asmad" vs "m asmad" or "muhammad asmad")
  if (filterTokens.length === 1 && cleanFilter.length >= 3) {
    if (
      rowTokens.includes(cleanFilter) ||
      (cleanFilter.length >= 4 && cleanRow.includes(cleanFilter))
    ) {
      return true;
    }
  }
  if (rowTokens.length === 1 && cleanRow.length >= 3) {
    if (
      filterTokens.includes(cleanRow) ||
      (cleanRow.length >= 4 && cleanFilter.includes(cleanRow))
    ) {
      return true;
    }
  }

  if (
    filterTokens.length >= 2 &&
    rowTokens.length >= 2 &&
    (cleanRow.includes(cleanFilter) || cleanFilter.includes(cleanRow))
  ) {
    return true;
  }

  // Initial / abbreviation token matching (e.g. "M. Asmad" <-> "Muhammad Asmad", "Moh. Asmad", "M. Asmad S.")
  const shorter =
    filterTokens.length <= rowTokens.length ? filterTokens : rowTokens;
  const longer =
    filterTokens.length <= rowTokens.length ? rowTokens : filterTokens;

  const usedLonger = new Set<number>();
  let hasDistinctiveMatch = false;

  for (const sTok of shorter) {
    let matchedIdx = -1;
    let matchedDistinctive = false;

    // Prefer exact match first
    for (let i = 0; i < longer.length; i++) {
      if (usedLonger.has(i)) continue;
      if (sTok === longer[i]) {
        matchedIdx = i;
        matchedDistinctive = sTok.length >= 3 && !isPrefixGroupToken(sTok);
        break;
      }
    }

    // Fallback to initial / canonical group / prefix match
    if (matchedIdx === -1) {
      for (let i = 0; i < longer.length; i++) {
        if (usedLonger.has(i)) continue;
        const lTok = longer[i];
        if (areStaffTokensEquivalent(sTok, lTok)) {
          matchedIdx = i;
          if (
            !isPrefixGroupToken(sTok) &&
            !isPrefixGroupToken(lTok) &&
            Math.min(sTok.length, lTok.length) >= 4
          ) {
            matchedDistinctive = true;
          }
          break;
        }
      }
    }

    if (matchedIdx === -1) {
      return false;
    }
    usedLonger.add(matchedIdx);
    if (matchedDistinctive) {
      hasDistinctiveMatch = true;
    }
  }

  return hasDistinctiveMatch;
}

export interface GlobalStaffSessionFilter {
  roleScope: UserRoleScope;
  isFullBranchAccess: boolean;
  canEditBranchConfig: boolean;
  isReadOnlyGuest: boolean;
  isStaffRestricted: boolean;
  displayName: string | null;
  candidates: string[];
  matches: (rowStaffName: unknown) => boolean;
}

export function createGlobalStaffSessionFilter(
  profile: UserProfile,
  cloudAccessStatus?: string
): GlobalStaffSessionFilter {
  const roleScope = resolveUserRoleScope(profile, cloudAccessStatus);

  // Mode Pratinjau Lokal (Manajer mengunjungi profil akun lain):
  // - Untuk ASMEN dan MSA/FSA: pertahankan tampilan penuh cabang sesuai perannya (seragam dengan Manajer).
  // - Untuk TAMU: pertahankan tampilan penuh cabang khusus mode hanya-lihat.
  // - Untuk STAF LAPANG: selalu kunci & saring seluruh data hanya untuk nama staf yang dipratinjau,
  //   meskipun akun induknya Manajer atau Akses Semua Fitur staf tersebut dicentang.
  if (profile.isLocalPreview) {
    if (roleScope === 'ASMEN' || roleScope === 'MSA_FSA') {
      return {
        roleScope,
        isFullBranchAccess: true,
        canEditBranchConfig: true,
        isReadOnlyGuest: false,
        isStaffRestricted: false,
        displayName: null,
        candidates: [],
        matches: () => true,
      };
    }

    if (roleScope === 'TAMU') {
      return {
        roleScope: 'TAMU',
        isFullBranchAccess: true,
        canEditBranchConfig: false,
        isReadOnlyGuest: true,
        isStaffRestricted: false,
        displayName: null,
        candidates: [],
        matches: () => true,
      };
    }

    const rawCandidates = [profile.name, profile.assignedStaff];
    const seen = new Set<string>();
    const candidates: string[] = [];

    for (const raw of rawCandidates) {
      const norm = normalizeStaffName(raw);
      if (!norm || norm === '-' || norm === 'all' || seen.has(norm)) continue;
      seen.add(norm);
      candidates.push(norm);
    }

    const cleanName = String(profile.name || '')
      .replace(/\u00A0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    const cleanAssigned = String(profile.assignedStaff || '')
      .replace(/\u00A0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    const displayRaw =
      cleanName && cleanName !== '-'
        ? cleanName
        : cleanAssigned && cleanAssigned.toUpperCase() !== 'ALL'
        ? cleanAssigned
        : '';
    const displayName = displayRaw ? displayRaw.toUpperCase() : null;

    return {
      roleScope: 'STAF_LAPANG',
      isFullBranchAccess: false,
      canEditBranchConfig: false,
      isReadOnlyGuest: false,
      isStaffRestricted: true,
      displayName,
      candidates,
      matches: (rowStaffName: unknown) => {
        if (candidates.length === 0) return false;
        const normRow = normalizeStaffName(rowStaffName);
        if (!normRow || normRow === '-' || isSummaryRow(normRow)) {
          return false;
        }
        return candidates.some((cand) =>
          matchesSingleStaffCandidate(normRow, cand)
        );
      },
    };
  }

  if (
    roleScope === 'MANAJER' ||
    roleScope === 'ASMEN' ||
    roleScope === 'MSA_FSA'
  ) {
    return {
      roleScope,
      isFullBranchAccess: true,
      canEditBranchConfig: true,
      isReadOnlyGuest: false,
      isStaffRestricted: false,
      displayName: null,
      candidates: [],
      matches: () => true,
    };
  }

  if (roleScope === 'TAMU') {
    return {
      roleScope,
      isFullBranchAccess: true,
      canEditBranchConfig: false,
      isReadOnlyGuest: true,
      isStaffRestricted: false,
      displayName: null,
      candidates: [],
      matches: () => true,
    };
  }

  if (profile.accessMode === 'FULL') {
    return {
      roleScope: 'STAF_LAPANG',
      isFullBranchAccess: true,
      canEditBranchConfig: true,
      isReadOnlyGuest: false,
      isStaffRestricted: false,
      displayName: null,
      candidates: [],
      matches: () => true,
    };
  }

  const rawCandidates = [profile.name, profile.assignedStaff];
  const seen = new Set<string>();
  const candidates: string[] = [];

  for (const raw of rawCandidates) {
    const norm = normalizeStaffName(raw);
    if (!norm || norm === '-' || norm === 'all' || seen.has(norm)) continue;
    seen.add(norm);
    candidates.push(norm);
  }

  const cleanName = String(profile.name || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const cleanAssigned = String(profile.assignedStaff || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const displayRaw =
    cleanName && cleanName !== '-'
      ? cleanName
      : cleanAssigned && cleanAssigned.toUpperCase() !== 'ALL'
      ? cleanAssigned
      : '';
  const displayName = displayRaw ? displayRaw.toUpperCase() : null;

  return {
    roleScope: 'STAF_LAPANG',
    isFullBranchAccess: false,
    canEditBranchConfig: false,
    isReadOnlyGuest: false,
    isStaffRestricted: true,
    displayName,
    candidates,
    matches: (rowStaffName: unknown) => {
      if (candidates.length === 0) return false;
      const normRow = normalizeStaffName(rowStaffName);
      if (!normRow || normRow === '-' || isSummaryRow(normRow)) {
        return false;
      }
      return candidates.some((cand) =>
        matchesSingleStaffCandidate(normRow, cand)
      );
    },
  };
}

export function getStaffAccessFilter(profile: UserProfile): string | null {
  const sessionFilter = createGlobalStaffSessionFilter(profile);
  return sessionFilter.isStaffRestricted ? sessionFilter.displayName : null;
}

export function matchesStaffFilter(
  rowStaffName: unknown,
  filterName: string | string[] | null
): boolean {
  if (filterName === null || filterName === undefined) return true;
  if (Array.isArray(filterName)) {
    const valid = filterName
      .map((v) => normalizeStaffName(v))
      .filter((v) => Boolean(v) && v !== '-' && v !== 'all');
    if (valid.length === 0) return true;
    const normRow = normalizeStaffName(rowStaffName);
    if (!normRow || normRow === '-' || isSummaryRow(normRow)) return false;
    return valid.some((cand) => matchesSingleStaffCandidate(normRow, cand));
  }
  const normFilter = normalizeStaffName(filterName);
  if (!normFilter) return true;
  const normRow = normalizeStaffName(rowStaffName);
  return matchesSingleStaffCandidate(normRow, normFilter);
}

export function getAccessibleRekapRows(
  sheets: ExcelSheetsMap,
  sheetName: ProgresPeriod,
  profile: UserProfile,
  sheetConfig?: Partial<RekapSheetConfig> | null,
  cloudAccessStatus?: string
): RekapRow[] {
  const rawRows = getSheetRowsCaseInsensitive(sheets, sheetName);
  const { config, dataRows } = extractRekapSheetData(
    rawRows,
    sheetName,
    sheetConfig
  );
  const sessionFilter = createGlobalStaffSessionFilter(
    profile,
    cloudAccessStatus
  );

  if (sessionFilter.isFullBranchAccess) {
    return dataRows;
  }

  return dataRows.filter((r) => {
    const nama = String(
      getRekapCellByCol(
        r,
        config.namaStaf,
        DEFAULT_REKAP_SHEET_CONFIG.namaStaf
      ) ?? ''
    ).trim();
    return sessionFilter.matches(nama);
  });
}

const PROGRES_MONTH_SHEET_ORDER: Record<string, number> = {
  JANUARI: 1,
  JAN: 1,
  JANUARY: 1,
  FEBRUARI: 2,
  FEB: 2,
  FEBRUARY: 2,
  MARET: 3,
  MAR: 3,
  MARCH: 3,
  APRIL: 4,
  APR: 4,
  MEI: 5,
  MAY: 5,
  JUNI: 6,
  JUN: 6,
  JUNE: 6,
  JULI: 7,
  JUL: 7,
  JULY: 7,
  AGUSTUS: 8,
  AGT: 8,
  AGU: 8,
  AUG: 8,
  AUGUST: 8,
  SEPTEMBER: 9,
  SEP: 9,
  SEPT: 9,
  OKTOBER: 10,
  OKT: 10,
  OCT: 10,
  OCTOBER: 10,
  NOVEMBER: 11,
  NOV: 11,
  NOPEMBER: 11,
  DESEMBER: 12,
  DES: 12,
  DEC: 12,
  DECEMBER: 12,
};

function isDelinquencyParSheetName(upperName: string): boolean {
  const norm = upperName.replace(/[^A-Z0-9]+/g, ' ').trim();
  return (
    norm.includes('DELIQUENSY') ||
    norm.includes('DELINKUENSI') ||
    norm.includes('DELINQUENCY') ||
    norm.includes('DELIQUENSI') ||
    norm.includes('DELIQUENCY') ||
    norm.includes('DELIKUENSI') ||
    /\bPERUBAHAN\s+DELI[NQK]/.test(norm)
  );
}

function getMonthSheetOrder(upperName: string): number {
  const firstToken = upperName.replace(/[^A-Z]+/g, ' ').trim().split(' ')[0] || '';
  if (firstToken in PROGRES_MONTH_SHEET_ORDER) {
    return PROGRES_MONTH_SHEET_ORDER[firstToken];
  }
  return 0;
}

export function parseWorkbookArrayBuffer(
  buffer: ArrayBuffer
): { sheets: ExcelSheetsMap; sheetCount: number } {
  const data = new Uint8Array(buffer);
  const workbook = XLSX.read(data, { type: 'array', cellDates: false });

  const parsedSheets: ExcelSheetsMap = {
    'DETAIL PAR': [],
    'DETAIL MONITORING': [],
    'DETAIL PENCAIRAN DAN TPK': [],
    ADM: [],
    BULANAN: [],
    TAHUNAN: [],
    'LAIN-LAIN': [],
    SPL: [],
    CTAP: [],
    MASTER: [],
  };

  let hasExactDetailPar = false;
  let hasExactDetailPencairan = false;
  let hasExactLainLain = false;
  let hasExactMaster = false;
  let hasExactBulanan = false;
  let hasExactTahunan = false;
  const monthFallbackCandidates: Array<{
    order: number;
    rawMatrix: unknown[][];
    jsonRows: GenericSheetRow[];
  }> = [];
  let rekapStafFallbackMatrix: unknown[][] | null = null;

  workbook.SheetNames.forEach((sheetName) => {
    const upperName = sheetName.replace(/\s+/g, ' ').trim().toUpperCase();
    const worksheet = workbook.Sheets[sheetName];
    const rawMatrix = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      defval: '',
      raw: true,
    }) as unknown[][];

    if (upperName === 'BULANAN' || upperName === 'TAHUNAN') {
      parsedSheets[upperName] = normalizeRekapSheetRows(rawMatrix, upperName);
      if (upperName === 'BULANAN') hasExactBulanan = true;
      if (upperName === 'TAHUNAN') hasExactTahunan = true;
    } else if (upperName === 'SPL') {
      // Sheet SPL: rentang kolom A (0) sampai AG (32), Baris 1 Header, Baris 2+ Data Staf
      const splMatrix = rawMatrix.map((row) =>
        Array.isArray(row) ? row.slice(0, 33) : []
      );
      parsedSheets['SPL'] = normalizeGenericSheetRows(splMatrix);
    } else if (upperName === 'CTAP') {
      // Sheet CTAP: pertahankan seluruh kolom aktif (minimal 64/BL, melebar otomatis hingga kolom terisi terakhir maks 96)
      let maxUsedCols = 64;
      for (let r = 0; r < rawMatrix.length; r++) {
        const row = rawMatrix[r];
        if (!Array.isArray(row)) continue;
        for (let c = Math.min(row.length, 96) - 1; c >= maxUsedCols; c--) {
          const val = row[c];
          if (val !== undefined && val !== null && String(val).trim() !== '') {
            maxUsedCols = c + 1;
            break;
          }
        }
      }
      const ctapMatrix = rawMatrix.map((row) =>
        Array.isArray(row) ? row.slice(0, maxUsedCols) : []
      );
      parsedSheets['CTAP'] = normalizeGenericSheetRows(ctapMatrix);
    } else if (upperName === 'MASTER') {
      parsedSheets['MASTER'] = normalizeGenericSheetRows(rawMatrix);
      hasExactMaster = true;
    } else {
      const jsonRows = normalizeGenericSheetRows(rawMatrix);
      const monthOrder = getMonthSheetOrder(upperName);
      if (upperName === 'DETAIL PAR') {
        parsedSheets['DETAIL PAR'] = jsonRows;
        hasExactDetailPar = true;
      } else if (
        upperName === 'DETAIL PENCAIRAN DAN TPK' ||
        upperName === 'DETAIL PENCAIRAN & TPK'
      ) {
        parsedSheets['DETAIL PENCAIRAN DAN TPK'] = jsonRows;
        hasExactDetailPencairan = true;
      } else if (upperName === 'LAIN-LAIN' || upperName === 'LAIN LAIN') {
        parsedSheets['LAIN-LAIN'] = jsonRows;
        hasExactLainLain = true;
      } else if (upperName in parsedSheets) {
        (parsedSheets as unknown as Record<string, unknown>)[upperName] = jsonRows;
      } else if (
        upperName.includes('PAR') ||
        isDelinquencyParSheetName(upperName)
      ) {
        if (!hasExactDetailPar && parsedSheets['DETAIL PAR'].length === 0) {
          parsedSheets['DETAIL PAR'] = jsonRows;
        }
      } else if (upperName.includes('MONITOR')) {
        parsedSheets['DETAIL MONITORING'] = jsonRows;
      } else if (upperName.includes('PENCAIRAN')) {
        if (
          !hasExactDetailPencairan &&
          parsedSheets['DETAIL PENCAIRAN DAN TPK'].length === 0
        ) {
          parsedSheets['DETAIL PENCAIRAN DAN TPK'] = jsonRows;
        }
      } else if (upperName.includes('ADM')) {
        parsedSheets['ADM'] = jsonRows;
      } else if (upperName.includes('BULAN')) {
        if (!hasExactBulanan) {
          parsedSheets['BULANAN'] = normalizeRekapSheetRows(rawMatrix, 'BULANAN');
        }
      } else if (upperName.includes('TAHUN')) {
        if (!hasExactTahunan) {
          parsedSheets['TAHUNAN'] = normalizeRekapSheetRows(rawMatrix, 'TAHUNAN');
        }
      } else if (
        upperName.includes('REKAP STAF') ||
        upperName.includes('REKAP STAFF')
      ) {
        rekapStafFallbackMatrix = rawMatrix;
      } else if (monthOrder > 0) {
        monthFallbackCandidates.push({ order: monthOrder, rawMatrix, jsonRows });
      } else if (upperName.includes('MASTER')) {
        if (!hasExactMaster && parsedSheets['MASTER'].length === 0) {
          parsedSheets['MASTER'] = jsonRows;
        }
      } else if (!hasExactLainLain && parsedSheets['LAIN-LAIN'].length === 0) {
        parsedSheets['LAIN-LAIN'] = jsonRows;
      }
    }
  });

  // Fallback jika file Progres Berjalan (mis. PROGRES_DESEMBER_1_revisi.xlsx) memakai nama bulan / REKAP STAF alih-alih BULANAN
  if (parsedSheets['BULANAN'].length === 0) {
    if (monthFallbackCandidates.length > 0) {
      const sorted = [...monthFallbackCandidates].sort(
        (a, b) => b.order - a.order
      );
      for (const cand of sorted) {
        const normalized = normalizeRekapSheetRows(cand.rawMatrix, 'BULANAN');
        if (normalized.length > 0) {
          parsedSheets['BULANAN'] = normalized;
          break;
        }
      }
    } else if (rekapStafFallbackMatrix) {
      parsedSheets['BULANAN'] = normalizeRekapSheetRows(
        rekapStafFallbackMatrix,
        'BULANAN'
      );
    }
  }
  if (parsedSheets['TAHUNAN'].length === 0 && rekapStafFallbackMatrix) {
    parsedSheets['TAHUNAN'] = normalizeRekapSheetRows(
      rekapStafFallbackMatrix,
      'TAHUNAN'
    );
  }

  return {
    sheets: parsedSheets,
    sheetCount: workbook.SheetNames.length,
  };
}

export const DEFAULT_PAR_THRESHOLDS: ParThresholdsConfig = {
  sehatMax: 5,
  waspadaMax: 10,
};

export function sanitizeParThresholds(
  raw?: Partial<ParThresholdsConfig> | null
): ParThresholdsConfig {
  const rawSehat = Number(raw?.sehatMax);
  const rawWaspada = Number(raw?.waspadaMax);
  const sehatMax =
    Number.isFinite(rawSehat) && rawSehat > 0 && rawSehat < 100
      ? Math.round(rawSehat * 100) / 100
      : DEFAULT_PAR_THRESHOLDS.sehatMax;
  const waspadaMax =
    Number.isFinite(rawWaspada) && rawWaspada > sehatMax && rawWaspada <= 100
      ? Math.round(rawWaspada * 100) / 100
      : Math.max(
          DEFAULT_PAR_THRESHOLDS.waspadaMax,
          Math.round((sehatMax + 1) * 100) / 100
        );
  if (waspadaMax <= sehatMax || waspadaMax > 100) {
    return { ...DEFAULT_PAR_THRESHOLDS };
  }
  return { sehatMax, waspadaMax };
}

export function formatThresholdPctValue(val: number): string {
  const safe = Number.isFinite(val) ? Math.round(val * 100) / 100 : 0;
  return String(safe).replace('.', ',');
}

export function sanitizeExcelColLetter(
  val: unknown,
  fallback = 'A'
): string {
  const letters = String(val ?? '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z]/g, '')
    .slice(0, 3);
  if (!letters) return fallback;
  const idx = excelColLetterToIndex(letters);
  if (idx < 0 || idx > 119) return fallback;
  return letters;
}

export function sanitizeTableCustomizationEntry(
  raw?: Partial<TableCustomizationEntry> | null,
  defaults?: Partial<TableCustomizationEntry>
): TableCustomizationEntry {
  const defStart = sanitizeExcelColLetter(defaults?.startCol || 'A', 'A');
  const defEnd = sanitizeExcelColLetter(defaults?.endCol || 'J', 'J');
  let startCol = sanitizeExcelColLetter(raw?.startCol, defStart);
  let endCol = sanitizeExcelColLetter(raw?.endCol, defEnd);
  if (excelColLetterToIndex(endCol) < excelColLetterToIndex(startCol)) {
    const tmp = startCol;
    startCol = endCol;
    endCol = tmp;
  }

  const parsedHeaderRow = Number(raw?.headerRow);
  const headerRow =
    Number.isFinite(parsedHeaderRow) && parsedHeaderRow >= 1
      ? Math.min(1000, Math.floor(parsedHeaderRow))
      : Math.max(1, Math.min(1000, Math.floor(Number(defaults?.headerRow) || 1)));

  const parsedDataStartRow = Number(raw?.dataStartRow);
  const dataStartRow =
    Number.isFinite(parsedDataStartRow) && parsedDataStartRow >= 1
      ? Math.min(5000, Math.floor(parsedDataStartRow))
      : Math.max(
          1,
          Math.min(5000, Math.floor(Number(defaults?.dataStartRow) || 2))
        );

  const rawSheet = String(raw?.sheet ?? defaults?.sheet ?? '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 64);

  const customHeaders: Record<string, string> = {};
  if (raw?.customHeaders && typeof raw.customHeaders === 'object') {
    let count = 0;
    for (const [k, v] of Object.entries(raw.customHeaders)) {
      if (count >= 64) break;
      const safeKey = String(k || '')
        .replace(/[^a-zA-Z0-9_-]/g, '')
        .slice(0, 48);
      const safeVal = String(v ?? '')
        .replace(/[\r\n]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
        .slice(0, 80);
      if (safeKey && safeVal) {
        customHeaders[safeKey] = safeVal;
        count += 1;
      }
    }
  }

  const customMapping: Record<string, string> = {};
  if (raw?.customMapping && typeof raw.customMapping === 'object') {
    let count = 0;
    for (const [k, v] of Object.entries(raw.customMapping)) {
      if (count >= 64) break;
      const safeKey = String(k || '')
        .replace(/[^a-zA-Z0-9_-]/g, '')
        .slice(0, 48);
      const letters = String(v ?? '')
        .trim()
        .toUpperCase()
        .replace(/[^A-Z]/g, '')
        .slice(0, 3);
      if (safeKey && letters) {
        const idx = excelColLetterToIndex(letters);
        if (idx >= 0 && idx <= 119) {
          customMapping[safeKey] = letters;
          count += 1;
        }
      }
    }
  }

  return {
    useRangeMode: Boolean(raw?.useRangeMode),
    sheet: rawSheet,
    startCol,
    endCol,
    headerRow,
    dataStartRow,
    customHeaders,
    customMapping,
  };
}

export function sanitizeTableCustomizations(
  raw?: Record<string, Partial<TableCustomizationEntry>> | null
): TableCustomizationsMap {
  const out: TableCustomizationsMap = {};
  if (!raw || typeof raw !== 'object') return out;
  let count = 0;
  for (const [tableId, entry] of Object.entries(raw)) {
    if (count >= 30) break;
    const safeId = String(tableId || '')
      .replace(/[^a-zA-Z0-9_-]/g, '')
      .slice(0, 64);
    if (!safeId || !entry || typeof entry !== 'object') continue;
    out[safeId] = sanitizeTableCustomizationEntry(entry);
    count += 1;
  }
  return out;
}

/**
 * Kunci unik stabil untuk item penyelesaian Monitoring / Kekurangan ADM
 * berbasis Kategori + Nama Anggota + Center (huruf kecil, tanpa spasi berlebih).
 * Menjamin banyak centang dari berbagai staf tidak saling menimpa (overwrite)
 * dan tetap stabil meski urutan baris Excel berubah.
 */
export function buildStableAdmChecklistKey(
  category: 'adm' | 'monitoring' | string,
  namaAnggota: string,
  center: string
): string {
  const normCat = String(category || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  const catPrefix =
    normCat.includes('adm') || normCat.includes('kekurangan')
      ? 'adm'
      : normCat.includes('mon')
      ? 'monitoring'
      : normCat.replace(/[^a-z0-9]+/g, '_') || 'item';

  const normAnggota = String(namaAnggota || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');

  const normCenter = String(center || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');

  return `${catPrefix}__${normAnggota || 'anggota'}__${normCenter || 'ctr'}`.slice(
    0,
    120
  );
}

/**
 * Kunci unik stabil khusus item Detail Kekurangan ADM berbasis
 * Nama Anggota + Center + Jenis Keterangan.
 * Dijamin aman untuk Firestore map key (tanpa prefix/suffix "__").
 */
export function buildStableAdmKekuranganKey(
  namaAnggota: string,
  center: string,
  jenisKeterangan: string
): string {
  const normToken = (raw: string, fallback: string, maxLen: number): string =>
    String(raw || '')
      .replace(/\u00A0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, maxLen) || fallback;

  const anggotaToken = normToken(namaAnggota, 'anggota', 42);
  const centerToken = normToken(center, 'ctr', 18);
  const ketToken = normToken(jenisKeterangan, 'ket', 42);
  return `adm_k_${anggotaToken}_${centerToken}_${ketToken}`
    .replace(/_+$/g, '')
    .slice(0, 118);
}

/**
 * Mengidentifikasi apakah sebuah kunci checklist milik Detail Kekurangan ADM
 * (bukan Rincian Monitoring).
 */
export function isAdmKekuranganChecklistKey(key: string): boolean {
  const k = String(key || '').trim();
  return k.startsWith('adm_k_') || k.startsWith('adm__') || k.startsWith('ADM_');
}

/**
 * Mengambil status checklist menggunakan kunci stabil baru dengan fallback
 * ke kunci stabil lama dan kunci berbasis indeks baris agar data lama tetap terbaca utuh.
 */
export function getAdmChecklistEntry(
  admChecklist:
    | Record<
        string,
        {
          done: boolean;
          note: string;
          completedAt?: string;
          adminNote?: string;
          returnedByAdmin?: boolean;
          returnedAtMs?: number;
          returnedByName?: string;
          verifiedByAdmin?: boolean;
          verifiedAtMs?: number;
          verifiedByName?: string;
          monitoringKey?: string;
        }
      >
    | undefined
    | null,
  stableKey: string,
  legacyKey?: string,
  extraFallbackKey?: string
) {
  if (!admChecklist) return undefined;
  return (
    admChecklist[stableKey] ||
    (legacyKey ? admChecklist[legacyKey] : undefined) ||
    (extraFallbackKey ? admChecklist[extraFallbackKey] : undefined)
  );
}

function normalizeCarryoverToken(raw: unknown, maxLen = 64): string {
  return String(raw ?? '')
    .replace(/\u00A0/g, ' ')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, maxLen);
}

function isPlaceholderIdentifier(raw: unknown): boolean {
  const s = String(raw ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  return !s || s === '-' || s === '—' || s === '--' || s === '0' || s === 'n/a';
}

function normalizeCarryoverDateToken(rawTglCair: unknown): string {
  const parsed = parseAndFormatDateParts(rawTglCair);
  if (parsed?.dateLabel) {
    const clean = normalizeCarryoverToken(parsed.dateLabel, 24);
    if (clean) return clean;
  }
  return normalizeCarryoverToken(rawTglCair, 24) || 'nodate';
}

/**
 * Kunci pencocokan unik item Monitoring untuk Auto-Carryover lintas file Excel:
 * 1. Utama: No. Pinjaman (Kolom D) -> "loan_<no_pinjaman>"
 * 2. Fallback: ID Anggota (Kolom C) + Tanggal Cair (Kolom H) -> "mbr_<id_anggota>_<tgl_cair>"
 * 3. Fallback terakhir (jika keduanya kosong): Nama Anggota + Center + Tanggal Cair
 * Hasil selalu aman sebagai Firestore map key (tanpa titik/slash, maks 100 karakter).
 */
export function buildMonitoringCarryoverKey(
  r: GenericSheetRow,
  columns?: Partial<MonitoringColumnsConfig> | null
): string {
  const fields = getMonitoringRowFields(r, columns);

  if (!isPlaceholderIdentifier(fields.noPinjaman)) {
    const loanToken = normalizeCarryoverToken(fields.noPinjaman, 84);
    if (loanToken) {
      return `loan_${loanToken}`.slice(0, 100);
    }
  }

  const dateToken = normalizeCarryoverDateToken(fields.rawTglCair);
  if (!isPlaceholderIdentifier(fields.idAnggota)) {
    const memberToken = normalizeCarryoverToken(fields.idAnggota, 60);
    if (memberToken) {
      return `mbr_${memberToken}_${dateToken}`.slice(0, 100);
    }
  }

  const nameToken = normalizeCarryoverToken(fields.namaAnggota, 48) || 'anggota';
  const ctrToken = normalizeCarryoverToken(fields.center, 16) || 'ctr';
  return `mon_${nameToken}_${ctrToken}_${dateToken}`.slice(0, 100);
}

export interface MonitoringAutoCarryoverResult {
  nextChecklist: AdmChecklistMap;
  registryUpserts: MonitoringCompletedMap;
  carriedOverCount: number;
  restoredNotesCount: number;
  excelOkeCount: number;
}

/**
 * Menempelkan otomatis status selesai (OKE) dan catatan verifikasi (Catatan manual & Catatan Admin)
 * dari riwayat penyelesaian monitoring Firebase saat file Excel baru di-upload.
 */
export function applyMonitoringAutoCarryover(params: {
  monitoringRows: GenericSheetRow[];
  completedRegistry: MonitoringCompletedMap;
  existingChecklist: AdmChecklistMap;
  monitoringColumns?: Partial<MonitoringColumnsConfig> | null;
  keteranganColLetter?: string;
  completedAtColLetter?: string;
  adminNoteColLetter?: string;
}): MonitoringAutoCarryoverResult {
  const cfg = sanitizeMonitoringColumns(params.monitoringColumns);
  const ketCol = params.keteranganColLetter || 'R';
  const compAtCol = params.completedAtColLetter || 'V';
  const admNoteCol = params.adminNoteColLetter || cfg.catatanAdmin || 'W';

  const nextChecklist: AdmChecklistMap = { ...(params.existingChecklist || {}) };
  const registryUpserts: MonitoringCompletedMap = {};
  const completedRegistry = params.completedRegistry || {};
  const nowIso = new Date().toISOString();

  let carriedOverCount = 0;
  let restoredNotesCount = 0;
  let excelOkeCount = 0;

  (params.monitoringRows || []).forEach((r, idx) => {
    const fields = getMonitoringRowFields(r, cfg);
    if (!fields.namaAnggota || isSummaryRow(fields.namaAnggota)) return;

    const stableKey = buildStableAdmChecklistKey(
      'Monitoring',
      fields.namaAnggota,
      fields.center
    );
    const legacyKey = `MON_${idx}_${fields.namaAnggota}_${fields.center}`.replace(
      /[^a-zA-Z0-9_]/g,
      '_'
    );
    const monitoringKey = buildMonitoringCarryoverKey(r, cfg);

    const existing = getAdmChecklistEntry(nextChecklist, stableKey, legacyKey);
    const excelIsOke = isMonitoringStatusOke(fields.statusMonitoring);
    const excelKet = getMonitoringKeteranganExcel(r, ketCol);
    const excelAdminNote = getMonitoringAdminNoteExcel(r, admNoteCol);
    const excelCompletedAtRaw = getMonitoringCompletedAtExcel(r, compAtCol);
    const excelCompletedAt =
      excelCompletedAtRaw !== undefined &&
      excelCompletedAtRaw !== null &&
      String(excelCompletedAtRaw).trim() !== ''
        ? String(excelCompletedAtRaw).trim()
        : '';

    const savedHistory = completedRegistry[monitoringKey];

    if (excelIsOke) {
      excelOkeCount += 1;
      const resolvedManualNote =
        excelKet ||
        String(existing?.note || '').trim() ||
        String(savedHistory?.manualNote || '').trim();
      const resolvedAdminNote =
        excelAdminNote ||
        String(existing?.adminNote || '').trim() ||
        String(savedHistory?.adminNote || '').trim();
      const resolvedCompletedAt =
        excelCompletedAt ||
        String(existing?.completedAt || '').trim() ||
        String(savedHistory?.updatedAt || '').trim() ||
        nowIso;

      const nextEntry: AdmChecklistItem = {
        done: true,
        note: resolvedManualNote,
        completedAt: resolvedCompletedAt,
        returnedByAdmin: false,
        monitoringKey,
        ...(resolvedAdminNote ? { adminNote: resolvedAdminNote } : {}),
      };
      nextChecklist[stableKey] = nextEntry;

      const compactReg: MonitoringCompletedEntry = {
        key: monitoringKey,
        status: 'OKE',
        updatedAt: resolvedCompletedAt,
        ...(resolvedManualNote
          ? { manualNote: resolvedManualNote.slice(0, 300) }
          : {}),
        ...(resolvedAdminNote
          ? { adminNote: resolvedAdminNote.slice(0, 300) }
          : {}),
      };
      registryUpserts[monitoringKey] = compactReg;
      return;
    }

    // Excel baru belum OKE -> cek riwayat penyelesaian di Firebase berdasarkan No. Pinjaman / ID Anggota + Tgl Cair
    if (savedHistory && savedHistory.status === 'OKE') {
      carriedOverCount += 1;
      const savedManual = String(savedHistory.manualNote || '').trim();
      const savedAdmin = String(savedHistory.adminNote || '').trim();
      const existingSameLoan =
        !existing?.monitoringKey || existing.monitoringKey === monitoringKey;
      const existingManual = existingSameLoan
        ? String(existing?.note || '').trim()
        : '';
      const existingAdmin = existingSameLoan
        ? String(existing?.adminNote || '').trim()
        : '';

      const restoredManual = !excelKet && !existingManual && Boolean(savedManual);
      const restoredAdmin = !excelAdminNote && !existingAdmin && Boolean(savedAdmin);
      if (restoredManual || restoredAdmin) {
        restoredNotesCount += 1;
      }

      const finalManualNote = excelKet || existingManual || savedManual;
      const finalAdminNote = excelAdminNote || existingAdmin || savedAdmin;
      const finalCompletedAt =
        String(savedHistory.updatedAt || '').trim() ||
        (existingSameLoan ? String(existing?.completedAt || '').trim() : '') ||
        nowIso;

      nextChecklist[stableKey] = {
        done: true,
        note: finalManualNote,
        completedAt: finalCompletedAt,
        returnedByAdmin: false,
        monitoringKey,
        ...(finalAdminNote ? { adminNote: finalAdminNote } : {}),
      };
      return;
    }

    // Jika bukan OKE di Excel & tidak ada di riwayat selesai, hindari terbawa status dari pinjaman lama (No. Pinjaman berbeda)
    if (
      existing?.done &&
      existing.monitoringKey &&
      existing.monitoringKey !== monitoringKey
    ) {
      nextChecklist[stableKey] = {
        done: false,
        note: excelKet,
        completedAt: '',
        returnedByAdmin: false,
        monitoringKey,
        ...(excelAdminNote ? { adminNote: excelAdminNote } : {}),
      };
    }
  });

  return {
    nextChecklist,
    registryUpserts,
    carriedOverCount,
    restoredNotesCount,
    excelOkeCount,
  };
}

export type MonitoringSyncResetMode = 'follow_excel' | 'reset_saved';

export interface ForceSyncMonitoringExcelResult {
  mode: MonitoringSyncResetMode;
  nextChecklist: AdmChecklistMap;
  nextRegistry: MonitoringCompletedMap;
  affectedRowKeys: string[];
  resetToPendingCount: number;
  okeCount: number;
  clearedHistoryCount: number;
}

function isMonitoringChecklistKey(key: string): boolean {
  return key.startsWith('monitoring__') || key.startsWith('MON_');
}

/**
 * Menyamakan status baris Rincian Monitoring mengikuti isi file Excel mentah terbaru:
 * - mode 'follow_excel': menyelaraskan item aktif sesuai Excel mentah tanpa menghapus catatan riwayat periode/bulan sebelumnya di Firebase.
 * - mode 'reset_saved': menghapus/mereset seluruh catatan status OKE & catatan verifikasi tersimpan sebelumnya di Firebase + menyamakan item aktif sesuai Excel mentah saat ini.
 */
export function buildForceSyncMonitoringToExcel(params: {
  mode?: MonitoringSyncResetMode;
  monitoringRows: GenericSheetRow[];
  existingChecklist: AdmChecklistMap;
  existingRegistry: MonitoringCompletedMap;
  monitoringColumns?: Partial<MonitoringColumnsConfig> | null;
  keteranganColLetter?: string;
  completedAtColLetter?: string;
  adminNoteColLetter?: string;
}): ForceSyncMonitoringExcelResult {
  const mode: MonitoringSyncResetMode = params.mode || 'follow_excel';
  const cfg = sanitizeMonitoringColumns(params.monitoringColumns);
  const ketCol = params.keteranganColLetter || 'R';
  const compAtCol = params.completedAtColLetter || 'V';
  const admNoteCol = params.adminNoteColLetter || cfg.catatanAdmin || 'W';

  const existingChecklist = params.existingChecklist || {};
  const existingRegistry = params.existingRegistry || {};

  // Pada mode reset_saved, bersihkan seluruh entri checklist Monitoring lama agar tidak ada residu,
  // namun PERTAHANKAN 100% entri Kekurangan ADM.
  // Pada mode follow_excel, pertahankan seluruh entri lain termasuk periode sebelumnya.
  const nextChecklist: AdmChecklistMap = {};
  for (const [k, v] of Object.entries(existingChecklist)) {
    if (mode === 'reset_saved' && isMonitoringChecklistKey(k)) {
      continue;
    }
    nextChecklist[k] = v;
  }

  // Pada mode follow_excel: PERTAHANKAN seluruh riwayat monitoring_completed periode/bulan sebelumnya.
  // Pada mode reset_saved: kosongkan riwayat tersimpan agar tidak ada riwayat lama yang otomatis menempel lagi.
  const nextRegistry: MonitoringCompletedMap =
    mode === 'reset_saved' ? {} : { ...existingRegistry };
  const clearedHistoryCount =
    mode === 'reset_saved' ? Object.keys(existingRegistry).length : 0;

  const affectedRowKeys: string[] = [];
  const nowIso = new Date().toISOString();

  let resetToPendingCount = 0;
  let okeCount = 0;

  (params.monitoringRows || []).forEach((r, idx) => {
    const fields = getMonitoringRowFields(r, cfg);
    if (!fields.namaAnggota || isSummaryRow(fields.namaAnggota)) return;

    const stableKey = buildStableAdmChecklistKey(
      'Monitoring',
      fields.namaAnggota,
      fields.center
    );
    const legacyKey = `MON_${idx}_${fields.namaAnggota}_${fields.center}`.replace(
      /[^a-zA-Z0-9_]/g,
      '_'
    );
    const monitoringKey = buildMonitoringCarryoverKey(r, cfg);

    const prevEntry = getAdmChecklistEntry(
      existingChecklist,
      stableKey,
      legacyKey
    );
    const excelIsOke = isMonitoringStatusOke(fields.statusMonitoring);
    const excelKet = getMonitoringKeteranganExcel(r, ketCol);
    const excelAdminNote = getMonitoringAdminNoteExcel(r, admNoteCol);
    const excelCompletedAtRaw = getMonitoringCompletedAtExcel(r, compAtCol);
    const excelCompletedAt =
      excelCompletedAtRaw !== undefined &&
      excelCompletedAtRaw !== null &&
      String(excelCompletedAtRaw).trim() !== ''
        ? String(excelCompletedAtRaw).trim()
        : '';

    affectedRowKeys.push(stableKey);

    if (excelIsOke) {
      okeCount += 1;
      const completedAt = excelCompletedAt || nowIso;
      nextChecklist[stableKey] = {
        done: true,
        note: excelKet,
        completedAt,
        returnedByAdmin: false,
        monitoringKey,
        ...(excelAdminNote ? { adminNote: excelAdminNote } : {}),
      };
      if (mode === 'follow_excel' && nextChecklist[legacyKey]) {
        nextChecklist[legacyKey] = {
          ...nextChecklist[legacyKey],
          done: true,
          returnedByAdmin: false,
        };
      }
    } else {
      if (prevEntry?.done || Boolean(existingRegistry[monitoringKey])) {
        resetToPendingCount += 1;
      }
      nextChecklist[stableKey] = {
        done: false,
        note: excelKet,
        completedAt: '',
        returnedByAdmin: false,
        monitoringKey,
        ...(excelAdminNote ? { adminNote: excelAdminNote } : {}),
      };
      if (mode === 'follow_excel' && nextChecklist[legacyKey]) {
        nextChecklist[legacyKey] = {
          ...nextChecklist[legacyKey],
          done: false,
          completedAt: '',
          returnedByAdmin: false,
        };
      }
    }
  });

  return {
    mode,
    nextChecklist,
    nextRegistry,
    affectedRowKeys,
    resetToPendingCount,
    okeCount,
    clearedHistoryCount,
  };
}


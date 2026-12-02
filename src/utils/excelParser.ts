import * as XLSX from 'xlsx';
import { REKAP_COL_MAP } from '../constants/loanMargins';
import type {
  ExcelSheetsMap,
  GenericSheetRow,
  ProgresPeriod,
  RekapRow,
  UserProfile,
} from '../types/branch';

export function isSummaryRow(nameVal: unknown): boolean {
  const s = String(nameVal || '').trim().toUpperCase();
  return (
    s === '' ||
    s === 'TOTAL' ||
    s === 'SUBTOTAL' ||
    s === 'GRAND TOTAL' ||
    s === 'JUMLAH' ||
    s === 'KOMULATIF' ||
    s === 'KUMULATIF'
  );
}

function isTahunanHeaderOrSummary(val: unknown): boolean {
  const s = String(val || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (isSummaryRow(s)) return true;
  if (
    s === 'NAMA' ||
    s === 'NAMA STAF' ||
    s === 'NAMA OFFICER' ||
    s === 'OFFICER' ||
    s === 'OFFICER NAME' ||
    s === 'STAF' ||
    s === 'NO' ||
    s === 'NO.' ||
    s === 'CABANG' ||
    s === 'TOTAL CABANG'
  ) {
    return true;
  }
  return (
    s.startsWith('TOTAL ') ||
    s.startsWith('SUBTOTAL ') ||
    s.startsWith('GRAND TOTAL') ||
    s.startsWith('JUMLAH ')
  );
}

export function normalizeRekapSheetRows(
  rows: unknown[],
  sheetName: string
): RekapRow[] {
  if (!Array.isArray(rows) || rows.length === 0) return [];
  const isTahunanSheet = sheetName.trim().toUpperCase() === 'TAHUNAN';

  if (rows[0] && !Array.isArray(rows[0]) && typeof rows[0] === 'object') {
    if (isTahunanSheet) {
      return (rows as RekapRow[]).filter((r) => {
        const cols = Array.isArray(r._cols) ? r._cols : [];
        const rawA = String(r['NAMA STAF'] ?? cols[0] ?? '').trim();
        const rawAA = String(cols[26] ?? '').trim();
        const validA = Boolean(rawA && !isTahunanHeaderOrSummary(rawA));
        const validAA = Boolean(rawAA && !isTahunanHeaderOrSummary(rawAA));
        return validA || validAA;
      });
    }
    return (rows as RekapRow[]).filter(
      (r) => !isSummaryRow(r['NAMA STAF'] ?? (Array.isArray(r._cols) ? r._cols[0] : ''))
    );
  }

  const rawHeaders = Array.isArray(rows[0]) ? (rows[0] as unknown[]) : [];
  const maxCols = rows.reduce<number>(
    (m, r) => Math.max(m, Array.isArray(r) ? r.length : 0),
    rawHeaders.length
  );
  const colHeaders: string[] = [];
  for (let c = 0; c < maxCols; c++) {
    const hVal =
      rawHeaders[c] !== undefined && rawHeaders[c] !== null
        ? String(rawHeaders[c]).trim()
        : '';
    colHeaders.push(hVal || `KOLOM_${c + 1}`);
  }

  const out: RekapRow[] = [];
  for (let r = 1; r < rows.length; r++) {
    const rowArr = rows[r];
    if (!Array.isArray(rowArr)) continue;

    const cols: (string | number)[] = [];
    for (let c = 0; c < maxCols; c++) {
      const val = rowArr[c];
      cols[c] = val !== undefined && val !== null ? (val as string | number) : '';
    }

    const namaA = String(cols[REKAP_COL_MAP.namaStaf] || '').trim();
    const namaAA = isTahunanSheet ? String(cols[26] || '').trim() : '';

    if (isTahunanSheet) {
      const validA = Boolean(namaA && !isTahunanHeaderOrSummary(namaA));
      const validAA = Boolean(namaAA && !isTahunanHeaderOrSummary(namaAA));
      if (!validA && !validAA) continue;
      if (!validA && validAA) {
        const rawAP = String(cols[41] ?? '').trim();
        if (rawAP && /[A-Za-z]{2,}/.test(rawAP) && !/^Rp/i.test(rawAP)) {
          continue;
        }
      }
    } else {
      if (isSummaryRow(namaA)) continue;
    }

    const namaStaf =
      namaA && !isTahunanHeaderOrSummary(namaA) ? namaA : namaAA;

    out.push({
      _sheet: sheetName,
      _rowIndex: r + 1,
      _cols: cols,
      _colHeaders: colHeaders,
      'NAMA STAF': namaStaf,
      TEAM: String(cols[REKAP_COL_MAP.team] || '').trim(),
      'PAR BARU': cols[REKAP_COL_MAP.parBaru],
      'OS BERKURANG': cols[REKAP_COL_MAP.osBerkurang],
      'PAR SELESAI': cols[REKAP_COL_MAP.parSelesai],
      'OS PERUBAHAN': cols[REKAP_COL_MAP.osPerubahan],
      'NON UMUM': cols[REKAP_COL_MAP.nonUmum],
      TPK: cols[REKAP_COL_MAP.tpk],
      'OS POKOK TPK': cols[REKAP_COL_MAP.osPokokTpk],
      AGT: cols[REKAP_COL_MAP.agt],
      'JUMLAH MONITORING': cols[REKAP_COL_MAP.jumlahMonitoring],
      'TOTAL POIN STAF': cols[REKAP_COL_MAP.totalPoinStaf],
      '% OTSTANDING PAR ': cols[REKAP_COL_MAP.pctOsPar],
      'TARGET PAR': cols[REKAP_COL_MAP.targetPar],
      'OTSTANDING PAR': cols[REKAP_COL_MAP.outstandingPar],
    });
  }
  return out;
}

export function normalizeGenericSheetRows(rows: unknown[]): GenericSheetRow[] {
  if (!Array.isArray(rows) || rows.length === 0) return [];
  if (rows[0] && !Array.isArray(rows[0]) && typeof rows[0] === 'object') {
    return rows as GenericSheetRow[];
  }

  const firstRow = Array.isArray(rows[0]) ? (rows[0] as unknown[]) : [];
  const headers = firstRow.map((h, idx) => {
    const clean =
      h !== undefined && h !== null
        ? String(h).replace(/\s+/g, ' ').trim()
        : '';
    return clean || `COL_${idx}`;
  });

  const out: GenericSheetRow[] = [];
  for (let r = 1; r < rows.length; r++) {
    const rowArr = rows[r];
    if (!Array.isArray(rowArr)) continue;
    const hasAnyValue = rowArr.some(
      (v) => v !== undefined && v !== null && String(v).trim() !== ''
    );
    if (!hasAnyValue) continue;

    const obj: GenericSheetRow = {
      _rowIndex: r + 1,
      _cols: rowArr as (string | number)[],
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
  if (
    Array.isArray(row._cols) &&
    row._cols[colIndex] !== undefined &&
    row._cols[colIndex] !== ''
  ) {
    return row._cols[colIndex];
  }
  const keyByIndex: Record<number, string> = {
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
  const k = keyByIndex[colIndex];
  return k ? row[k] : '';
}

export function isMsaOrFsaPosition(posOrRole?: string | null): boolean {
  const s = String(posOrRole || '')
    .toUpperCase()
    .trim();
  if (!s) return false;
  return /\b(MSA|FSA)\b/.test(s) || s.includes('MSA/FSA');
}

export function isMsaOrFsaProfile(profile: Partial<UserProfile>): boolean {
  return (
    isMsaOrFsaPosition(profile.position) || isMsaOrFsaPosition(profile.role)
  );
}

export function isManagerOrAdminProfile(
  profile: UserProfile,
  cloudAccessStatus?: string
): boolean {
  if (cloudAccessStatus === 'ADMIN') return true;
  if (isMsaOrFsaProfile(profile)) return true;
  const role = String(profile.role || '').toUpperCase();
  const pos = String(profile.position || '').toUpperCase();
  return (
    role.includes('MANAGER') ||
    role.includes('MANAJER') ||
    role.includes('ADMIN') ||
    pos.includes('MANAGER') ||
    pos.includes('MANAJER') ||
    pos.includes('ADMIN')
  );
}

export function getStaffAccessFilter(profile: UserProfile): string | null {
  if (isMsaOrFsaProfile(profile)) {
    return null;
  }

  const role = String(profile.role || '').toUpperCase();
  const pos = String(profile.position || '').toUpperCase();
  const accessMode = String(profile.accessMode || 'FULL').toUpperCase();

  const isManagerOrAdminRole =
    role.includes('MANAGER') ||
    role.includes('MANAJER') ||
    role.includes('ADMIN') ||
    pos.includes('MANAGER') ||
    pos.includes('MANAJER') ||
    pos.includes('ADMIN');

  if (isManagerOrAdminRole && accessMode !== 'SELECTED') {
    return null;
  }

  const isStaffRole = role.includes('STAF') || pos.includes('STAF');

  if (accessMode === 'FULL' || (!isStaffRole && accessMode !== 'SELECTED')) {
    return null;
  }

  const targetStaff = String(profile.assignedStaff || '').trim();
  const userName = String(profile.name || '').trim();
  const resolved =
    targetStaff && targetStaff.toUpperCase() !== 'ALL'
      ? targetStaff
      : userName;
  const normalized = resolved.replace(/\s+/g, ' ').trim().toUpperCase();
  return normalized || null;
}

export function matchesStaffFilter(
  rowStaffName: unknown,
  filterName: string | null
): boolean {
  if (!filterName) return true;
  const normRow = String(rowStaffName || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (!normRow || normRow === '-' || isSummaryRow(normRow)) {
    return false;
  }
  return (
    normRow === filterName ||
    normRow.includes(filterName) ||
    filterName.includes(normRow)
  );
}

export function getAccessibleRekapRows(
  sheets: ExcelSheetsMap,
  sheetName: ProgresPeriod,
  profile: UserProfile
): RekapRow[] {
  const rawRows = sheets[sheetName] || [];
  const normalized = normalizeRekapSheetRows(rawRows, sheetName);
  const filterName = getStaffAccessFilter(profile);

  const validStaffRows = normalized.filter((r) => {
    const nama =
      Array.isArray(r._cols) && r._cols.length > 0
        ? String(r._cols[REKAP_COL_MAP.namaStaf] ?? '').trim()
        : String(getRekapCell(r, REKAP_COL_MAP.namaStaf) || '').trim();
    return !isSummaryRow(nama);
  });

  if (!filterName) {
    return validStaffRows;
  }

  return validStaffRows.filter((r) =>
    matchesStaffFilter(getRekapCell(r, REKAP_COL_MAP.namaStaf), filterName)
  );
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
  };

  let hasExactDetailPar = false;

  workbook.SheetNames.forEach((sheetName) => {
    const upperName = sheetName.trim().toUpperCase();
    const worksheet = workbook.Sheets[sheetName];
    const rawMatrix = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      defval: '',
      raw: true,
    }) as unknown[][];

    if (upperName === 'BULANAN' || upperName === 'TAHUNAN') {
      parsedSheets[upperName] = normalizeRekapSheetRows(rawMatrix, upperName);
    } else {
      const jsonRows = normalizeGenericSheetRows(rawMatrix);
      if (upperName === 'DETAIL PAR') {
        parsedSheets['DETAIL PAR'] = jsonRows;
        hasExactDetailPar = true;
      } else if (upperName in parsedSheets) {
        (parsedSheets as unknown as Record<string, unknown>)[upperName] = jsonRows;
      } else if (upperName.includes('PAR')) {
        if (!hasExactDetailPar && parsedSheets['DETAIL PAR'].length === 0) {
          parsedSheets['DETAIL PAR'] = jsonRows;
        }
      } else if (upperName.includes('MONITOR')) {
        parsedSheets['DETAIL MONITORING'] = jsonRows;
      } else if (upperName.includes('PENCAIRAN')) {
        parsedSheets['DETAIL PENCAIRAN DAN TPK'] = jsonRows;
      } else if (upperName.includes('ADM')) {
        parsedSheets['ADM'] = jsonRows;
      } else if (upperName.includes('BULAN')) {
        parsedSheets['BULANAN'] = normalizeRekapSheetRows(rawMatrix, 'BULANAN');
      } else if (upperName.includes('TAHUN')) {
        parsedSheets['TAHUNAN'] = normalizeRekapSheetRows(rawMatrix, 'TAHUNAN');
      } else {
        parsedSheets['LAIN-LAIN'] = jsonRows;
      }
    }
  });

  return {
    sheets: parsedSheets,
    sheetCount: workbook.SheetNames.length,
  };
}

import type {
  ExcelSheetsMap,
  GenericSheetRow,
  TableCustomizationEntry,
} from '../types/branch';
import {
  excelColLetterToIndex,
  getSheetRowsCaseInsensitive,
  indexToExcelColLetter,
  isSummaryRow,
  sanitizeExcelColLetter,
  type GlobalStaffSessionFilter,
} from './excelParser';
import { isStrictDateLikeValue, parseNumericValue } from './formatters';

export interface SheetOptionItem {
  name: string;
  rowCount: number;
}

export interface RangeTableColumnMeta {
  /** Base Excel column letter inside the startCol..endCol range (e.g., 'A', 'B') */
  baseLetter: string;
  /** Effective source column letter after applying customMapping (defaults to baseLetter) */
  sourceLetter: string;
  /** 0-based index of sourceLetter */
  sourceIndex: number;
  /** Cleaned original Excel header text from the source column */
  originalHeader: string;
  /** Effective display header (customHeaders[baseLetter] || originalHeader) */
  displayHeader: string;
  isDate: boolean;
  isPercent: boolean;
  useRatioPercent: boolean;
  isNumeric: boolean;
  isCurrency: boolean;
  isStaffCol: boolean;
}

export interface ExtractedRangeTableRow {
  rowNum: number;
  cells: Record<string, unknown>;
  isSummary: boolean;
}

export interface ExtractedRangeTableResult {
  sheetName: string;
  startCol: string;
  endCol: string;
  headerRow: number;
  dataStartRow: number;
  totalRangeCols: number;
  hiddenEmptyCount: number;
  activeColumns: RangeTableColumnMeta[];
  rows: ExtractedRangeTableRow[];
  rawSheetRowCount: number;
}

const ORDERED_STANDARD_SHEETS: ReadonlyArray<keyof ExcelSheetsMap> = [
  'BULANAN',
  'TAHUNAN',
  'DETAIL PAR',
  'DETAIL MONITORING',
  'DETAIL PENCAIRAN DAN TPK',
  'ADM',
  'LAIN-LAIN',
  'SPL',
  'CTAP',
  'MASTER',
];

export function getAvailableSheetOptions(
  sheets: ExcelSheetsMap | Record<string, GenericSheetRow[]>
): SheetOptionItem[] {
  const seen = new Set<string>();
  const options: SheetOptionItem[] = [];
  const record = (sheets || {}) as Record<string, unknown>;

  for (const name of ORDERED_STANDARD_SHEETS) {
    seen.add(name.toUpperCase());
    const arr = Array.isArray(record[name]) ? (record[name] as unknown[]) : [];
    options.push({ name, rowCount: arr.length });
  }

  for (const [key, val] of Object.entries(record)) {
    const norm = key.trim().toUpperCase();
    if (!norm || seen.has(norm)) continue;
    seen.add(norm);
    const arr = Array.isArray(val) ? val : [];
    options.push({ name: key, rowCount: arr.length });
  }

  return options;
}

export function cleanExcelHeaderText(val: unknown): string {
  const s = String(val ?? '')
    .replace(/\u00A0/g, ' ')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s) return '';
  if (/^(KOLOM|COL|__EMPTY)[_\s]*\d*$/i.test(s)) return '';
  return s;
}

export function getRowCellByIndex(
  row: GenericSheetRow,
  colIndex: number,
  headerName?: string
): unknown {
  if (colIndex < 0) return '';
  if (Array.isArray(row._cols) && colIndex < row._cols.length) {
    const v = row._cols[colIndex];
    if (v !== undefined && v !== null) return v;
  }
  const colKeyVal = row[`COL_${colIndex}`];
  if (colKeyVal !== undefined && colKeyVal !== null) return colKeyVal;
  if (headerName && headerName in row) {
    const byName = row[headerName];
    if (byName !== undefined && byName !== null) return byName;
  }
  return '';
}

export function extractExcelHeaderCells(
  rawRows: GenericSheetRow[],
  headerRow = 1
): string[] {
  if (!Array.isArray(rawRows) || rawRows.length === 0) return [];

  if (headerRow <= 1) {
    for (const r of rawRows) {
      if (Array.isArray(r._colHeaders) && r._colHeaders.length > 0) {
        return r._colHeaders.map(cleanExcelHeaderText);
      }
    }
    const first = rawRows[0];
    if (first && typeof first === 'object') {
      const keys = Object.keys(first).filter((k) => !k.startsWith('_'));
      return keys.map(cleanExcelHeaderText);
    }
    return [];
  }

  const matched = rawRows.find((r, idx) => {
    const rNum =
      typeof r._rowIndex === 'number' && Number.isFinite(r._rowIndex)
        ? r._rowIndex
        : idx + 2;
    return rNum === headerRow;
  });

  if (matched && Array.isArray(matched._cols)) {
    return matched._cols.map(cleanExcelHeaderText);
  }
  return [];
}

function isPlainNumericCell(val: unknown): boolean {
  if (typeof val === 'number') return Number.isFinite(val);
  const s = String(val ?? '').trim();
  if (!s || s === '-' || s === '—') return false;
  const cleaned = s.replace(/%/g, '').replace(/^Rp\.?\s*/i, '').trim();
  if (!cleaned) return false;
  if (/^0\d{2,}$/.test(cleaned)) return false;
  return /^[-+]?[\d.,]+$/.test(cleaned);
}

export function extractExcelRangeTable(
  sheets: ExcelSheetsMap,
  config: TableCustomizationEntry,
  options?: {
    sessionFilter?: GlobalStaffSessionFilter;
  }
): ExtractedRangeTableResult {
  const sheetName = config.sheet || 'BULANAN';
  const rawRows = getSheetRowsCaseInsensitive(sheets, sheetName);

  const startCol = sanitizeExcelColLetter(config.startCol, 'A');
  const endCol = sanitizeExcelColLetter(config.endCol, 'J');
  let startIdx = excelColLetterToIndex(startCol);
  let endIdx = excelColLetterToIndex(endCol);
  if (endIdx < startIdx) {
    const tmp = startIdx;
    startIdx = endIdx;
    endIdx = tmp;
  }
  startIdx = Math.max(0, startIdx);
  endIdx = Math.min(119, endIdx);

  const headerRow = Math.max(1, Math.min(1000, Math.floor(config.headerRow || 1)));
  const dataStartRow = Math.max(
    1,
    Math.min(5000, Math.floor(config.dataStartRow || 2))
  );

  const headerCells = extractExcelHeaderCells(rawRows, headerRow);
  const totalRangeCols = endIdx - startIdx + 1;

  interface PreliminaryCol {
    baseLetter: string;
    sourceLetter: string;
    sourceIndex: number;
    originalHeader: string;
    displayHeader: string;
  }

  const prelimCols: PreliminaryCol[] = [];
  let hiddenEmptyCount = 0;

  for (let idx = startIdx; idx <= endIdx; idx += 1) {
    const baseLetter = indexToExcelColLetter(idx);
    const mappedLetter = config.customMapping?.[baseLetter]
      ? sanitizeExcelColLetter(config.customMapping[baseLetter], baseLetter)
      : baseLetter;
    const sourceIndex = excelColLetterToIndex(mappedLetter);
    const originalHeader = cleanExcelHeaderText(headerCells[sourceIndex]);

    // Auto-Hide Rule: hide any column whose Excel header cell is empty
    if (!originalHeader) {
      hiddenEmptyCount += 1;
      continue;
    }

    const customLabel = String(config.customHeaders?.[baseLetter] ?? '').trim();
    prelimCols.push({
      baseLetter,
      sourceLetter: mappedLetter,
      sourceIndex,
      originalHeader,
      displayHeader: customLabel || originalHeader,
    });
  }

  const candidateDataRows: Array<{ rowNum: number; row: GenericSheetRow }> = [];
  rawRows.forEach((row, idx) => {
    const rowNum =
      typeof row._rowIndex === 'number' && Number.isFinite(row._rowIndex)
        ? row._rowIndex
        : idx + 2;
    if (rowNum < dataStartRow || rowNum === headerRow) return;
    if (prelimCols.length === 0) return;

    const hasAnyValue = prelimCols.some((c) => {
      const val = getRowCellByIndex(row, c.sourceIndex, c.originalHeader);
      return val !== undefined && val !== null && String(val).trim() !== '';
    });
    if (!hasAnyValue) return;
    candidateDataRows.push({ rowNum, row });
  });

  // Detect column types based on header hints & actual non-empty cell values
  const activeColumns: RangeTableColumnMeta[] = prelimCols.map((col) => {
    const upperHeader = col.originalHeader.toUpperCase();
    const sampleVals: unknown[] = [];
    for (const entry of candidateDataRows) {
      const v = getRowCellByIndex(entry.row, col.sourceIndex, col.originalHeader);
      if (v !== undefined && v !== null && String(v).trim() !== '') {
        sampleVals.push(v);
      }
    }

    const isStaffCol =
      /NAMA\s*(STAF|OFFICER|KARYAWAN|PEGAWAI|DUSUN|AO|FO)/i.test(upperHeader) ||
      /^(STAF|OFFICER|OFFICER NAME|PEGAWAI|DUSUN NAME|NAMA STAF)$/i.test(
        upperHeader
      );

    const isCodeOrIdHeader =
      /\b(CENTER|CTR|CENTERID|NIK|ID|KODE|NO\.?|NOMOR|HP|TELP|REKENING|LOAN\s*ID|CLIENT\s*ID)\b/.test(
        upperHeader
      );

    const dateCount = sampleVals.filter((v) =>
      isStrictDateLikeValue(v, col.originalHeader)
    ).length;
    const isDate =
      !isStaffCol &&
      !isCodeOrIdHeader &&
      sampleVals.length > 0 &&
      dateCount / sampleVals.length >= 0.5;

    const pctSignCount = sampleVals.filter((v) =>
      String(v).includes('%')
    ).length;
    const headerHasPct =
      upperHeader.includes('%') ||
      /\b(PERSEN|PERSENTASE|RASIO|PAR\s*%)\b/.test(upperHeader);
    const isPercent =
      !isDate &&
      (headerHasPct ||
        (sampleVals.length > 0 && pctSignCount / sampleVals.length >= 0.5));

    const plainNums = sampleVals
      .filter((v) => !String(v).includes('%') && isPlainNumericCell(v))
      .map((v) => parseNumericValue(v))
      .filter((n) => Number.isFinite(n));
    const maxAbsPlain =
      plainNums.length > 0
        ? Math.max(...plainNums.map((n) => Math.abs(n)))
        : 0;
    const hasFractional = plainNums.some(
      (n) => Math.abs(n) > 0 && Math.abs(n) < 1
    );
    const useRatioPercent =
      isPercent &&
      plainNums.length > 0 &&
      maxAbsPlain <= 1.5 &&
      (hasFractional || maxAbsPlain <= 1);

    const numericCount = sampleVals.filter(isPlainNumericCell).length;
    const isNumeric =
      !isDate &&
      !isPercent &&
      !isStaffCol &&
      !isCodeOrIdHeader &&
      sampleVals.length > 0 &&
      numericCount / sampleVals.length >= 0.6;

    const isCurrency =
      isNumeric &&
      (/\b(OS|OUTSTANDING|LOAN|BALANCE|POKOK|PLAFON|NOMINAL|DISBURSE|PENCAIRAN|SIMPANAN|TABUNGAN|MARGIN|ANGSURAN|RUPIAH|RP|SALDO)\b/.test(
        upperHeader
      ) ||
        maxAbsPlain >= 100000);

    return {
      ...col,
      isDate,
      isPercent,
      useRatioPercent,
      isNumeric,
      isCurrency,
      isStaffCol,
    };
  });

  // Identify staff column (or fallback to column 0 if it looks like staff/name)
  const detectedStaffCol =
    activeColumns.find((c) => c.isStaffCol) ||
    activeColumns.find((c) =>
      /\b(NAMA|STAF|OFFICER|DUSUN)\b/i.test(c.originalHeader)
    ) ||
    null;

  const firstTextCol =
    activeColumns.find((c) => !c.isNumeric && !c.isPercent && !c.isDate) ||
    activeColumns[0] ||
    null;

  const rows: ExtractedRangeTableRow[] = [];
  for (const entry of candidateDataRows) {
    const cells: Record<string, unknown> = {};
    for (const col of activeColumns) {
      cells[col.baseLetter] = getRowCellByIndex(
        entry.row,
        col.sourceIndex,
        col.originalHeader
      );
    }

    const firstVal = firstTextCol
      ? String(cells[firstTextCol.baseLetter] ?? '').trim()
      : '';
    const summaryFlag = firstVal !== '' && isSummaryRow(firstVal);

    if (options?.sessionFilter?.isStaffRestricted) {
      if (summaryFlag) continue;
      if (detectedStaffCol) {
        const staffVal = cells[detectedStaffCol.baseLetter];
        if (!options.sessionFilter.matches(staffVal)) continue;
      }
    }

    rows.push({
      rowNum: entry.rowNum,
      cells,
      isSummary: summaryFlag,
    });
  }

  return {
    sheetName,
    startCol: indexToExcelColLetter(startIdx),
    endCol: indexToExcelColLetter(endIdx),
    headerRow,
    dataStartRow,
    totalRangeCols,
    hiddenEmptyCount,
    activeColumns,
    rows,
    rawSheetRowCount: rawRows.length,
  };
}

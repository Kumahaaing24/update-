import { useEffect, useMemo, useState } from 'react';
import { BarChart3, RotateCcw, Search, SlidersHorizontal } from 'lucide-react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Legend,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import type {
  GenericSheetRow,
  LainLainRangeConfig,
  TableCustomizationEntry,
} from '../types/branch';
import {
  DEFAULT_LAIN_LAIN_RANGE,
  excelColLetterToIndex,
  getSheetRowsCaseInsensitive,
  indexToExcelColLetter,
  isSummaryRow,
  matchesStaffFilter,
  sanitizeExcelColLetter,
  sanitizeLainLainRange,
} from '../utils/excelParser';
import {
  formatNumberID,
  isStrictDateLikeValue,
  parseNumericValue,
} from '../utils/formatters';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { TableFullscreenWrapper } from './TableFullscreenWrapper';
import { TwoLineDateCell } from './TwoLineDateCell';

interface LainLainDynamicSectionProps {
  rows: GenericSheetRow[];
  staffFilterName?: string | null;
  staffFilterCandidates?: string[] | null;
  rangeConfig?: LainLainRangeConfig;
  canEditRange?: boolean;
  onApplyRange?: (nextRange: LainLainRangeConfig) => void | Promise<void>;
  onResetRange?: () => void | Promise<void>;
}

const LAIN_PERCENT_DOMAIN: [number, number] = [0, 100];
const LAIN_AUTO_DOMAIN: [number, 'auto'] = [0, 'auto'];
const LAIN_X_TICK = {
  fontSize: 11,
  fill: '#334155',
  fontWeight: 600,
  fontFamily: 'Plus Jakarta Sans',
};
const LAIN_Y_TICK = {
  fontSize: 11,
  fill: '#64748b',
  fontFamily: 'Plus Jakarta Sans',
};
const LAIN_AXIS_LINE = { stroke: '#cbd5e1' };

function formatLainPercentTick(v: number | string): string {
  return `${formatNumberID(Math.round(Number(v)))}%`;
}

function formatLainIntegerTick(v: number | string): string {
  return formatNumberID(Number(v));
}

type CellPrimitive = string | number;

type ColumnThemeGroup =
  | 'staff_left'
  | 'mdgo'
  | 'login'
  | 'pemantauan'
  | 'daftar_center'
  | 'default';

interface RawMatrixRow {
  rowIndex: number;
  cells: CellPrimitive[];
}

interface ParsedColumnMeta {
  index: number;
  origColIndex: number;
  label: string;
  upperLabel: string;
  group: ColumnThemeGroup;
  isPercent: boolean;
  useRatioScale: boolean;
  isDateCol: boolean;
  isNumeric: boolean;
  isLongText: boolean;
  isCenterListCol: boolean;
  isIndexCol: boolean;
  isStaffCol: boolean;
}

interface ParsedRowEntry {
  rawRowIndex: number;
  cells: CellPrimitive[];
  isSummary: boolean;
}

interface ParsedLainLainTable {
  columns: ParsedColumnMeta[];
  rows: ParsedRowEntry[];
  staffColIndex: number;
  labelColIndex: number;
  metricColumns: ParsedColumnMeta[];
}

type ChartModeId = 'PCT' | 'MDGO' | 'LOGIN' | 'PANTAU' | 'AUTO';

interface ChartSeriesDef {
  colIndex: number;
  label: string;
  color: string;
  isPercent: boolean;
}

interface ChartModeOption {
  id: ChartModeId;
  label: string;
  series: ChartSeriesDef[];
  isPercentScale: boolean;
}

const FALLBACK_CHART_COLORS = [
  '#0f5c63',
  '#16a34a',
  '#ea580c',
  '#7c3aed',
  '#0891b2',
  '#e11d48',
];

function isTechnicalKey(key: string): boolean {
  const k = key.trim();
  return (
    k === '_rowIndex' ||
    k === '_cols' ||
    k === '_colHeaders' ||
    k === '_sheet' ||
    k.startsWith('_')
  );
}

function isPlaceholderColKey(key: string): boolean {
  return /^COL_\d+$/i.test(key.trim());
}

function cleanCellText(val: unknown): string {
  if (val === undefined || val === null) return '';
  return String(val).replace(/\s+/g, ' ').trim();
}

function isHeaderTextLike(val: unknown): boolean {
  const s = cleanCellText(val);
  if (!s) return false;
  if (s === '%' || s.toUpperCase() === 'NO' || s.toUpperCase() === 'NO.') {
    return true;
  }
  return /[A-Za-z]{2,}/.test(s) && !/^Rp\s*[\d.,]+$/i.test(s);
}

function parseGenericNumericCell(val: unknown): {
  valid: boolean;
  num: number;
  hasPercentSign: boolean;
} {
  if (typeof val === 'number') {
    return {
      valid: Number.isFinite(val),
      num: Number.isFinite(val) ? val : 0,
      hasPercentSign: false,
    };
  }
  const s = cleanCellText(val);
  if (!s || s === '-' || s === '—') {
    return { valid: false, num: 0, hasPercentSign: false };
  }
  const hasPercentSign = s.includes('%');
  const stripped = s.replace(/%/g, '').replace(/^Rp\.?\s*/i, '').trim();
  if (!stripped || !/^[-+]?[\d.,]+$/.test(stripped)) {
    return { valid: false, num: 0, hasPercentSign };
  }
  const num = parseNumericValue(stripped);
  return {
    valid: Number.isFinite(num),
    num: Number.isFinite(num) ? num : 0,
    hasPercentSign,
  };
}

function isSummaryLabelText(val: unknown): boolean {
  const s = cleanCellText(val).toUpperCase();
  if (!s) return false;
  if (isSummaryRow(s)) return true;
  return (
    s === 'TOTAL' ||
    s === 'JUMLAH' ||
    s === 'SUBTOTAL' ||
    s === 'SUB TOTAL' ||
    s === 'GRAND TOTAL' ||
    s.startsWith('TOTAL ') ||
    s.startsWith('JUMLAH ') ||
    s.startsWith('SUBTOTAL ') ||
    s.startsWith('SUB TOTAL ') ||
    s.startsWith('GRAND TOTAL')
  );
}

function toShortChartLabel(val: unknown): string {
  const s = cleanCellText(val);
  if (!s) return '-';
  if (s.length <= 13) return s;
  return `${s.slice(0, 11)}…`;
}

function formatWholePercent(pct: number): string {
  const rounded = Math.round(pct);
  return `${formatNumberID(rounded)}%`;
}

function reconstructTopHeaders(
  rows: GenericSheetRow[],
  maxCols: number
): CellPrimitive[] {
  const firstRow = rows[0];
  if (
    Array.isArray(firstRow._colHeaders) &&
    firstRow._colHeaders.length > 0
  ) {
    return Array.from({ length: maxCols }, (_, c) => {
      const h = cleanCellText(firstRow._colHeaders?.[c]);
      return isPlaceholderColKey(h) ? '' : h;
    });
  }

  const rawKeys = Object.keys(firstRow).filter((k) => !isTechnicalKey(k));
  const hasCols = rows.some((r) => Array.isArray(r._cols));
  if (!hasCols) {
    return Array.from({ length: maxCols }, (_, c) => {
      const k = rawKeys[c] || '';
      return isPlaceholderColKey(k) ? '' : cleanCellText(k);
    });
  }

  const result: string[] = Array.from({ length: maxCols }, () => '');
  const matchedColForKey = new Map<string, number>();

  // Mark explicit empty placeholder columns like COL_13
  for (let c = 0; c < maxCols; c++) {
    if (`COL_${c}` in firstRow) {
      result[c] = '';
    }
  }

  // Match each unique object key back to its first matching column index in _cols
  let searchStart = 0;
  for (const key of rawKeys) {
    if (isPlaceholderColKey(key)) {
      const idx = parseInt(key.replace(/[^0-9]/g, ''), 10);
      if (!Number.isNaN(idx) && idx >= 0 && idx < maxCols) {
        matchedColForKey.set(key, idx);
        searchStart = Math.max(searchStart, idx + 1);
      }
      continue;
    }

    let foundCol = -1;
    for (let c = searchStart; c < maxCols; c++) {
      if (result[c]) continue;
      if (`COL_${c}` in firstRow) continue;
      const matchesAll = rows.every((r) => {
        const colVal = Array.isArray(r._cols) ? r._cols[c] : undefined;
        return cleanCellText(r[key]) === cleanCellText(colVal);
      });
      if (matchesAll) {
        foundCol = c;
        break;
      }
    }

    if (foundCol === -1) {
      for (let c = 0; c < maxCols; c++) {
        if (result[c] || `COL_${c}` in firstRow) continue;
        const matchesAll = rows.every((r) => {
          const colVal = Array.isArray(r._cols) ? r._cols[c] : undefined;
          return cleanCellText(r[key]) === cleanCellText(colVal);
        });
        if (matchesAll) {
          foundCol = c;
          break;
        }
      }
    }

    if (foundCol !== -1) {
      result[foundCol] = cleanCellText(key);
      matchedColForKey.set(key, foundCol);
      searchStart = Math.max(searchStart, foundCol + 1);
    }
  }

  // Infer duplicate header names on remaining non-empty columns (e.g., second JUMLAH CENTER / second NAMA STAF)
  for (let c = 0; c < maxCols; c++) {
    if (result[c] || `COL_${c}` in firstRow) continue;
    const colHasData = rows.some((r) => {
      const v = Array.isArray(r._cols) ? r._cols[c] : '';
      return cleanCellText(v) !== '';
    });
    if (!colHasData) continue;

    // 1. Check if column values match an already-identified column (e.g. NAMA STAF or JUMLAH CENTER)
    let matchedHeader = '';
    for (let prevC = 0; prevC < c; prevC++) {
      if (!result[prevC]) continue;
      const sameVals = rows.every((r) => {
        const a = Array.isArray(r._cols) ? cleanCellText(r._cols[c]) : '';
        const b = Array.isArray(r._cols) ? cleanCellText(r._cols[prevC]) : '';
        return a === b;
      });
      if (sameVals) {
        matchedHeader = result[prevC];
        break;
      }
    }

    // 2. Check set overlap with an earlier staff-like text column
    if (!matchedHeader) {
      const colTexts = rows
        .map((r) => (Array.isArray(r._cols) ? cleanCellText(r._cols[c]).toUpperCase() : ''))
        .filter((t) => Boolean(t) && !isSummaryLabelText(t));
      if (colTexts.length > 0) {
        for (let prevC = 0; prevC < c; prevC++) {
          if (!/NAMA/i.test(result[prevC])) continue;
          const prevSet = new Set(
            rows
              .map((r) =>
                Array.isArray(r._cols) ? cleanCellText(r._cols[prevC]).toUpperCase() : ''
              )
              .filter(Boolean)
          );
          const overlapCount = colTexts.filter((t) => prevSet.has(t)).length;
          if (overlapCount / colTexts.length >= 0.5) {
            matchedHeader = result[prevC];
            break;
          }
        }
      }
    }

    // 3. Fallback contextual inference based on neighboring columns
    if (!matchedHeader) {
      const nextHeader = result[c + 1]?.toUpperCase() || '';
      if (nextHeader.includes('PANTAU') || nextHeader.includes('BELUM ADA')) {
        matchedHeader = nextHeader.includes('PANTAU')
          ? 'JUMLAH CENTER'
          : 'NAMA STAF';
      }
    }

    result[c] = matchedHeader;
  }

  return result;
}

function buildMatrixFromGenericRows(rows: GenericSheetRow[]): {
  topHeaders: CellPrimitive[];
  matrixRows: RawMatrixRow[];
} {
  if (!Array.isArray(rows) || rows.length === 0) {
    return { topHeaders: [], matrixRows: [] };
  }

  const rawKeys = Object.keys(rows[0]).filter((k) => !isTechnicalKey(k));
  let maxCols = rawKeys.length;
  for (const r of rows) {
    if (Array.isArray(r._cols) && r._cols.length > maxCols) {
      maxCols = r._cols.length;
    }
    if (Array.isArray(r._colHeaders) && r._colHeaders.length > maxCols) {
      maxCols = r._colHeaders.length;
    }
  }

  const topHeaders = reconstructTopHeaders(rows, maxCols);

  const indexed = rows.map((r, idx) => ({
    order: idx,
    rowIndex:
      typeof r._rowIndex === 'number' && Number.isFinite(r._rowIndex)
        ? r._rowIndex
        : idx + 2,
    raw: r,
  }));

  indexed.sort((a, b) =>
    a.rowIndex !== b.rowIndex ? a.rowIndex - b.rowIndex : a.order - b.order
  );

  const matrixRows: RawMatrixRow[] = indexed.map(({ rowIndex, raw }) => {
    const hasColsArr = Array.isArray(raw._cols);
    const cells: CellPrimitive[] = Array.from({ length: maxCols }, (_, c) => {
      let val: unknown;
      if (hasColsArr && raw._cols && c < raw._cols.length) {
        val = raw._cols[c];
      } else {
        const key = rawKeys[c];
        val = key ? raw[key] : '';
      }
      if (val === undefined || val === null) return '';
      if (typeof val === 'number') return Number.isFinite(val) ? val : '';
      return String(val).trim();
    });
    return { rowIndex, cells };
  });

  return { topHeaders, matrixRows };
}

function resolveHeaderAndDataRows(
  topHeaders: CellPrimitive[],
  matrixRows: RawMatrixRow[]
): { headerRow: CellPrimitive[]; dataRows: RawMatrixRow[] } {
  if (matrixRows.length === 0) {
    return { headerRow: [], dataRows: [] };
  }

  const nonEmptyTop = topHeaders.filter((h) => cleanCellText(h) !== '');
  const firstRowIdx = matrixRows[0].rowIndex;

  // If topHeaders has >= 2 named headers and rows start near row 2, topHeaders is the header row
  if (nonEmptyTop.length >= 2 && firstRowIdx <= 3) {
    return { headerRow: topHeaders, dataRows: matrixRows };
  }

  // Otherwise check if row 0 of matrixRows is a single banner title and row 1 is the real header row
  const row0NonEmpty = matrixRows[0].cells
    .map((c) => cleanCellText(c))
    .filter(Boolean);
  if (matrixRows.length >= 3 && row0NonEmpty.length === 1) {
    const row1NonEmpty = matrixRows[1].cells
      .map((c) => cleanCellText(c))
      .filter(Boolean);
    const row1HeaderLike = row1NonEmpty.filter((t) => isHeaderTextLike(t));
    if (row1NonEmpty.length >= 2 && row1HeaderLike.length >= 2) {
      return { headerRow: matrixRows[1].cells, dataRows: matrixRows.slice(2) };
    }
  }

  if (nonEmptyTop.length > 0) {
    return { headerRow: topHeaders, dataRows: matrixRows };
  }

  return { headerRow: matrixRows[0].cells, dataRows: matrixRows.slice(1) };
}

function detectColumnGroup(
  upperLabel: string,
  origColIndex: number,
  allHeadersUpper: string[],
  localColPos: number
): ColumnThemeGroup {
  if (
    upperLabel.includes('BELUM ADA MDGO') ||
    upperLabel.includes('BELUM ADA MDIGO') ||
    upperLabel.includes('BELUM DIPANTAU') ||
    upperLabel.includes('DAFTAR CENTER')
  ) {
    return 'daftar_center';
  }

  const isStaffNameHeader =
    /NAMA\s*(STAF|OFFICER|KARYAWAN|PEGAWAI|AO|FO)/.test(upperLabel) ||
    /^(STAF|OFFICER|PEGAWAI|NAMA)$/.test(upperLabel);

  if (isStaffNameHeader) {
    // Check if there is a Daftar Center column nearby on the right or if this is the right-side NAMA STAF (>= col O / index 13+)
    const hasDaftarCenterToRight = allHeadersUpper
      .slice(localColPos + 1, localColPos + 4)
      .some(
        (h) =>
          h.includes('BELUM ADA MDGO') ||
          h.includes('BELUM ADA MDIGO') ||
          h.includes('BELUM DIPANTAU')
      );
    if (localColPos > 0 && (origColIndex >= 13 || hasDaftarCenterToRight)) {
      return 'daftar_center';
    }
    if (localColPos === 0 || origColIndex === 0) {
      return 'staff_left';
    }
    return 'daftar_center';
  }

  if (origColIndex >= 14 && origColIndex <= 16) {
    return 'daftar_center';
  }

  if (upperLabel.includes('MDGO') || upperLabel.includes('MDIGO')) {
    return 'mdgo';
  }

  if (
    upperLabel.includes('LOGIN') ||
    upperLabel.includes('LOGI') ||
    upperLabel.includes('ANGGOTA') ||
    upperLabel.includes('AGT')
  ) {
    return 'login';
  }

  if (upperLabel.includes('PANTAU')) {
    return 'pemantauan';
  }

  if (upperLabel.includes('JUMLAH CENTER')) {
    const nextUpper = allHeadersUpper[localColPos + 1] || '';
    const prevUpper = allHeadersUpper[localColPos - 1] || '';
    if (nextUpper.includes('PANTAU') || prevUpper.includes('LOGIN')) {
      return 'pemantauan';
    }
    if (nextUpper.includes('MDGO') || nextUpper.includes('MDIGO')) {
      return 'mdgo';
    }
    return origColIndex >= 8 ? 'pemantauan' : 'mdgo';
  }

  return 'default';
}

function parseUnifiedLainLainTable(
  rows: GenericSheetRow[],
  rangeConfig?: LainLainRangeConfig,
  customEntry?: TableCustomizationEntry
): ParsedLainLainTable | null {
  const { topHeaders, matrixRows } = buildMatrixFromGenericRows(rows);
  if (matrixRows.length === 0) return null;

  const baseRange = sanitizeLainLainRange(rangeConfig);
  const effectiveRange = customEntry
    ? sanitizeLainLainRange({
        startCol: customEntry.startCol || baseRange.startCol,
        endCol: customEntry.endCol || baseRange.endCol,
        headerRow: customEntry.headerRow || baseRange.headerRow,
        dataStartRow: customEntry.dataStartRow || baseRange.dataStartRow,
        dataEndRow: baseRange.dataEndRow,
      })
    : baseRange;
  const isDefaultHeaderAndStart =
    effectiveRange.headerRow === DEFAULT_LAIN_LAIN_RANGE.headerRow &&
    effectiveRange.dataStartRow === DEFAULT_LAIN_LAIN_RANGE.dataStartRow;

  const rowByNumber = new Map<number, CellPrimitive[]>();
  if (topHeaders.length > 0) {
    rowByNumber.set(1, topHeaders);
  }
  matrixRows.forEach((m) => {
    rowByNumber.set(m.rowIndex, m.cells);
  });

  let headerRow: CellPrimitive[] = [];
  let candidateDataRows: RawMatrixRow[] = [];

  if (isDefaultHeaderAndStart) {
    const resolved = resolveHeaderAndDataRows(topHeaders, matrixRows);
    headerRow = resolved.headerRow;
    candidateDataRows = resolved.dataRows;
  } else {
    headerRow = rowByNumber.get(effectiveRange.headerRow) || topHeaders;
    if (
      effectiveRange.dataStartRow === 1 &&
      effectiveRange.headerRow !== 1 &&
      rowByNumber.has(1)
    ) {
      candidateDataRows.push({ rowIndex: 1, cells: rowByNumber.get(1)! });
    }
    matrixRows.forEach((m) => {
      if (m.rowIndex !== effectiveRange.headerRow) {
        candidateDataRows.push(m);
      }
    });
  }

  const dataStartNum = Math.max(1, effectiveRange.dataStartRow);
  const dataEndNum =
    effectiveRange.dataEndRow > 0
      ? Math.max(dataStartNum, effectiveRange.dataEndRow)
      : Infinity;

  const dataRows = candidateDataRows.filter(
    (r) => r.rowIndex >= dataStartNum && r.rowIndex <= dataEndNum
  );
  if (dataRows.length === 0) return null;

  const maxLen = Math.max(
    headerRow.length,
    ...dataRows.map((r) => r.cells.length)
  );
  const colStartIdx = Math.max(0, excelColLetterToIndex(effectiveRange.startCol));
  const rawEndIdx = excelColLetterToIndex(effectiveRange.endCol);
  const colEndIdx =
    rawEndIdx >= 0
      ? Math.min(Math.max(colStartIdx, rawEndIdx), maxLen - 1)
      : maxLen - 1;

  const customMapping = customEntry?.customMapping || {};
  const customHeaders = customEntry?.customHeaders || {};

  // Skip empty separator columns and auto-hide columns whose Excel header is empty
  const activeColSpecs: { origCol: number; baseLetter: string; displayHeader: string }[] = [];
  for (let c = colStartIdx; c <= colEndIdx; c++) {
    const baseLetter = indexToExcelColLetter(c);
    const mappedLetter = sanitizeExcelColLetter(
      customMapping[baseLetter],
      baseLetter
    );
    const sourceCol = Math.max(0, excelColLetterToIndex(mappedLetter));
    const hText = cleanCellText(headerRow[sourceCol]);
    if (isTechnicalKey(hText)) continue;
    const isHeaderEmpty = hText === '' || isPlaceholderColKey(hText);
    if (customEntry) {
      // Auto-Hide: jika sel header di sheet Excel kosong, otomatis sembunyikan kolom
      if (isHeaderEmpty) continue;
      const customLabel = customHeaders[baseLetter]?.trim();
      activeColSpecs.push({
        origCol: sourceCol,
        baseLetter,
        displayHeader: customLabel || hText,
      });
    } else {
      const hasData = dataRows.some((r) => cleanCellText(r.cells[sourceCol]) !== '');
      if (!isHeaderEmpty || hasData) {
        activeColSpecs.push({
          origCol: sourceCol,
          baseLetter,
          displayHeader: isHeaderEmpty
            ? `Kolom ${activeColSpecs.length + 1}`
            : hText,
        });
      }
    }
  }

  if (activeColSpecs.length === 0) return null;

  const activeOrigCols = activeColSpecs.map((spec) => spec.origCol);
  const compactHeaders = activeColSpecs.map((spec) => spec.displayHeader);
  const compactHeadersUpper = compactHeaders.map((h) => h.toUpperCase());

  const compactRows: ParsedRowEntry[] = dataRows
    .map((r) => {
      const cells = activeOrigCols.map((origCol) => r.cells[origCol] ?? '');
      const firstTexts = cells
        .slice(0, 3)
        .map((c) => cleanCellText(c))
        .filter(Boolean);
      const isSummary = firstTexts.some((t) => isSummaryLabelText(t));
      return {
        rawRowIndex: r.rowIndex,
        cells,
        isSummary,
      };
    })
    .filter((r) => r.cells.some((c) => cleanCellText(c) !== ''));

  if (compactRows.length === 0) return null;

  const columns: ParsedColumnMeta[] = compactHeaders.map((label, colIdx) => {
    const origColIndex = activeOrigCols[colIdx];
    const upperLabel = compactHeadersUpper[colIdx];

    const nonEmptyVals = compactRows
      .map((r) => r.cells[colIdx])
      .filter((v) => cleanCellText(v) !== '');

    const parsedStats = nonEmptyVals.map((v) => parseGenericNumericCell(v));
    const numericCount = parsedStats.filter((p) => p.valid).length;
    const percentSignCount = parsedStats.filter((p) => p.hasPercentSign).length;

    const headerHasPercent =
      label.includes('%') || /\b(PERSEN|PERSENTASE|RASIO)\b/i.test(label);

    const isPercent =
      label.includes('%') ||
      (nonEmptyVals.length > 0 &&
        (headerHasPercent || percentSignCount / nonEmptyVals.length >= 0.5));

    const plainNumericVals = parsedStats
      .filter((p) => p.valid && !p.hasPercentSign)
      .map((p) => Math.abs(p.num));
    const hasFractionalRatio = plainNumericVals.some((n) => n > 0 && n < 1);
    const maxPlainAbs =
      plainNumericVals.length > 0 ? Math.max(...plainNumericVals) : 0;
    const useRatioScale =
      isPercent &&
      plainNumericVals.length > 0 &&
      maxPlainAbs <= 1.5 &&
      (hasFractionalRatio || maxPlainAbs <= 1);

    const group = detectColumnGroup(
      upperLabel,
      origColIndex,
      compactHeadersUpper,
      colIdx
    );

    const isCenterListCol =
      upperLabel.includes('BELUM ADA MDGO') ||
      upperLabel.includes('BELUM ADA MDIGO') ||
      upperLabel.includes('BELUM DIPANTAU') ||
      (group === 'daftar_center' && !/NAMA/i.test(upperLabel));

    const isStaffCol =
      /NAMA\s*(STAF|OFFICER|KARYAWAN|PEGAWAI|AO|FO)/i.test(label) ||
      /^(STAF|OFFICER|PEGAWAI|NAMA)$/i.test(label);

    const dateLikeCount = nonEmptyVals.filter((v) =>
      isStrictDateLikeValue(v, label)
    ).length;
    const isDateCol =
      !isPercent &&
      !isCenterListCol &&
      !isStaffCol &&
      nonEmptyVals.length > 0 &&
      dateLikeCount / nonEmptyVals.length >= 0.5;

    const isNumeric =
      !isPercent &&
      !isCenterListCol &&
      !isDateCol &&
      nonEmptyVals.length > 0 &&
      numericCount / nonEmptyVals.length >= 0.6;

    const isSeqLabel =
      upperLabel === 'NO' ||
      upperLabel === 'NO.' ||
      upperLabel === 'NOMOR' ||
      upperLabel === '1';
    const isSequentialValues =
      nonEmptyVals.length > 0 &&
      parsedStats.every(
        (p, idx) => p.valid && Number.isInteger(p.num) && p.num === idx + 1
      );
    const isIndexCol =
      isSeqLabel || (colIdx === 0 && isNumeric && isSequentialValues);

    const maxTextLen = nonEmptyVals.reduce<number>(
      (max, v) => Math.max(max, cleanCellText(v).length),
      0
    );
    const hasMultilineOrList = nonEmptyVals.some((v) => {
      const s = cleanCellText(v);
      return (
        s.includes('\n') ||
        (s.split(',').length >= 2 && !isNumeric && !isPercent) ||
        s.includes('•')
      );
    });
    const isLongText =
      isCenterListCol ||
      (!isNumeric &&
        !isPercent &&
        !isDateCol &&
        (maxTextLen >= 24 || hasMultilineOrList));

    return {
      index: colIdx,
      origColIndex,
      label,
      upperLabel,
      group,
      isPercent,
      useRatioScale,
      isDateCol,
      isNumeric,
      isLongText,
      isCenterListCol,
      isIndexCol,
      isStaffCol,
    };
  });

  const staffColIndex = columns.findIndex((c) => c.isStaffCol);
  let labelColIndex = columns.findIndex(
    (c) =>
      c.group === 'staff_left' ||
      (c.isStaffCol && c.group !== 'daftar_center')
  );
  if (labelColIndex === -1) {
    labelColIndex = columns.findIndex(
      (c) =>
        !c.isNumeric &&
        !c.isPercent &&
        !c.isDateCol &&
        !c.isIndexCol &&
        !c.isCenterListCol
    );
  }
  if (labelColIndex === -1) labelColIndex = 0;

  const metricColumns = columns.filter(
    (c) =>
      (c.isNumeric || c.isPercent) &&
      !c.isIndexCol &&
      !c.isCenterListCol &&
      c.index !== labelColIndex
  );

  return {
    columns,
    rows: compactRows,
    staffColIndex,
    labelColIndex,
    metricColumns,
  };
}

function getNumericMetricValue(
  rawCell: CellPrimitive,
  col: ParsedColumnMeta
): number | null {
  const parsed = parseGenericNumericCell(rawCell);
  if (!parsed.valid) return null;
  if (col.isPercent && !parsed.hasPercentSign && col.useRatioScale) {
    return parsed.num * 100;
  }
  return parsed.num;
}

function getHeaderCellClasses(group: ColumnThemeGroup): string {
  switch (group) {
    case 'staff_left':
      return 'bg-sky-100 text-slate-900 font-bold';
    case 'mdgo':
      return 'bg-lime-200/80 text-slate-900 font-bold';
    case 'login':
      return 'bg-orange-100 text-slate-900 font-bold';
    case 'pemantauan':
      return 'bg-purple-200/75 text-slate-900 font-bold';
    case 'daftar_center':
      return 'bg-[#0b3553] text-white font-bold';
    default:
      return 'bg-[#0f5c63] text-white font-bold';
  }
}

function getDataCellBgClasses(
  group: ColumnThemeGroup,
  isSummary: boolean,
  isStickyLeft = false
): string {
  if (isSummary) {
    switch (group) {
      case 'staff_left':
        return 'bg-sky-100 text-slate-900 font-extrabold';
      case 'mdgo':
        return 'bg-lime-200/70 text-slate-900 font-extrabold';
      case 'login':
        return 'bg-orange-100/85 text-slate-900 font-extrabold';
      case 'pemantauan':
        return 'bg-purple-200/65 text-slate-900 font-extrabold';
      case 'daftar_center':
        return 'bg-lime-100 text-slate-900 font-extrabold';
      default:
        return 'bg-slate-100 text-slate-900 font-extrabold';
    }
  }

  switch (group) {
    case 'staff_left':
      return isStickyLeft
        ? 'bg-sky-100 text-slate-900 font-bold'
        : 'bg-sky-100/80 text-slate-900 font-bold';
    case 'mdgo':
      return isStickyLeft
        ? 'bg-lime-50 text-slate-800'
        : 'bg-lime-50/45 text-slate-800';
    case 'login':
      return isStickyLeft
        ? 'bg-orange-50 text-slate-800'
        : 'bg-orange-50/45 text-slate-800';
    case 'pemantauan':
      return isStickyLeft
        ? 'bg-purple-50 text-slate-800'
        : 'bg-purple-50/40 text-slate-800';
    case 'daftar_center':
      return isStickyLeft
        ? 'bg-lime-50 text-slate-800'
        : 'bg-lime-50/80 text-slate-800';
    default:
      return 'bg-white text-slate-800';
  }
}

function buildChartModes(table: ParsedLainLainTable): ChartModeOption[] {
  const modes: ChartModeOption[] = [];

  const pctMdgo = table.columns.find(
    (c) => c.isPercent && (c.upperLabel.includes('MDGO') || c.upperLabel.includes('MDIGO'))
  );
  const pctLogin = table.columns.find(
    (c) => c.isPercent && (c.upperLabel.includes('LOGIN') || c.upperLabel.includes('LOGI'))
  );
  const pctPantau = table.columns.find(
    (c) => c.isPercent && c.upperLabel.includes('PANTAU')
  );

  const pctSeries: ChartSeriesDef[] = [];
  if (pctMdgo) {
    pctSeries.push({
      colIndex: pctMdgo.index,
      label: '% MDGO',
      color: '#16a34a',
      isPercent: true,
    });
  }
  if (pctLogin) {
    pctSeries.push({
      colIndex: pctLogin.index,
      label: '% LOGIN',
      color: '#ea580c',
      isPercent: true,
    });
  }
  if (pctPantau) {
    pctSeries.push({
      colIndex: pctPantau.index,
      label: '% PANTAU',
      color: '#7c3aed',
      isPercent: true,
    });
  }
  if (pctSeries.length === 0) {
    table.columns
      .filter((c) => c.isPercent)
      .slice(0, 4)
      .forEach((c, idx) => {
        pctSeries.push({
          colIndex: c.index,
          label: c.label,
          color: FALLBACK_CHART_COLORS[idx % FALLBACK_CHART_COLORS.length],
          isPercent: true,
        });
      });
  }
  if (pctSeries.length > 0) {
    modes.push({
      id: 'PCT',
      label: '% Capaian',
      series: pctSeries,
      isPercentScale: true,
    });
  }

  // MDGO counts (Sudah vs Belum)
  const mdgoSudah = table.columns.find(
    (c) =>
      c.isNumeric &&
      c.group === 'mdgo' &&
      c.upperLabel.includes('SUDAH')
  );
  const mdgoBelum = table.columns.find(
    (c) =>
      c.isNumeric &&
      c.group === 'mdgo' &&
      c.upperLabel.includes('BELUM')
  );
  if (mdgoSudah || mdgoBelum) {
    const s: ChartSeriesDef[] = [];
    if (mdgoSudah) {
      s.push({
        colIndex: mdgoSudah.index,
        label: 'Sudah MDGO',
        color: '#16a34a',
        isPercent: false,
      });
    }
    if (mdgoBelum) {
      s.push({
        colIndex: mdgoBelum.index,
        label: 'Belum MDGO',
        color: '#ef4444',
        isPercent: false,
      });
    }
    modes.push({
      id: 'MDGO',
      label: 'Center MDGO',
      series: s,
      isPercentScale: false,
    });
  }

  // Login Anggota counts (Sudah vs Belum)
  const loginSudah = table.columns.find(
    (c) =>
      c.isNumeric &&
      c.group === 'login' &&
      c.upperLabel.includes('SUDAH')
  );
  const loginBelum = table.columns.find(
    (c) =>
      c.isNumeric &&
      c.group === 'login' &&
      c.upperLabel.includes('BELUM')
  );
  if (loginSudah || loginBelum) {
    const s: ChartSeriesDef[] = [];
    if (loginSudah) {
      s.push({
        colIndex: loginSudah.index,
        label: 'Sudah Login',
        color: '#ea580c',
        isPercent: false,
      });
    }
    if (loginBelum) {
      s.push({
        colIndex: loginBelum.index,
        label: 'Belum Login',
        color: '#94a3b8',
        isPercent: false,
      });
    }
    modes.push({
      id: 'LOGIN',
      label: 'Login Anggota',
      series: s,
      isPercentScale: false,
    });
  }

  // Pemantauan counts (Sudah vs Belum)
  const pantauSudah = table.columns.find(
    (c) =>
      c.isNumeric &&
      c.group === 'pemantauan' &&
      c.upperLabel.includes('SUDAH')
  );
  const pantauBelum = table.columns.find(
    (c) =>
      c.isNumeric &&
      c.group === 'pemantauan' &&
      c.upperLabel.includes('BELUM')
  );
  if (pantauSudah || pantauBelum) {
    const s: ChartSeriesDef[] = [];
    if (pantauSudah) {
      s.push({
        colIndex: pantauSudah.index,
        label: 'Sudah Dipantau',
        color: '#7c3aed',
        isPercent: false,
      });
    }
    if (pantauBelum) {
      s.push({
        colIndex: pantauBelum.index,
        label: 'Belum Dipantau',
        color: '#f59e0b',
        isPercent: false,
      });
    }
    modes.push({
      id: 'PANTAU',
      label: 'Pemantauan',
      series: s,
      isPercentScale: false,
    });
  }

  // Generic numeric fallback if none of the specific groups matched
  if (modes.length === 0 && table.metricColumns.length > 0) {
    const firstCols = table.metricColumns.slice(0, 3);
    modes.push({
      id: 'AUTO',
      label: 'Ringkasan Data',
      series: firstCols.map((c, idx) => ({
        colIndex: c.index,
        label: c.label,
        color: FALLBACK_CHART_COLORS[idx % FALLBACK_CHART_COLORS.length],
        isPercent: c.isPercent,
      })),
      isPercentScale: firstCols.every((c) => c.isPercent),
    });
  }

  return modes;
}

export function LainLainDynamicSection({
  rows,
  staffFilterName = null,
  staffFilterCandidates = null,
  rangeConfig = DEFAULT_LAIN_LAIN_RANGE,
  canEditRange = false,
  onApplyRange,
  onResetRange,
}: LainLainDynamicSectionProps) {
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedChartMode, setSelectedChartMode] = useState<ChartModeId>('PCT');

  const effectiveRange = useMemo(
    () => sanitizeLainLainRange(rangeConfig),
    [rangeConfig]
  );

  const [draftStartCol, setDraftStartCol] = useState(effectiveRange.startCol);
  const [draftEndCol, setDraftEndCol] = useState(effectiveRange.endCol);
  const [draftHeaderRow, setDraftHeaderRow] = useState(
    String(effectiveRange.headerRow)
  );
  const [draftDataStartRow, setDraftDataStartRow] = useState(
    String(effectiveRange.dataStartRow)
  );
  const [draftDataEndRow, setDraftDataEndRow] = useState(
    effectiveRange.dataEndRow > 0 ? String(effectiveRange.dataEndRow) : ''
  );

  useEffect(() => {
    setDraftStartCol(effectiveRange.startCol);
    setDraftEndCol(effectiveRange.endCol);
    setDraftHeaderRow(String(effectiveRange.headerRow));
    setDraftDataStartRow(String(effectiveRange.dataStartRow));
    setDraftDataEndRow(
      effectiveRange.dataEndRow > 0 ? String(effectiveRange.dataEndRow) : ''
    );
  }, [
    effectiveRange.startCol,
    effectiveRange.endCol,
    effectiveRange.headerRow,
    effectiveRange.dataStartRow,
    effectiveRange.dataEndRow,
  ]);

  const handleApplyClick = () => {
    const nextSanitized = sanitizeLainLainRange({
      startCol: draftStartCol,
      endCol: draftEndCol,
      headerRow: Number(draftHeaderRow) || 1,
      dataStartRow: Number(draftDataStartRow) || 2,
      dataEndRow: draftDataEndRow.trim() === '' ? 0 : Number(draftDataEndRow) || 0,
    });
    setDraftStartCol(nextSanitized.startCol);
    setDraftEndCol(nextSanitized.endCol);
    setDraftHeaderRow(String(nextSanitized.headerRow));
    setDraftDataStartRow(String(nextSanitized.dataStartRow));
    setDraftDataEndRow(
      nextSanitized.dataEndRow > 0 ? String(nextSanitized.dataEndRow) : ''
    );
    void onApplyRange?.(nextSanitized);
  };

  const handleResetClick = () => {
    setDraftStartCol(DEFAULT_LAIN_LAIN_RANGE.startCol);
    setDraftEndCol(DEFAULT_LAIN_LAIN_RANGE.endCol);
    setDraftHeaderRow(String(DEFAULT_LAIN_LAIN_RANGE.headerRow));
    setDraftDataStartRow(String(DEFAULT_LAIN_LAIN_RANGE.dataStartRow));
    setDraftDataEndRow('');
    if (onResetRange) {
      void onResetRange();
    } else {
      void onApplyRange?.({ ...DEFAULT_LAIN_LAIN_RANGE });
    }
  };

  const { sheets: contextSheets, tableCustomizations } = useTableCustomization();
  const activeLainLainCustom = tableCustomizations['progres_lainlain'];

  const effectiveSourceRows = useMemo(() => {
    const customSheet = activeLainLainCustom?.sheet?.trim();
    if (customSheet && customSheet.toUpperCase() !== 'LAIN-LAIN') {
      const fromContext = getSheetRowsCaseInsensitive(
        contextSheets,
        customSheet
      );
      if (fromContext.length > 0) return fromContext;
    }
    return rows;
  }, [rows, contextSheets, activeLainLainCustom?.sheet]);

  const parsedTable = useMemo(
    () =>
      parseUnifiedLainLainTable(
        effectiveSourceRows,
        effectiveRange,
        activeLainLainCustom
      ),
    [effectiveSourceRows, effectiveRange, activeLainLainCustom]
  );

  const activeStaffFilter =
    staffFilterCandidates && staffFilterCandidates.length > 0
      ? staffFilterCandidates
      : staffFilterName;

  const visibleRows = useMemo(() => {
    if (!parsedTable) return [];
    let list = parsedTable.rows;

    if (activeStaffFilter) {
      if (parsedTable.staffColIndex !== -1) {
        list = list.filter((r) => {
          if (r.isSummary) return false;
          const leftName = r.cells[parsedTable.staffColIndex];
          if (matchesStaffFilter(leftName, activeStaffFilter)) return true;
          // Fallback check on right-side staff column if left-side was blank
          return parsedTable.columns.some(
            (c) =>
              c.isStaffCol && matchesStaffFilter(r.cells[c.index], activeStaffFilter)
          );
        });
      } else {
        // Fallback when custom range does not have a standard staff column header:
        // still strictly isolate rows belonging to the logged-in staff.
        list = list.filter((r) => {
          if (r.isSummary) return false;
          return r.cells.some((cell) =>
            matchesStaffFilter(cell, activeStaffFilter)
          );
        });
      }
    }

    const q = searchQuery.trim().toLowerCase();
    if (q) {
      list = list.filter((r) =>
        r.cells.some((c) => cleanCellText(c).toLowerCase().includes(q))
      );
    }

    return list;
  }, [parsedTable, searchQuery, activeStaffFilter]);

  const chartModes = useMemo(
    () => (parsedTable ? buildChartModes(parsedTable) : []),
    [parsedTable]
  );

  const activeChartMode = useMemo(() => {
    if (chartModes.length === 0) return null;
    return (
      chartModes.find((m) => m.id === selectedChartMode) || chartModes[0]
    );
  }, [chartModes, selectedChartMode]);

  const chartData = useMemo(() => {
    if (!parsedTable || !activeChartMode) return [];
    const dataRowsOnly = visibleRows.filter((r) => !r.isSummary);

    return dataRowsOnly
      .map((r) => {
        const fullLabel =
          cleanCellText(r.cells[parsedTable.labelColIndex]) ||
          `Baris ${r.rawRowIndex}`;
        const item: Record<string, string | number> = {
          name: toShortChartLabel(fullLabel),
          fullLabel,
        };
        let hasAnyNumber = false;
        activeChartMode.series.forEach((s) => {
          const colMeta = parsedTable.columns[s.colIndex];
          if (!colMeta) return;
          const val = getNumericMetricValue(r.cells[s.colIndex], colMeta);
          if (val !== null) {
            item[`s_${s.colIndex}`] = s.isPercent
              ? Math.round(val)
              : Number(val.toFixed(2));
            hasAnyNumber = true;
          } else {
            item[`s_${s.colIndex}`] = 0;
          }
        });
        return hasAnyNumber ? item : null;
      })
      .filter((item): item is Record<string, string | number> => item !== null);
  }, [parsedTable, activeChartMode, visibleRows]);

  const showChart = Boolean(activeChartMode && chartData.length > 0);

  return (
    <div className="bg-white rounded-2xl p-4 sm:p-6 border border-slate-200/80 space-y-5">
      {/* Header Bagian: Laporan Lain-lain */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div>
          <h3 className="text-base sm:text-lg font-extrabold text-slate-900 font-display">
            Laporan Lain-lain
          </h3>
          {staffFilterName && (
            <p className="text-xs text-slate-500 mt-0.5">
              Data khusus staf {staffFilterName}
            </p>
          )}
        </div>

        {parsedTable && (
          <div className="relative w-full sm:w-64">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari staf atau nomor center..."
              className="w-full pl-9 pr-3 py-2 text-xs rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0f5c63]/25 focus:border-[#0f5c63] min-h-[38px]"
            />
          </div>
        )}
      </div>

      {/* Bar Pengaturan Rentang Kolom & Baris Dinamis (Khusus Manajer / Pemilik) */}
      {canEditRange && (
        <div className="rounded-xl border border-slate-200 bg-slate-50/80 p-3 sm:p-3.5 space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="inline-flex items-center gap-1.5 text-xs font-bold text-slate-800">
              <SlidersHorizontal className="w-3.5 h-3.5 text-[#0f5c63] shrink-0" />
              <span>Rentang Kolom & Baris Sheet</span>
            </div>
            <span className="text-[11px] font-semibold text-[#0f5c63] bg-white border border-teal-200/80 px-2 py-0.5 rounded-md tabular-nums">
              Aktif: Kolom {effectiveRange.startCol}–{effectiveRange.endCol} · Header{' '}
              {effectiveRange.headerRow} · Data {effectiveRange.dataStartRow}–
              {effectiveRange.dataEndRow > 0 ? effectiveRange.dataEndRow : 'Akhir'}
            </span>
          </div>

          <div className="flex flex-wrap items-end gap-2.5">
            <label className="flex flex-col gap-1">
              <span className="text-[11px] font-semibold text-slate-600">
                Kolom Awal
              </span>
              <input
                type="text"
                maxLength={3}
                value={draftStartCol}
                onChange={(e) =>
                  setDraftStartCol(
                    e.target.value.toUpperCase().replace(/[^A-Z]/g, '')
                  )
                }
                placeholder="A"
                className="w-16 px-2.5 py-1.5 text-xs font-bold uppercase text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
              />
            </label>

            <label className="flex flex-col gap-1">
              <span className="text-[11px] font-semibold text-slate-600">
                Kolom Akhir
              </span>
              <input
                type="text"
                maxLength={3}
                value={draftEndCol}
                onChange={(e) =>
                  setDraftEndCol(
                    e.target.value.toUpperCase().replace(/[^A-Z]/g, '')
                  )
                }
                placeholder="Q"
                className="w-16 px-2.5 py-1.5 text-xs font-bold uppercase text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
              />
            </label>

            <label className="flex flex-col gap-1">
              <span className="text-[11px] font-semibold text-slate-600">
                Baris Header
              </span>
              <input
                type="number"
                min={1}
                max={1000}
                value={draftHeaderRow}
                onChange={(e) => setDraftHeaderRow(e.target.value)}
                placeholder="1"
                className="w-20 px-2.5 py-1.5 text-xs font-mono font-bold text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
              />
            </label>

            <div className="flex flex-col gap-1">
              <span className="text-[11px] font-semibold text-slate-600">
                Baris Data (Dari – Sampai)
              </span>
              <div className="flex items-center gap-1.5">
                <input
                  type="number"
                  min={1}
                  max={5000}
                  value={draftDataStartRow}
                  onChange={(e) => setDraftDataStartRow(e.target.value)}
                  placeholder="2"
                  aria-label="Baris data awal"
                  className="w-16 px-2 py-1.5 text-xs font-mono font-bold text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                />
                <span className="text-xs font-semibold text-slate-400">s.d.</span>
                <input
                  type="number"
                  min={0}
                  max={5000}
                  value={draftDataEndRow}
                  onChange={(e) => setDraftDataEndRow(e.target.value)}
                  placeholder="0 (Auto)"
                  aria-label="Baris data akhir (0 untuk otomatis)"
                  className="w-24 px-2 py-1.5 text-xs font-mono font-bold text-center rounded-lg border border-slate-300 bg-white focus:outline-none focus:border-[#0f5c63] focus:ring-2 focus:ring-[#0f5c63]/20 min-h-[34px]"
                />
              </div>
            </div>

            <div className="flex items-center gap-2 sm:ml-auto pt-1 sm:pt-0">
              <button
                type="button"
                onClick={handleApplyClick}
                className="px-3.5 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] text-white font-bold text-xs transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
              >
                Terapkan
              </button>
              <button
                type="button"
                onClick={handleResetClick}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white border border-slate-300 hover:bg-slate-100 text-slate-700 font-bold text-xs transition-colors cursor-pointer whitespace-nowrap min-h-[34px]"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span>Reset Default A–Q</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {!parsedTable ? (
        <div className="py-10 text-center text-xs text-slate-400 bg-slate-50 rounded-xl border border-slate-200/60">
          {rows.length === 0
            ? 'Belum ada data tambahan pada laporan Excel.'
            : `Tidak ada data pada rentang Kolom ${effectiveRange.startCol}–${effectiveRange.endCol} (Header baris ${effectiveRange.headerRow}, Data baris ${effectiveRange.dataStartRow}–${effectiveRange.dataEndRow > 0 ? effectiveRange.dataEndRow : 'Akhir'}).`}
        </div>
      ) : (
        <>
          {/* Grafik Visual Interaktif */}
          {showChart && activeChartMode && (
            <div className="rounded-xl border border-slate-200/80 bg-slate-50/50 p-3.5 sm:p-4 space-y-3">
              <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-2.5">
                <div className="flex items-center gap-2">
                  <BarChart3 className="w-4 h-4 text-[#0f5c63] shrink-0" />
                  <div>
                    <div className="text-xs sm:text-sm font-extrabold text-slate-900 font-display">
                      Grafik Perbandingan {activeChartMode.label} per Staf
                    </div>
                    <div className="text-[11px] text-slate-500">
                      Sentuh atau arahkan kursor pada batang grafik untuk melihat rincian angka
                    </div>
                  </div>
                </div>

                {chartModes.length > 1 && (
                  <div className="flex flex-wrap items-center gap-1 p-1 bg-white border border-slate-200 rounded-lg self-start lg:self-auto">
                    {chartModes.map((mode) => (
                      <button
                        key={mode.id}
                        type="button"
                        onClick={() => setSelectedChartMode(mode.id)}
                        className={`px-2.5 py-1.5 text-[11px] font-bold rounded-md transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                          activeChartMode.id === mode.id
                            ? 'bg-[#0f5c63] text-white'
                            : 'text-slate-600 hover:bg-slate-100'
                        }`}
                      >
                        {mode.label}
                      </button>
                    ))}
                  </div>
                )}
              </div>

              <div className="overflow-x-auto pb-1">
                <div
                  style={{
                    minWidth: `${Math.max(
                      320,
                      chartData.length * (activeChartMode.series.length > 1 ? 82 : 58)
                    )}px`,
                  }}
                  className="h-[260px] sm:h-[290px] w-full"
                >
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart
                      data={chartData}
                      margin={{ top: 10, right: 14, left: 0, bottom: 16 }}
                    >
                      <CartesianGrid
                        strokeDasharray="3 3"
                        vertical={false}
                        stroke="#e2e8f0"
                      />
                      <XAxis
                        dataKey="name"
                        interval={0}
                        tick={LAIN_X_TICK}
                        axisLine={LAIN_AXIS_LINE}
                        tickLine={false}
                      />
                      <YAxis
                        width={50}
                        domain={
                          activeChartMode.isPercentScale
                            ? LAIN_PERCENT_DOMAIN
                            : LAIN_AUTO_DOMAIN
                        }
                        tickFormatter={
                          activeChartMode.isPercentScale
                            ? formatLainPercentTick
                            : formatLainIntegerTick
                        }
                        tick={LAIN_Y_TICK}
                        axisLine={false}
                        tickLine={false}
                      />
                      <Tooltip
                        cursor={{ fill: '#f1f5f9', opacity: 0.7 }}
                        content={({ active, payload }) => {
                          if (!active || !payload || payload.length === 0) {
                            return null;
                          }
                          const datum = payload[0]?.payload as
                            | Record<string, string | number>
                            | undefined;
                          if (!datum) return null;

                          return (
                            <div className="rounded-xl bg-white border border-slate-200 shadow-lg p-3 text-xs space-y-1.5 min-w-[205px]">
                              <div className="font-extrabold font-display text-slate-900 border-b border-slate-100 pb-1">
                                {String(datum.fullLabel || datum.name)}
                              </div>
                              {activeChartMode.series.map((s) => {
                                const val = Number(datum[`s_${s.colIndex}`] ?? 0);
                                return (
                                  <div
                                    key={s.colIndex}
                                    className="flex items-center justify-between gap-3"
                                  >
                                    <span className="inline-flex items-center gap-1.5 text-slate-600">
                                      <span
                                        className="w-2.5 h-2.5 rounded-xs shrink-0"
                                        style={{ backgroundColor: s.color }}
                                      />
                                      <span>{s.label}:</span>
                                    </span>
                                    <span
                                      className="font-extrabold font-mono tabular-nums"
                                      style={{ color: s.color }}
                                    >
                                      {s.isPercent
                                        ? formatWholePercent(val)
                                        : formatNumberID(val)}
                                    </span>
                                  </div>
                                );
                              })}
                            </div>
                          );
                        }}
                      />
                      <Legend
                        wrapperStyle={{
                          fontSize: '11px',
                          paddingTop: '6px',
                          fontFamily: 'Plus Jakarta Sans, sans-serif',
                        }}
                      />
                      {activeChartMode.series.map((s) => (
                        <Bar
                          key={s.colIndex}
                          dataKey={`s_${s.colIndex}`}
                          name={s.label}
                          fill={s.color}
                          radius={[4, 4, 0, 0]}
                          maxBarSize={28}
                        />
                      ))}
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>
            </div>
          )}

          {/* Tabel Excel-Style Dinamis */}
          {visibleRows.length === 0 ? (
            <div className="py-8 text-center text-xs text-slate-400 bg-slate-50 rounded-xl border border-slate-200/60">
              {searchQuery.trim()
                ? 'Tidak ada baris yang cocok dengan pencarian Anda.'
                : staffFilterName
                ? `Belum ada data untuk staf ${staffFilterName}.`
                : 'Belum ada data untuk ditampilkan.'}
            </div>
          ) : (
            <TableFullscreenWrapper
              tableId="progres_lainlain"
              rangeNative
              defaultSheet="LAIN-LAIN"
              defaultStartCol={effectiveRange.startCol}
              defaultEndCol={effectiveRange.endCol}
              defaultHeaderRow={effectiveRange.headerRow}
              defaultDataStartRow={effectiveRange.dataStartRow}
              getSaveTableCustomizationExtraConfig={(savedEntry) => ({
                lainLainRange: sanitizeLainLainRange({
                  startCol: savedEntry.startCol,
                  endCol: savedEntry.endCol,
                  headerRow: savedEntry.headerRow || effectiveRange.headerRow,
                  dataStartRow:
                    savedEntry.dataStartRow || effectiveRange.dataStartRow,
                  dataEndRow: effectiveRange.dataEndRow,
                }),
              })}
              getResetTableCustomizationExtraConfig={() => ({
                lainLainRange: { ...DEFAULT_LAIN_LAIN_RANGE },
              })}
              title="Data Pendukung Lain-Lain"
              subtitle={`${visibleRows.length} baris · Kolom pertama & judul terkunci`}
              maxHeightClass="max-h-[540px]"
              borderClassName="border-slate-300"
            >
              <table className="w-full text-left text-xs sm:text-[13px] border-collapse">
                <thead className="sticky top-0 z-20 shadow-[0_1px_0_#cbd5e1]">
                  <tr>
                    {parsedTable.columns.map((col, cIdx) => {
                      const stickyHeaderCls =
                        cIdx === 0
                          ? 'sticky left-0 z-30 sticky-col-shadow'
                          : '';
                      const headerBgCls = getHeaderCellClasses(col.group);
                      const alignCls = col.isCenterListCol
                        ? 'min-w-[250px] max-w-[360px] whitespace-normal text-center leading-snug'
                        : col.isDateCol
                        ? 'min-w-[116px] text-center whitespace-nowrap'
                        : col.isPercent
                        ? 'min-w-[126px] max-w-[152px] whitespace-normal text-center leading-tight'
                        : col.isNumeric
                        ? 'min-w-[98px] max-w-[144px] whitespace-normal text-center leading-tight'
                        : col.isLongText
                        ? 'min-w-[180px] max-w-[280px] whitespace-normal text-center leading-snug'
                        : 'min-w-[118px] text-center whitespace-nowrap';

                      return (
                        <th
                          key={col.index}
                          className={`py-3 px-3 align-middle border-b border-r border-slate-300/80 last:border-r-0 ${headerBgCls} ${alignCls} ${stickyHeaderCls}`}
                        >
                          {col.label}
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200/90">
                  {visibleRows.map((row, rIdx) => (
                    <tr
                      key={`${row.rawRowIndex}_${rIdx}`}
                      className={
                        row.isSummary
                          ? 'border-t-2 border-slate-400'
                          : 'hover:brightness-[0.98] transition-all'
                      }
                    >
                      {parsedTable.columns.map((col, cIdx) => {
                        const rawVal = row.cells[col.index] ?? '';
                        const textVal = cleanCellText(rawVal);
                        const isStickyLeft = cIdx === 0;
                        const cellThemeCls = getDataCellBgClasses(
                          col.group,
                          row.isSummary,
                          isStickyLeft
                        );
                        const stickyCellCls = isStickyLeft
                          ? 'sticky left-0 z-10 sticky-col-shadow'
                          : '';
                        const cellBorderCls =
                          'border-r border-slate-200/80 last:border-r-0';

                        // Kolom Tanggal (2 baris: Hari di atas, DD MMM YYYY di bawah)
                        if (col.isDateCol) {
                          return (
                            <td
                              key={col.index}
                              className={`py-3 px-3.5 align-middle text-center whitespace-nowrap ${cellThemeCls} ${cellBorderCls} ${stickyCellCls}`}
                            >
                              {row.isSummary ? (
                                textVal || '-'
                              ) : (
                                <TwoLineDateCell value={rawVal} />
                              )}
                            </td>
                          );
                        }

                        // Persentase + Excel-style green-teal data bar inside cell
                        if (col.isPercent) {
                          const pct = getNumericMetricValue(rawVal, col);
                          if (pct === null) {
                            return (
                              <td
                                key={col.index}
                                className={`py-3 px-3.5 align-middle text-center text-[15px] sm:text-base font-bold tabular-nums tracking-[-0.015em] whitespace-nowrap text-slate-400 ${cellThemeCls} ${cellBorderCls} ${stickyCellCls}`}
                              >
                                {textVal || '-'}
                              </td>
                            );
                          }
                          const barPct = Math.max(0, Math.min(100, pct));
                          return (
                            <td
                              key={col.index}
                              className={`py-3 px-3.5 align-middle text-center whitespace-nowrap min-w-[126px] ${cellThemeCls} ${cellBorderCls} ${stickyCellCls}`}
                            >
                              <div className="relative flex items-center justify-center min-w-[96px] h-8 px-2.5 rounded border border-teal-200/80 bg-white/85 overflow-hidden">
                                <div
                                  className="absolute inset-y-0 left-0 bg-gradient-to-r from-emerald-300/75 via-teal-300/80 to-teal-400/80 transition-all duration-300"
                                  style={{ width: `${barPct}%` }}
                                />
                                <span className="relative z-10 tabular-nums tracking-[-0.015em] font-extrabold text-slate-900 text-[14.5px] sm:text-[15.5px]">
                                  {formatWholePercent(pct)}
                                </span>
                              </div>
                            </td>
                          );
                        }

                        // Numeric columns (center / member counts; keep right-align if Rupiah)
                        if (col.isNumeric) {
                          const parsed = parseGenericNumericCell(rawVal);
                          const isRupiahCell =
                            /^[-+]?\s*Rp\.?/i.test(textVal) ||
                            /\b(RP|RUPIAH|NOMINAL|OUTSTANDING|OS|DISBURSE|SIMPANAN|SALDO|POKOK)\b/i.test(
                              col.label
                            );
                          return (
                            <td
                              key={col.index}
                              className={`py-3 px-3.5 sm:px-4 align-middle ${
                                isRupiahCell ? 'text-right' : 'text-center'
                              } text-[15px] sm:text-base ${
                                row.isSummary ? 'font-extrabold' : 'font-bold'
                              } tabular-nums tracking-[-0.015em] whitespace-nowrap ${cellThemeCls} ${cellBorderCls} ${stickyCellCls}`}
                            >
                              {parsed.valid
                                ? formatNumberID(
                                    parsed.num,
                                    Number.isInteger(parsed.num) ? 0 : 2
                                  )
                                : textVal || '-'}
                            </td>
                          );
                        }

                        // Kolom P & Q (CENTER BELUM ADA MDGO / CENTER BELUM DIPANTAU) and long text
                        if (col.isCenterListCol || col.isLongText) {
                          const formattedText = col.isCenterListCol
                            ? textVal.replace(/,(?=\S)/g, ', ')
                            : textVal;
                          return (
                            <td
                              key={col.index}
                              className={`py-3 px-3 align-middle text-center text-xs font-medium text-slate-800 leading-relaxed whitespace-normal break-words ${
                                col.isCenterListCol
                                  ? 'min-w-[260px] max-w-[380px]'
                                  : 'min-w-[180px] max-w-[280px]'
                              } ${cellThemeCls} ${cellBorderCls} ${stickyCellCls}`}
                            >
                              {formattedText || '-'}
                            </td>
                          );
                        }

                        // Staff name & short text columns
                        return (
                          <td
                            key={col.index}
                            className={`py-3 px-3 align-middle text-center whitespace-nowrap ${
                              col.isStaffCol ? 'font-bold text-slate-900' : ''
                            } ${cellThemeCls} ${cellBorderCls} ${stickyCellCls}`}
                          >
                            {textVal || '-'}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </TableFullscreenWrapper>
          )}
        </>
      )}
    </div>
  );
}

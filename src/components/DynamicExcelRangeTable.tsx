import { useMemo } from 'react';
import type { TableCustomizationEntry } from '../types/branch';
import { useTableCustomization } from '../contexts/TableCustomizationContext';
import { createGlobalStaffSessionFilter } from '../utils/excelParser';
import { formatNumberID, formatRupiah, parseNumericValue } from '../utils/formatters';
import { extractExcelRangeTable } from '../utils/tableRangeEngine';
import { TwoLineDateCell } from './TwoLineDateCell';

interface DynamicExcelRangeTableProps {
  config: TableCustomizationEntry;
  emptyMessage?: string;
}

export function DynamicExcelRangeTable({
  config,
  emptyMessage,
}: DynamicExcelRangeTableProps) {
  const { sheets, profile, cloudAccessStatus } = useTableCustomization();

  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile, cloudAccessStatus),
    [profile, cloudAccessStatus]
  );

  const extracted = useMemo(
    () => extractExcelRangeTable(sheets, config, { sessionFilter }),
    [sheets, config, sessionFilter]
  );

  if (extracted.activeColumns.length === 0) {
    return (
      <div className="py-10 px-4 text-center text-xs text-slate-500">
        {emptyMessage ||
          `Tidak ada kolom dengan judul (header) aktif pada sheet "${extracted.sheetName}" rentang ${extracted.startCol}–${extracted.endCol} (Baris Header ${extracted.headerRow}).`}
      </div>
    );
  }

  return (
    <table className="w-max min-w-full text-left border-collapse text-xs sm:text-[13px]">
      <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
        <tr>
          {extracted.activeColumns.map((col, cIdx) => {
            const stickyCls =
              cIdx === 0
                ? 'sticky left-0 z-30 bg-[#0f5c63] border-r border-white/15 sticky-col-shadow-dark'
                : '';

            const widthCls = col.isCurrency
              ? 'min-w-[152px]'
              : col.isPercent
              ? 'min-w-[104px]'
              : col.isNumeric
              ? 'min-w-[96px]'
              : '';

            return (
              <th
                key={`${col.baseLetter}_${col.sourceLetter}`}
                className={`py-3 px-3.5 sm:px-4 font-bold text-[11px] sm:text-xs text-center whitespace-nowrap ${widthCls} ${stickyCls}`}
              >
                {col.displayHeader}
              </th>
            );
          })}
        </tr>
      </thead>
      <tbody className="divide-y divide-slate-100 text-slate-800">
        {extracted.rows.length === 0 ? (
          <tr>
            <td
              colSpan={extracted.activeColumns.length}
              className="py-8 px-4 text-center text-slate-400"
            >
              {emptyMessage ||
                `Tidak ada data pada sheet "${extracted.sheetName}" untuk ditampilkan.`}
            </td>
          </tr>
        ) : (
          extracted.rows.map((row) => (
            <tr
              key={row.rowNum}
              className={
                row.isSummary
                  ? 'group bg-slate-100/90 font-extrabold text-slate-900 border-t-2 border-slate-300'
                  : 'group hover:bg-teal-50/40 transition-colors'
              }
            >
              {extracted.activeColumns.map((col, cIdx) => {
                const rawVal = row.cells[col.baseLetter];
                const strVal = String(rawVal ?? '').trim();
                const stickyCls =
                  cIdx === 0
                    ? row.isSummary
                      ? 'sticky left-0 z-10 bg-slate-100 border-r border-slate-200 sticky-col-shadow font-extrabold text-slate-900'
                      : 'sticky left-0 z-10 bg-white group-hover:bg-teal-50 border-r border-slate-200/80 sticky-col-shadow font-bold text-slate-900'
                    : '';

                if (col.isDate) {
                  return (
                    <td
                      key={col.baseLetter}
                      className={`py-3 px-3.5 text-center whitespace-nowrap ${stickyCls}`}
                    >
                      {row.isSummary ? (
                        strVal || '-'
                      ) : (
                        <TwoLineDateCell value={rawVal} />
                      )}
                    </td>
                  );
                }

                if (!strVal) {
                  return (
                    <td
                      key={col.baseLetter}
                      className={`py-3 px-3.5 sm:px-4 ${
                        col.isCurrency
                          ? 'text-right text-[15px] sm:text-base tabular-nums'
                          : col.isNumeric || col.isPercent
                          ? 'text-center text-[15px] sm:text-base tabular-nums'
                          : 'text-center'
                      } text-slate-300 whitespace-nowrap ${stickyCls}`}
                    >
                      -
                    </td>
                  );
                }

                if (col.isPercent) {
                  const rawHasSign = strVal.includes('%');
                  const parsed = parseNumericValue(rawVal);
                  const displayPct = Number.isFinite(parsed)
                    ? !rawHasSign && col.useRatioPercent
                      ? parsed * 100
                      : parsed
                    : NaN;
                  return (
                    <td
                      key={col.baseLetter}
                      className={`py-3 px-3.5 sm:px-4 text-center text-[15px] sm:text-base ${
                        row.isSummary ? 'font-extrabold' : 'font-bold'
                      } tabular-nums tracking-[-0.015em] whitespace-nowrap ${stickyCls}`}
                    >
                      {Number.isFinite(displayPct)
                        ? `${formatNumberID(displayPct, 2)}%`
                        : strVal}
                    </td>
                  );
                }

                if (col.isNumeric) {
                  const num = parseNumericValue(rawVal);
                  if (Number.isFinite(num)) {
                    return (
                      <td
                        key={col.baseLetter}
                        className={`py-3 px-3.5 sm:px-4 ${
                          col.isCurrency ? 'text-right' : 'text-center'
                        } text-[15px] sm:text-base ${
                          row.isSummary ? 'font-extrabold' : 'font-bold'
                        } tabular-nums tracking-[-0.015em] whitespace-nowrap ${stickyCls}`}
                      >
                        {col.isCurrency
                          ? formatRupiah(num)
                          : formatNumberID(num, Number.isInteger(num) ? 0 : 2)}
                      </td>
                    );
                  }
                }

                return (
                  <td
                    key={col.baseLetter}
                    className={`py-3 px-3.5 text-center whitespace-nowrap max-w-[280px] truncate ${stickyCls}`}
                    title={strVal}
                  >
                    {strVal}
                  </td>
                );
              })}
            </tr>
          ))
        )}
      </tbody>
    </table>
  );
}

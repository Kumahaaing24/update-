import { parseAndFormatDateParts } from '../utils/formatters';

interface TwoLineDateCellProps {
  value: unknown;
  fallbackWeekday?: unknown;
  align?: 'center' | 'left' | 'right';
  dayClassName?: string;
  dateClassName?: string;
  className?: string;
}

/**
 * Komponen terpusat untuk menampilkan Hari & Tanggal dalam 2 baris bertumpuk
 * di seluruh tabel mY Branch.
 * - Baris atas: Nama hari dalam Bahasa Indonesia (otomatis dihitung bila belum ada)
 * - Baris bawah: Tanggal lengkap singkat (contoh: 07 Des 2026)
 * - Jika kosong / tidak valid: menampilkan tanda "-"
 */
export function TwoLineDateCell({
  value,
  fallbackWeekday,
  align = 'center',
  dayClassName = 'text-teal-800',
  dateClassName = 'text-slate-600',
  className = '',
}: TwoLineDateCellProps) {
  const parts = parseAndFormatDateParts(value, fallbackWeekday);

  if (!parts) {
    return <span className="text-xs text-slate-400 font-mono">-</span>;
  }

  const alignClass =
    align === 'left'
      ? 'items-start text-left'
      : align === 'right'
      ? 'items-end text-right'
      : 'items-center text-center';

  return (
    <div
      className={`inline-flex flex-col leading-tight whitespace-nowrap ${alignClass} ${className}`}
    >
      <span className={`text-[11px] font-bold leading-tight ${dayClassName}`}>
        {parts.dayName}
      </span>
      <span
        className={`text-[11px] font-mono tabular-nums leading-tight mt-0.5 ${dateClassName}`}
      >
        {parts.dateLabel}
      </span>
    </div>
  );
}

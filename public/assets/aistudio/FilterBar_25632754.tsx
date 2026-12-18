import React from 'react';
import type { FilterState } from '../types/report';

interface FilterBarProps {
  filters: FilterState;
  onChange: (next: FilterState) => void;
  totalCount: number;
  filteredCount: number;
  actions?: React.ReactNode;
}

export const FilterBar: React.FC<FilterBarProps> = ({
  filters,
  onChange,
  totalCount,
  filteredCount,
  actions,
}) => {
  const hasActiveFilters = filters.status !== 'Semua';

  const resetFilters = () => {
    onChange({
      ...filters,
      search: '',
      namaStaf: 'Semua',
      noCenter: 'Semua',
      hariTanggal: 'Semua',
      status: 'Semua',
    });
  };

  return (
    <section
      aria-label="Filter Status dan Aksi Temuan"
      className="bg-white border border-slate-200 rounded-xl p-1.5 sm:px-3 sm:py-2 space-y-1.5 sm:space-y-0"
    >
      <div
        className={
          actions
            ? 'grid grid-cols-[minmax(0,1.05fr)_minmax(0,1fr)_minmax(0,1fr)] sm:flex sm:flex-wrap sm:items-center gap-1.5 sm:gap-2'
            : 'flex flex-wrap items-center gap-2'
        }
      >
        <div className={actions ? 'min-w-0 sm:w-44 md:w-48' : 'w-full sm:w-56'}>
          <label htmlFor="filter-status" className="sr-only">
            Filter Status
          </label>
          <select
            id="filter-status"
            aria-label="Filter Status"
            value={filters.status}
            onChange={(e) =>
              onChange({
                ...filters,
                status: e.target.value as FilterState['status'],
              })
            }
            className="w-full min-h-[32px] sm:min-h-[34px] px-1.5 sm:px-2.5 py-1 text-[11px] sm:text-xs font-medium bg-slate-50 border border-slate-200 rounded-lg text-slate-900 focus:bg-white focus:outline-none focus:border-teal-600 focus:ring-2 focus:ring-teal-600/15 transition-colors"
          >
            <option value="Semua">Semua Status</option>
            <option value="Naik PAR">Naik PAR</option>
            <option value="OS Berkurang">OS Berkurang</option>
            <option value="Turun PAR">Turun PAR</option>
          </select>
        </div>

        <div className="hidden sm:flex items-center gap-2 text-xs text-slate-500">
          <span className="whitespace-nowrap">
            <strong className="font-bold tabular-nums text-slate-900">{filteredCount}</strong>/
            <strong className="font-bold tabular-nums text-slate-700">{totalCount}</strong> temuan
          </span>
          {hasActiveFilters && (
            <button
              type="button"
              onClick={resetFilters}
              className="px-1.5 py-0.5 text-[11px] font-semibold text-teal-700 hover:bg-teal-50 rounded transition-colors whitespace-nowrap"
            >
              Reset
            </button>
          )}
        </div>

        {actions}
      </div>

      <div className="flex sm:hidden items-center justify-between gap-2 pt-1 border-t border-slate-100 text-[11px] text-slate-500">
        <span>
          <strong className="font-bold tabular-nums text-slate-900">{filteredCount}</strong>/
          <strong className="font-bold tabular-nums text-slate-700">{totalCount}</strong> temuan
        </span>

        {hasActiveFilters && (
          <button
            type="button"
            onClick={resetFilters}
            className="px-1.5 py-0.5 text-[11px] font-semibold text-teal-700 hover:bg-teal-50 rounded transition-colors whitespace-nowrap"
          >
            Reset
          </button>
        )}
      </div>
    </section>
  );
};


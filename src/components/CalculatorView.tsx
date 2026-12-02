import { useEffect, useMemo, useState } from 'react';
import { Eye, EyeOff, X } from 'lucide-react';
import { PRODUCTS, TENORS } from '../constants/loanMargins';
import type {
  LoanCategory,
  LoanProduct,
  MarginTables,
  TenorWeeks,
} from '../types/branch';
import {
  computeExcelRate,
  formatNumberID,
  formatRupiah,
  generateWeeklySchedule,
} from '../utils/formatters';

interface CalculatorViewProps {
  marginTables: MarginTables;
}

const CATEGORY_OPTIONS: { id: LoanCategory; label: string }[] = [
  { id: 'BIASA', label: 'Pinjaman Biasa' },
  { id: 'KHUSUS_SUDAH', label: 'Pinjaman Khusus — Sudah Lewat' },
  { id: 'KHUSUS_BELUM', label: 'Pinjaman Khusus — Belum Lewat' },
];

const PRODUCT_LABELS: Record<LoanProduct, string> = {
  'UMUM/MIKRO': 'Umum / Mikro',
  PENDIDIKAN: 'Pendidikan',
  SANITASI: 'Sanitasi',
  RENOVASI: 'Renovasi',
  ARTA: 'ARTA',
};

export function CalculatorView({ marginTables }: CalculatorViewProps) {
  const [category, setCategory] = useState<LoanCategory | null>(null);
  const [product, setProduct] = useState<LoanProduct | null>(null);
  const [tenor, setTenor] = useState<TenorWeeks | null>(null);
  const [principal, setPrincipal] = useState<number>(0);
  const [includeSw, setIncludeSw] = useState<boolean>(false);
  const [rundownVisible, setRundownVisible] = useState<boolean>(true);

  useEffect(() => {
    return () => {
      setCategory(null);
      setProduct(null);
      setTenor(null);
      setPrincipal(0);
      setIncludeSw(false);
    };
  }, []);

  const rounding = 100;
  const swRatePerMillion = 1000;

  const isTenorValidFor = (
    cat: LoanCategory | null,
    prod: LoanProduct | null,
    t: TenorWeeks | null
  ): boolean => {
    if (!cat || !prod || t === null) return false;
    const val = marginTables[cat]?.[prod]?.[t];
    return val !== null && val !== undefined && !Number.isNaN(val);
  };

  const handleCategoryChange = (nextCat: LoanCategory) => {
    setCategory(nextCat);
    if (product !== null && tenor !== null && !isTenorValidFor(nextCat, product, tenor)) {
      setTenor(null);
    }
  };

  const handleProductChange = (nextProd: LoanProduct) => {
    setProduct(nextProd);
    if (category !== null && tenor !== null && !isTenorValidFor(category, nextProd, tenor)) {
      setTenor(null);
    }
  };

  const handlePrincipalChange = (rawValue: string) => {
    const digits = rawValue.replace(/\D/g, '');
    setPrincipal(digits ? parseInt(digits, 10) : 0);
  };

  const hasCategoryAndProduct = category !== null && product !== null;
  const productMargins = hasCategoryAndProduct
    ? marginTables[category]?.[product] || {}
    : null;
  const rawOfficialPct =
    hasCategoryAndProduct && tenor !== null ? productMargins?.[tenor] : null;
  const isCalculationReady =
    hasCategoryAndProduct &&
    tenor !== null &&
    principal > 0 &&
    rawOfficialPct !== null &&
    rawOfficialPct !== undefined &&
    !Number.isNaN(rawOfficialPct);
  const officialPct = isCalculationReady ? (rawOfficialPct as number) : 0;

  const calculation = useMemo(() => {
    const swPerWeekRaw =
      principal > 0 ? Math.ceil(principal / 1000000) * swRatePerMillion : 0;

    if (!isCalculationReady || tenor === null) {
      return {
        totalMarginNominal: 0,
        roundedInstallment: 0,
        swPerWeekRaw,
        swPerWeekActive: 0,
        totalWeeklyPayment: 0,
        weeklyRate: 0,
        annualRate: 0,
        schedule: [],
        sumPokok: 0,
        sumMargin: 0,
        sumPM: 0,
        sumSW: 0,
        sumTotalBayar: 0,
      };
    }

    const marginDec = officialPct / 100;
    const totalMarginNominal = principal * marginDec;
    const rawInstallment =
      tenor > 0 ? (principal * (1 + marginDec)) / tenor : 0;
    const roundedInstallment =
      principal > 0 ? Math.floor(rawInstallment / rounding) * rounding : 0;

    const swPerWeekActive = includeSw ? swPerWeekRaw : 0;
    const totalWeeklyPayment = roundedInstallment + swPerWeekActive;

    const weeklyRate =
      principal > 0 && roundedInstallment > 0
        ? computeExcelRate(tenor, roundedInstallment, principal)
        : 0;
    const annualRate = weeklyRate * 52;

    const rundown = generateWeeklySchedule(
      principal,
      tenor,
      roundedInstallment,
      weeklyRate,
      swPerWeekActive
    );

    return {
      totalMarginNominal,
      roundedInstallment,
      swPerWeekRaw,
      swPerWeekActive,
      totalWeeklyPayment,
      weeklyRate,
      annualRate,
      ...rundown,
    };
  }, [isCalculationReady, principal, tenor, officialPct, includeSw]);

  return (
    <section className="animate-view space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
            Kalkulator Pinjaman
          </h1>
          <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
            Menghitung angsuran pinjaman
          </p>
        </div>
      </div>

      {/* 2-Column Split */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        {/* Kiri: Form Parameter Pinjaman */}
        <div className="lg:col-span-7 bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-5">
          {/* 1. Kategori Pinjaman */}
          <div>
            <label className="block text-xs sm:text-sm font-bold text-slate-800 mb-2">
              1. Kategori Pinjaman
            </label>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
              {CATEGORY_OPTIONS.map((opt) => {
                const active = category === opt.id;
                return (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => handleCategoryChange(opt.id)}
                    className={`py-2.5 px-3 rounded-xl text-xs transition-colors cursor-pointer min-h-[42px] ${
                      active
                        ? 'font-bold border-2 border-teal-700 bg-teal-50/70 text-teal-950'
                        : 'font-semibold border border-slate-200 bg-white text-slate-600 hover:border-slate-300'
                    }`}
                  >
                    {opt.label}
                  </button>
                );
              })}
            </div>
          </div>

          {/* 2. Nominal Pokok Pinjaman */}
          <div>
            <label
              htmlFor="calc-principal"
              className="block text-xs sm:text-sm font-bold text-slate-800 mb-2"
            >
              2. Nominal Pokok Pinjaman (Rupiah)
            </label>
            <div className="relative flex items-center">
              <span className="absolute left-4 text-base sm:text-lg font-extrabold text-slate-400">
                Rp
              </span>
              <input
                id="calc-principal"
                type="text"
                inputMode="numeric"
                value={principal > 0 ? principal.toLocaleString('id-ID') : ''}
                onChange={(e) => handlePrincipalChange(e.target.value)}
                placeholder="Masukkan nominal pokok pinjaman..."
                className="w-full pl-12 pr-11 py-3.5 rounded-xl border border-slate-300 focus:border-teal-700 focus:ring-2 focus:ring-teal-700/15 outline-none text-base sm:text-lg font-mono font-bold text-slate-900 placeholder:font-sans placeholder:font-normal placeholder:text-slate-400 transition-colors"
              />
              {principal > 0 && (
                <button
                  type="button"
                  onClick={() => setPrincipal(0)}
                  aria-label="Hapus nominal"
                  className="absolute right-3 p-2 text-slate-400 hover:text-slate-700 cursor-pointer"
                >
                  <X className="w-4 h-4" />
                </button>
              )}
            </div>
          </div>

          {/* 3. Jenis Pinjaman */}
          <div>
            <label className="block text-xs sm:text-sm font-bold text-slate-800 mb-2">
              3. Jenis Pinjaman
            </label>
            <div className="grid grid-cols-2 sm:grid-cols-5 gap-2">
              {PRODUCTS.map((prod) => {
                const active = product === prod;
                return (
                  <button
                    key={prod}
                    type="button"
                    onClick={() => handleProductChange(prod)}
                    className={`py-2.5 px-2.5 rounded-xl text-xs transition-colors whitespace-nowrap cursor-pointer min-h-[42px] ${
                      active
                        ? 'font-bold bg-[#0f5c63] text-white border border-[#0f5c63]'
                        : 'font-semibold bg-white text-slate-700 border border-slate-200 hover:border-slate-300'
                    }`}
                  >
                    {PRODUCT_LABELS[prod]}
                  </button>
                );
              })}
            </div>
          </div>

          {/* 4. Jangka Waktu (Minggu) */}
          <div>
            <label className="block text-xs sm:text-sm font-bold text-slate-800 mb-2">
              4. Jangka Waktu (Minggu)
            </label>
            <div className="grid grid-cols-4 sm:grid-cols-7 gap-2">
              {TENORS.map((t) => {
                const pct = productMargins ? productMargins[t] : undefined;
                const isAvailable =
                  !hasCategoryAndProduct ||
                  (pct !== null && pct !== undefined && !Number.isNaN(pct));
                const isSelected = tenor === t;

                if (!isAvailable) {
                  return (
                    <button
                      key={t}
                      type="button"
                      disabled
                      className="py-2.5 px-1.5 rounded-xl border border-slate-200 bg-slate-100 text-slate-400 cursor-not-allowed flex flex-col items-center justify-center min-h-[54px]"
                    >
                      <span className="text-xs font-bold font-mono">{t} Mgg</span>
                      <span className="text-[10px] mt-0.5">Tidak Ada</span>
                    </button>
                  );
                }

                return (
                  <button
                    key={t}
                    type="button"
                    onClick={() => setTenor(t)}
                    className={`py-2.5 px-1.5 rounded-xl flex flex-col items-center justify-center transition-colors cursor-pointer min-h-[54px] ${
                      isSelected
                        ? 'border-2 border-[#0f5c63] bg-[#0f5c63] text-white'
                        : 'border border-slate-200 bg-white hover:border-teal-700 text-slate-800'
                    }`}
                  >
                    <span className="text-xs font-bold font-mono">{t} Mgg</span>
                    {hasCategoryAndProduct &&
                    pct !== null &&
                    pct !== undefined &&
                    !Number.isNaN(pct) ? (
                      <span
                        className={`text-[11px] font-mono mt-0.5 ${
                          isSelected
                            ? 'text-cyan-100 font-semibold'
                            : 'text-slate-500'
                        }`}
                      >
                        {formatNumberID(pct, pct % 1 === 0 ? 0 : 2)}%
                      </span>
                    ) : (
                      <span
                        className={`text-[11px] font-mono mt-0.5 ${
                          isSelected ? 'text-cyan-100' : 'text-slate-400'
                        }`}
                      >
                        —
                      </span>
                    )}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Simpanan Wajib Checkbox */}
          <div className="pt-3 border-t border-slate-100">
            <label className="flex items-center justify-between gap-3 px-4 py-3 rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100/70 cursor-pointer select-none transition-colors">
              <span className="text-xs sm:text-sm font-bold text-slate-800">
                Sertakan Simpanan Wajib
                {principal > 0 && (
                  <>
                    {' '}
                    (
                    <span className="text-teal-700 font-mono font-bold">
                      {formatRupiah(calculation.swPerWeekRaw)}/mgg
                    </span>
                    )
                  </>
                )}
              </span>
              <input
                type="checkbox"
                checked={includeSw}
                onChange={(e) => setIncludeSw(e.target.checked)}
                className="w-5 h-5 accent-teal-700 rounded cursor-pointer"
              />
            </label>
          </div>
        </div>

        {/* Kanan: Kartu Hasil Simulasi */}
        <div className="lg:col-span-5 bg-white rounded-2xl overflow-hidden border border-slate-200/80">
          <div className="bg-[#0f5c63] p-5 sm:p-6 text-white">
            <div className="flex items-center justify-between text-xs text-cyan-200 font-medium">
              <span>
                Angsuran / Minggu{includeSw ? ' (+ Simpanan Wajib)' : ''}
              </span>
              <span className="font-bold text-white font-mono">
                {tenor !== null ? `Tenor ${tenor} Minggu` : 'Tenor belum dipilih'}
              </span>
            </div>
            <div className="text-3xl sm:text-4xl font-extrabold font-mono tabular-nums tracking-tight mt-2">
              {isCalculationReady
                ? formatRupiah(calculation.totalWeeklyPayment)
                : '—'}
            </div>
            {includeSw && isCalculationReady && (
              <div className="text-xs text-cyan-100/90 mt-2 font-mono tabular-nums">
                + Wajib SW
                {calculation.swPerWeekActive > 0
                  ? `: ${formatRupiah(calculation.swPerWeekActive)}`
                  : ''}
              </div>
            )}
          </div>

          <div className="p-5 sm:p-6 space-y-3 text-xs sm:text-sm">
            <div className="flex items-center justify-between py-1.5 border-b border-slate-100">
              <span className="text-slate-500">Pokok Pinjaman</span>
              <span className="font-bold font-mono tabular-nums text-slate-900">
                {principal > 0 ? formatRupiah(principal) : '—'}
              </span>
            </div>
            <div className="flex items-center justify-between py-1.5 border-b border-slate-100">
              <span className="text-slate-500">Margin Total (Tabel Resmi)</span>
              <span className="font-bold font-mono tabular-nums text-teal-700">
                {isCalculationReady
                  ? `${formatNumberID(officialPct, officialPct % 1 === 0 ? 0 : 2)}% (${formatRupiah(calculation.totalMarginNominal)})`
                  : '—'}
              </span>
            </div>
            <div className="flex items-center justify-between py-1.5 border-b border-slate-100">
              <span className="text-slate-500">Margin Efektif / Minggu (RATE)</span>
              <span className="font-bold font-mono tabular-nums text-slate-900">
                {isCalculationReady
                  ? `${formatNumberID(calculation.weeklyRate * 100, 4)}%`
                  : '—'}
              </span>
            </div>
            <div className="flex items-center justify-between py-1.5 border-b border-slate-100">
              <span className="text-slate-500">Margin Efektif / Tahun (× 52 mgg)</span>
              <span className="font-bold font-mono tabular-nums text-slate-900">
                {isCalculationReady
                  ? `${formatNumberID(calculation.annualRate * 100, 2)}%`
                  : '—'}
              </span>
            </div>
            <div className="flex items-center justify-between py-1.5 border-b border-slate-100">
              <span className="text-slate-500">SW / Minggu (ROUNDUP / 1 jt)</span>
              <span className="font-bold font-mono tabular-nums text-slate-900">
                {isCalculationReady
                  ? formatRupiah(calculation.swPerWeekActive)
                  : '—'}
              </span>
            </div>
            <div className="flex items-center justify-between py-1.5 border-b border-slate-100">
              <span className="text-slate-500">Total Margin Jadwal</span>
              <span className="font-bold font-mono tabular-nums text-slate-900">
                {isCalculationReady ? formatRupiah(calculation.sumMargin) : '—'}
              </span>
            </div>
            <div className="flex items-center justify-between pt-2">
              <span className="font-extrabold text-slate-900">
                Total Kewajiban Pokok + Margin
              </span>
              <span className="text-base font-extrabold font-mono tabular-nums text-slate-900">
                {isCalculationReady ? formatRupiah(calculation.sumPM) : '—'}
              </span>
            </div>
          </div>
        </div>
      </div>

      {/* Tabel Rundown Jadwal Mingguan */}
      <div className="bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/80 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-extrabold text-slate-900">
              Rundown Jadwal Angsuran Pokok &amp; Margin Tiap Minggu
            </h2>
          </div>
          <button
            type="button"
            onClick={() => setRundownVisible((v) => !v)}
            className="self-start sm:self-auto inline-flex items-center gap-2 text-xs font-bold px-3.5 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[40px]"
          >
            {rundownVisible ? (
              <>
                <EyeOff className="w-4 h-4" />
                <span>Sembunyikan Tabel</span>
              </>
            ) : (
              <>
                <Eye className="w-4 h-4" />
                <span>Tampilkan Tabel</span>
              </>
            )}
          </button>
        </div>

        {rundownVisible && (
          <div className="table-scroll-x rounded-xl border border-slate-200 max-h-[460px]">
            <table className="w-full min-w-[720px] text-left border-collapse text-xs">
              <thead className="bg-[#0f5c63] text-white sticky top-0 z-10">
                <tr>
                  <th className="py-3 px-3.5 font-bold">Mgg Ke-</th>
                  <th className="py-3 px-3.5 font-bold text-right">Saldo Awal Pokok</th>
                  <th className="py-3 px-3.5 font-bold text-right">Angsuran Pokok</th>
                  <th className="py-3 px-3.5 font-bold text-right">Angsuran Margin</th>
                  <th className="py-3 px-3.5 font-bold text-right">Pokok + Margin</th>
                  <th className="py-3 px-3.5 font-bold text-right">Simp. Wajib (SW)</th>
                  <th className="py-3 px-3.5 font-bold text-right">Total Bayar / Mgg</th>
                  <th className="py-3 px-3.5 font-bold text-right">Sisa Saldo Pokok</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-slate-700">
                {calculation.schedule.length === 0 ? (
                  <tr>
                    <td
                      colSpan={8}
                      className="py-10 text-center text-slate-400 text-sm"
                    >
                      Pilih kategori, isi nominal pokok pinjaman, pilih jenis pinjaman, dan jangka waktu untuk menampilkan rundown mingguan.
                    </td>
                  </tr>
                ) : (
                  calculation.schedule.map((row) => (
                    <tr
                      key={row.week}
                      className="hover:bg-teal-50/40 transition-colors"
                    >
                      <td className="py-2.5 px-3.5 font-mono font-bold text-slate-800">
                        {row.week}
                      </td>
                      <td className="py-2.5 px-3.5 text-right font-mono tabular-nums">
                        {formatRupiah(row.startBal, '')}
                      </td>
                      <td className="py-2.5 px-3.5 text-right font-semibold text-teal-700 font-mono tabular-nums">
                        {formatRupiah(row.pokokWeek, '')}
                      </td>
                      <td className="py-2.5 px-3.5 text-right text-amber-700 font-mono tabular-nums">
                        {formatRupiah(row.marginWeek, '')}
                      </td>
                      <td className="py-2.5 px-3.5 text-right font-bold text-slate-900 font-mono tabular-nums">
                        {formatRupiah(row.pmWeek, '')}
                      </td>
                      <td className="py-2.5 px-3.5 text-right text-slate-500 font-mono tabular-nums">
                        {formatRupiah(row.swPerWeek, '')}
                      </td>
                      <td className="py-2.5 px-3.5 text-right font-extrabold text-teal-950 font-mono tabular-nums">
                        {formatRupiah(row.totalWeek, '')}
                      </td>
                      <td className="py-2.5 px-3.5 text-right font-mono tabular-nums text-slate-600">
                        {formatRupiah(row.endBal, '')}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
              {calculation.schedule.length > 0 && (
                <tfoot className="bg-slate-100 font-extrabold text-slate-900 border-t-2 border-slate-300 sticky bottom-0">
                  <tr>
                    <td className="py-3 px-3.5">TOTAL</td>
                    <td className="py-3 px-3.5 text-right">—</td>
                    <td className="py-3 px-3.5 text-right font-mono tabular-nums">
                      {formatRupiah(calculation.sumPokok, '')}
                    </td>
                    <td className="py-3 px-3.5 text-right font-mono tabular-nums">
                      {formatRupiah(calculation.sumMargin, '')}
                    </td>
                    <td className="py-3 px-3.5 text-right font-mono tabular-nums">
                      {formatRupiah(calculation.sumPM, '')}
                    </td>
                    <td className="py-3 px-3.5 text-right font-mono tabular-nums">
                      {formatRupiah(calculation.sumSW, '')}
                    </td>
                    <td className="py-3 px-3.5 text-right font-mono tabular-nums text-teal-900">
                      {formatRupiah(calculation.sumTotalBayar, '')}
                    </td>
                    <td className="py-3 px-3.5 text-right font-mono tabular-nums">0</td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        )}
      </div>
    </section>
  );
}

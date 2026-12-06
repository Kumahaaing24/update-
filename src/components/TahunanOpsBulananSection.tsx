import { useMemo } from 'react';
import {
  AlertCircle,
  Building2,
  CreditCard,
  Layers,
  UserCheck,
  Users,
} from 'lucide-react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  Legend,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import type { GenericSheetRow } from '../types/branch';
import { isSummaryRow, matchesStaffFilter } from '../utils/excelParser';
import { formatNumberID, parseNumericValue } from '../utils/formatters';

interface TahunanOpsBulananSectionProps {
  splRows: GenericSheetRow[];
  staffFilterName?: string | null;
  staffFilterCandidates?: string[] | null;
}

// Pemetaan kolom sheet SPL (rentang kolom A=0 sampai AG=32, Baris 1 Header, Baris 2+ Data Staf)
const SPL_MAX_COL_COUNT = 33; // A (0) .. AG (32)

const SPL_COL = {
  nama: 0, // A - Dusun Name (Nama Staf Lapang)
  jumlahCenter: 1, // B - Jumlah Center
  jumlahMember: 3, // D - Jumlah Member
  clientMb: 4, // E - MB (Mikro Bisnis)
  clientPpd: 5, // F - PPD
  clientSan: 6, // G - SAN
  clientArta: 7, // H - ARTA
  clientPrr: 8, // I - PRR
  clientPertanian: 9, // J - Pertanian
  jumlahClient: 10, // K - Jumlah Client
  anggotaTidakBayar: 11, // L - Anggota Tidak Bayar
  rekPinjamanAktif: 27, // AB - Rek. Pinjaman Aktif
} as const;

function normalizeHeaderText(val: unknown): string {
  return String(val ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

function getSplCell(
  row: GenericSheetRow,
  colIndex: number,
  fallbackHeaders: string[]
): unknown {
  if (Array.isArray(row._cols) && colIndex < SPL_MAX_COL_COUNT) {
    const val = row._cols[colIndex];
    if (val !== undefined && val !== null && val !== '') {
      return val;
    }
    // Jika _cols ada namun sel kosong, tetap cek agar 0 tidak tertimpa header lain
    if (colIndex < row._cols.length) {
      return val ?? '';
    }
  }

  const normalizedFallbacks = fallbackHeaders.map((h) => normalizeHeaderText(h));
  for (const [k, v] of Object.entries(row)) {
    if (k.startsWith('_')) continue;
    const normKey = normalizeHeaderText(k);
    if (normalizedFallbacks.includes(normKey)) {
      return v;
    }
  }
  return '';
}

interface TahunanOpsStaffRow {
  key: string;
  nama: string;
  shortName: string;
  jumlahCenter: number;
  jumlahMember: number;
  jumlahClient: number;
  anggotaTidakBayar: number;
  rekPinjamanAktif: number;
  clientMb: number;
  clientPpd: number;
  clientSan: number;
  clientArta: number;
  clientPrr: number;
  clientPertanian: number;
}

interface ProductChartItem {
  code: string;
  name: string;
  fullLabel: string;
  jumlah: number;
  pct: number;
  color: string;
}

interface ActivityChartItem {
  name: string;
  fullLabel: string;
  jumlahMember: number;
  jumlahClient: number;
  rekPinjamanAktif: number;
  anggotaTidakBayar: number;
}

function isNonStaffLabel(val: unknown): boolean {
  const s = String(val || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (!s || s === '-' || isSummaryRow(s)) return true;
  if (
    s === 'NAMA' ||
    s === 'NAMA STAF' ||
    s === 'NAMA STAF LAPANG' ||
    s === 'NAMA OFFICER' ||
    s === 'OFFICER' ||
    s === 'OFFICER NAME' ||
    s === 'STAF' ||
    s === 'STAF LAPANG' ||
    s === 'DUSUN' ||
    s === 'DUSUN NAME' ||
    s === 'NAMA DUSUN' ||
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

function isTextHeaderCell(val: unknown): boolean {
  const s = String(val ?? '').trim();
  return Boolean(s && /[A-Za-z]{2,}/.test(s) && !/^Rp/i.test(s));
}

function toShortStaffLabel(name: string): string {
  const parts = name.trim().split(/\s+/);
  if (parts.length <= 1) return name.slice(0, 12);
  if (`${parts[0]} ${parts[1][0]}.`.length <= 14) {
    return `${parts[0]} ${parts[1][0]}.`;
  }
  return parts[0].slice(0, 12);
}

export function TahunanOpsBulananSection({
  splRows,
  staffFilterName = null,
  staffFilterCandidates = null,
}: TahunanOpsBulananSectionProps) {
  const activeStaffFilter =
    staffFilterCandidates && staffFilterCandidates.length > 0
      ? staffFilterCandidates
      : staffFilterName;
  const isStaffMode = Boolean(activeStaffFilter);

  const parsedRows = useMemo<TahunanOpsStaffRow[]>(() => {
    const out: TahunanOpsStaffRow[] = [];

    splRows.forEach((r, idx) => {
      const rawNama = String(
        getSplCell(r, SPL_COL.nama, ['DUSUN NAME', 'NAMA STAF', 'NAMA STAF LAPANG']) ??
          ''
      )
        .replace(/[\r\n]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();

      if (!rawNama || isNonStaffLabel(rawNama)) return;

      const rawMemberCell = getSplCell(r, SPL_COL.jumlahMember, ['JUMLAH MEMBER']);
      const rawClientCell = getSplCell(r, SPL_COL.jumlahClient, ['JUMLAH CLIENT']);
      const rawRekAktifCell = getSplCell(r, SPL_COL.rekPinjamanAktif, [
        'REK. PINJAMAN AKTIF',
        'REK PINJAMAN AKTIF',
        'REKENING PINJAMAN AKTIF',
      ]);

      if (
        isTextHeaderCell(rawMemberCell) ||
        isTextHeaderCell(rawClientCell) ||
        isTextHeaderCell(rawRekAktifCell)
      ) {
        return;
      }

      if (!matchesStaffFilter(rawNama, activeStaffFilter)) return;

      out.push({
        key: `${idx}_${rawNama}`,
        nama: rawNama,
        shortName: toShortStaffLabel(rawNama),
        jumlahCenter: parseNumericValue(
          getSplCell(r, SPL_COL.jumlahCenter, ['JUMLAH CENTER'])
        ),
        jumlahMember: parseNumericValue(rawMemberCell),
        jumlahClient: parseNumericValue(rawClientCell),
        anggotaTidakBayar: parseNumericValue(
          getSplCell(r, SPL_COL.anggotaTidakBayar, [
            'ANGGOTA TIDAK BAYAR',
            'TIDAK BAYAR',
          ])
        ),
        rekPinjamanAktif: parseNumericValue(rawRekAktifCell),
        clientMb: parseNumericValue(
          getSplCell(r, SPL_COL.clientMb, ['MB', 'MB (MIKRO BISNIS)', 'MIKRO BISNIS'])
        ),
        clientPpd: parseNumericValue(
          getSplCell(r, SPL_COL.clientPpd, ['PPD', 'CLIENT PPD'])
        ),
        clientSan: parseNumericValue(
          getSplCell(r, SPL_COL.clientSan, ['SAN', 'CLIENT SAN'])
        ),
        clientArta: parseNumericValue(
          getSplCell(r, SPL_COL.clientArta, ['ARTA', 'CLIENT ARTA'])
        ),
        clientPrr: parseNumericValue(
          getSplCell(r, SPL_COL.clientPrr, ['PRR', 'CLIENT PRR'])
        ),
        clientPertanian: parseNumericValue(
          getSplCell(r, SPL_COL.clientPertanian, ['PERTANIAN', 'CLIENT PERTANIAN'])
        ),
      });
    });

    return out;
  }, [splRows, activeStaffFilter]);

  const totals = useMemo(() => {
    return parsedRows.reduce(
      (acc, row) => ({
        jumlahCenter: acc.jumlahCenter + row.jumlahCenter,
        jumlahMember: acc.jumlahMember + row.jumlahMember,
        jumlahClient: acc.jumlahClient + row.jumlahClient,
        anggotaTidakBayar: acc.anggotaTidakBayar + row.anggotaTidakBayar,
        rekPinjamanAktif: acc.rekPinjamanAktif + row.rekPinjamanAktif,
        clientMb: acc.clientMb + row.clientMb,
        clientPpd: acc.clientPpd + row.clientPpd,
        clientSan: acc.clientSan + row.clientSan,
        clientArta: acc.clientArta + row.clientArta,
        clientPrr: acc.clientPrr + row.clientPrr,
        clientPertanian: acc.clientPertanian + row.clientPertanian,
      }),
      {
        jumlahCenter: 0,
        jumlahMember: 0,
        jumlahClient: 0,
        anggotaTidakBayar: 0,
        rekPinjamanAktif: 0,
        clientMb: 0,
        clientPpd: 0,
        clientSan: 0,
        clientArta: 0,
        clientPrr: 0,
        clientPertanian: 0,
      }
    );
  }, [parsedRows]);

  const productItems = useMemo<ProductChartItem[]>(() => {
    const rawItems = [
      {
        code: 'MB',
        name: 'MB',
        fullLabel: 'MB (Mikro Bisnis)',
        jumlah: totals.clientMb,
        color: '#0f5c63',
      },
      {
        code: 'PPD',
        name: 'PPD',
        fullLabel: 'Client PPD',
        jumlah: totals.clientPpd,
        color: '#0891b2',
      },
      {
        code: 'SAN',
        name: 'SAN',
        fullLabel: 'Client SAN',
        jumlah: totals.clientSan,
        color: '#0d9488',
      },
      {
        code: 'ARTA',
        name: 'ARTA',
        fullLabel: 'Client ARTA',
        jumlah: totals.clientArta,
        color: '#14b8a6',
      },
      {
        code: 'PRR',
        name: 'PRR',
        fullLabel: 'Client PRR',
        jumlah: totals.clientPrr,
        color: '#f59e0b',
      },
      {
        code: 'Pertanian',
        name: 'Pertanian',
        fullLabel: 'Client Pertanian',
        jumlah: totals.clientPertanian,
        color: '#10b981',
      },
    ];
    const sumProducts = rawItems.reduce((s, item) => s + item.jumlah, 0);
    return rawItems.map((item) => ({
      ...item,
      pct: sumProducts > 0 ? (item.jumlah / sumProducts) * 100 : 0,
    }));
  }, [totals]);

  const activityChartItems = useMemo<ActivityChartItem[]>(() => {
    if (isStaffMode) {
      return [
        {
          name: staffFilterName || parsedRows[0]?.nama || 'Profil Anda',
          fullLabel: parsedRows[0]?.nama || staffFilterName || 'Ringkasan Anda',
          jumlahMember: totals.jumlahMember,
          jumlahClient: totals.jumlahClient,
          rekPinjamanAktif: totals.rekPinjamanAktif,
          anggotaTidakBayar: totals.anggotaTidakBayar,
        },
      ];
    }
    return parsedRows.map((row) => ({
      name: row.shortName,
      fullLabel: row.nama,
      jumlahMember: row.jumlahMember,
      jumlahClient: row.jumlahClient,
      rekPinjamanAktif: row.rekPinjamanAktif,
      anggotaTidakBayar: row.anggotaTidakBayar,
    }));
  }, [isStaffMode, parsedRows, staffFilterName, totals]);

  const activityMinWidth = useMemo(() => {
    if (isStaffMode) return 320;
    return Math.max(460, activityChartItems.length * 84);
  }, [isStaffMode, activityChartItems.length]);

  const totalProdukClient = useMemo(
    () => productItems.reduce((s, item) => s + item.jumlah, 0),
    [productItems]
  );

  return (
    <div className="space-y-5 pt-2">
      {/* Header Bagian */}
      <div className="rounded-2xl bg-[#0f5c63] text-white p-5 sm:p-6 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div className="space-y-1">
          <div className="text-[11px] font-bold uppercase tracking-wider text-cyan-200">
            Ringkasan Operasional &amp; Produk Pinjaman
          </div>
          <h2 className="text-base sm:text-lg font-extrabold font-display tracking-tight">
            {isStaffMode
              ? `Keanggotaan & Sebaran Produk — ${staffFilterName}`
              : 'Keanggotaan & Sebaran Produk Cabang'}
          </h2>
          <p className="text-xs text-cyan-100/90">
            {isStaffMode
              ? 'Rekap jumlah center, member, klien aktif, dan rincian produk pinjaman milik Anda.'
              : `Akumulasi operasional & sebaran klien per produk dari ${parsedRows.length} staf lapang.`}
          </p>
        </div>

        <div className="inline-flex items-center gap-2 self-start sm:self-center px-3.5 py-2 rounded-xl bg-white/10 border border-white/15 text-xs font-bold shrink-0">
          <Layers className="w-4 h-4 text-cyan-200" />
          <span className="font-display tabular-nums">
            {isStaffMode ? 'Filter Pribadi' : `${formatNumberID(parsedRows.length)} Staf`}
          </span>
        </div>
      </div>

      {parsedRows.length === 0 ? (
        <div className="bg-white rounded-2xl p-6 border border-slate-200/80 text-center text-xs sm:text-sm text-slate-500">
          Belum ada data operasional pada rentang kolom A–AG dari sheet{' '}
          <strong>SPL</strong>. Unggah file laporan Excel lengkap untuk
          menampilkan ringkasan keanggotaan dan sebaran produk pinjaman.
        </div>
      ) : (
        <>
          {/* 1. Kartu Ringkasan Angka Operasional & Keanggotaan */}
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
            <div className="rounded-2xl bg-white p-4 border border-slate-200/80 flex flex-col justify-between gap-2">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-semibold text-slate-500">
                  Jumlah Center
                </span>
                <span className="w-8 h-8 rounded-lg bg-[#eaf6f7] text-[#0f5c63] flex items-center justify-center shrink-0">
                  <Building2 className="w-4 h-4" />
                </span>
              </div>
              <div className="text-2xl font-extrabold font-display tabular-nums text-[#0f5c63]">
                {formatNumberID(totals.jumlahCenter)}
              </div>
              <div className="text-[11px] text-slate-400">Total center aktif</div>
            </div>

            <div className="rounded-2xl bg-white p-4 border border-slate-200/80 flex flex-col justify-between gap-2">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-semibold text-slate-500">
                  Jumlah Member
                </span>
                <span className="w-8 h-8 rounded-lg bg-[#eaf6f7] text-[#0f5c63] flex items-center justify-center shrink-0">
                  <Users className="w-4 h-4" />
                </span>
              </div>
              <div className="text-2xl font-extrabold font-display tabular-nums text-[#0f5c63]">
                {formatNumberID(totals.jumlahMember)}
              </div>
              <div className="text-[11px] text-slate-400">
                Total anggota terdaftar
              </div>
            </div>

            <div className="rounded-2xl bg-white p-4 border border-slate-200/80 flex flex-col justify-between gap-2">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-semibold text-slate-500">
                  Jumlah Client
                </span>
                <span className="w-8 h-8 rounded-lg bg-cyan-50 text-[#0891b2] flex items-center justify-center shrink-0">
                  <UserCheck className="w-4 h-4" />
                </span>
              </div>
              <div className="text-2xl font-extrabold font-display tabular-nums text-[#0891b2]">
                {formatNumberID(totals.jumlahClient)}
              </div>
              <div className="text-[11px] text-slate-400">
                Klien peminjam aktif
              </div>
            </div>

            <div className="rounded-2xl bg-white p-4 border border-slate-200/80 flex flex-col justify-between gap-2">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-semibold text-slate-500">
                  Rek. Pinjaman Aktif
                </span>
                <span className="w-8 h-8 rounded-lg bg-emerald-50 text-emerald-700 flex items-center justify-center shrink-0">
                  <CreditCard className="w-4 h-4" />
                </span>
              </div>
              <div className="text-2xl font-extrabold font-display tabular-nums text-emerald-700">
                {formatNumberID(totals.rekPinjamanAktif)}
              </div>
              <div className="text-[11px] text-slate-400">
                Rekening berjalan
              </div>
            </div>

            <div className="col-span-2 sm:col-span-1 rounded-2xl bg-rose-50/75 p-4 border border-rose-200/90 flex flex-col justify-between gap-2">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-semibold text-rose-800">
                  Anggota Tidak Bayar
                </span>
                <span className="w-8 h-8 rounded-lg bg-rose-100 text-rose-600 flex items-center justify-center shrink-0">
                  <AlertCircle className="w-4 h-4" />
                </span>
              </div>
              <div className="text-2xl font-extrabold font-display tabular-nums text-rose-600">
                {formatNumberID(totals.anggotaTidakBayar)}
              </div>
              <div className="text-[11px] text-rose-700/80">
                Tidak bergerak / tidak bayar
              </div>
            </div>
          </div>

          {/* 2. Rincian Client per Jenis Pinjaman (Grid Mini) */}
          <div className="bg-white rounded-2xl p-4 sm:p-5 border border-slate-200/80 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h3 className="text-xs sm:text-sm font-extrabold font-display text-slate-900">
                Rincian Client per Jenis Pinjaman
              </h3>
              <span className="text-[11px] font-bold text-[#0f5c63] font-display tabular-nums">
                Total Produk: {formatNumberID(totalProdukClient)} Client
              </span>
            </div>

            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5">
              {productItems.map((prod) => (
                <div
                  key={prod.code}
                  className="rounded-xl bg-[#f4f8f9] border border-teal-900/10 px-3.5 py-3 flex flex-col justify-between gap-1"
                >
                  <div className="flex items-center justify-between gap-1.5">
                    <span className="text-[11px] font-bold text-slate-600 truncate">
                      {prod.code === 'MB' ? 'MB (Mikro Bisnis)' : prod.code}
                    </span>
                    <span
                      className="w-2 h-2 rounded-full shrink-0"
                      style={{ backgroundColor: prod.color }}
                    />
                  </div>
                  <div className="text-lg sm:text-xl font-extrabold font-display tabular-nums text-[#0f5c63]">
                    {formatNumberID(prod.jumlah)}
                  </div>
                  <div className="text-[10px] font-semibold text-slate-500 font-display tabular-nums">
                    {formatNumberID(prod.pct, 1)}% dari klien produk
                  </div>
                </div>
              ))}
            </div>
          </div>

          {/* 3. Dua Grafik Interaktif */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
            {/* Grafik 1: Komposisi Klien Pinjaman (Horizontal Bar Chart) */}
            <div className="bg-white rounded-2xl p-5 border border-slate-200/80 space-y-3">
              <div>
                <h3 className="text-sm sm:text-base font-extrabold font-display text-slate-900">
                  Komposisi Klien Pinjaman
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Perbandingan jumlah klien tiap produk pinjaman (MB, PPD, SAN,
                  ARTA, PRR, Pertanian)
                </p>
              </div>

              <div className="h-[260px] w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart
                    data={productItems}
                    layout="vertical"
                    margin={{ top: 8, right: 20, left: 4, bottom: 8 }}
                  >
                    <CartesianGrid
                      strokeDasharray="3 3"
                      horizontal={false}
                      stroke="#e2e8f0"
                    />
                    <XAxis
                      type="number"
                      tickFormatter={(v: number) => formatNumberID(v)}
                      tick={{
                        fontSize: 11,
                        fill: '#64748b',
                        fontFamily: 'Plus Jakarta Sans',
                      }}
                      axisLine={false}
                      tickLine={false}
                    />
                    <YAxis
                      type="category"
                      dataKey="name"
                      width={74}
                      tick={{
                        fontSize: 11,
                        fill: '#0f172a',
                        fontWeight: 700,
                        fontFamily: 'Plus Jakarta Sans',
                      }}
                      axisLine={{ stroke: '#cbd5e1' }}
                      tickLine={false}
                    />
                    <Tooltip
                      cursor={{ fill: '#f1f5f9', opacity: 0.7 }}
                      content={({ active, payload }) => {
                        if (!active || !payload || payload.length === 0) {
                          return null;
                        }
                        const datum = payload[0]?.payload as
                          | ProductChartItem
                          | undefined;
                        if (!datum) return null;

                        return (
                          <div className="rounded-xl bg-white border border-slate-200 shadow-lg p-3 text-xs space-y-1 min-w-[185px]">
                            <div className="font-extrabold font-display text-[#0f5c63] border-b border-slate-100 pb-1">
                              {datum.fullLabel}
                            </div>
                            <div className="flex items-center justify-between gap-4">
                              <span className="text-slate-600 font-medium">
                                Jumlah Klien:
                              </span>
                              <span className="font-extrabold font-display tabular-nums text-slate-900">
                                {formatNumberID(datum.jumlah)}
                              </span>
                            </div>
                            <div className="flex items-center justify-between gap-4">
                              <span className="text-slate-600 font-medium">
                                Proporsi:
                              </span>
                              <span className="font-bold font-display tabular-nums text-[#0891b2]">
                                {formatNumberID(datum.pct, 1)}%
                              </span>
                            </div>
                          </div>
                        );
                      }}
                    />
                    <Bar
                      dataKey="jumlah"
                      name="Jumlah Klien"
                      radius={[0, 6, 6, 0]}
                      maxBarSize={24}
                    >
                      {productItems.map((item) => (
                        <Cell key={item.code} fill={item.color} />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Grafik 2: Perbandingan Keanggotaan & Aktivitas (Grouped Bar Chart) */}
            <div className="bg-white rounded-2xl p-5 border border-slate-200/80 space-y-3">
              <div>
                <h3 className="text-sm sm:text-base font-extrabold font-display text-slate-900">
                  Perbandingan Keanggotaan &amp; Aktivitas
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  {isStaffMode
                    ? 'Ringkasan Member, Client, Rek. Pinjaman Aktif, dan Anggota Tidak Bayar Anda'
                    : 'Perbandingan Member, Client, Rek. Pinjaman Aktif, dan Anggota Tidak Bayar antar staf'}
                </p>
              </div>

              <div className="table-scroll-x pb-1">
                <div style={{ minWidth: activityMinWidth }} className="h-[260px]">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart
                      data={activityChartItems}
                      margin={{ top: 8, right: 12, left: 0, bottom: 8 }}
                    >
                      <CartesianGrid
                        strokeDasharray="3 3"
                        vertical={false}
                        stroke="#e2e8f0"
                      />
                      <XAxis
                        dataKey="name"
                        tick={{
                          fontSize: 11,
                          fill: '#334155',
                          fontWeight: 600,
                          fontFamily: 'Plus Jakarta Sans',
                        }}
                        axisLine={{ stroke: '#cbd5e1' }}
                        tickLine={false}
                        interval={0}
                      />
                      <YAxis
                        width={52}
                        tickFormatter={(v: number) => formatNumberID(v)}
                        tick={{
                          fontSize: 11,
                          fill: '#64748b',
                          fontFamily: 'Plus Jakarta Sans',
                        }}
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
                            | ActivityChartItem
                            | undefined;
                          if (!datum) return null;

                          return (
                            <div className="rounded-xl bg-white border border-slate-200 shadow-lg p-3 text-xs space-y-1.5 min-w-[215px]">
                              <div className="font-extrabold font-display text-slate-900 border-b border-slate-100 pb-1">
                                {datum.fullLabel}
                              </div>
                              <div className="flex items-center justify-between gap-3">
                                <span className="text-slate-600">
                                  Jumlah Member:
                                </span>
                                <span className="font-extrabold font-display tabular-nums text-[#0f5c63]">
                                  {formatNumberID(datum.jumlahMember)}
                                </span>
                              </div>
                              <div className="flex items-center justify-between gap-3">
                                <span className="text-slate-600">
                                  Jumlah Client:
                                </span>
                                <span className="font-extrabold font-display tabular-nums text-[#0891b2]">
                                  {formatNumberID(datum.jumlahClient)}
                                </span>
                              </div>
                              <div className="flex items-center justify-between gap-3">
                                <span className="text-slate-600">
                                  Rek. Pinjaman Aktif:
                                </span>
                                <span className="font-extrabold font-display tabular-nums text-emerald-700">
                                  {formatNumberID(datum.rekPinjamanAktif)}
                                </span>
                              </div>
                              <div className="flex items-center justify-between gap-3">
                                <span className="text-rose-700">
                                  Anggota Tidak Bayar:
                                </span>
                                <span className="font-extrabold font-display tabular-nums text-rose-600">
                                  {formatNumberID(datum.anggotaTidakBayar)}
                                </span>
                              </div>
                            </div>
                          );
                        }}
                      />
                      <Legend
                        wrapperStyle={{
                          fontSize: '11px',
                          paddingTop: '6px',
                          fontFamily: 'Inter, sans-serif',
                        }}
                      />
                      <Bar
                        dataKey="jumlahMember"
                        name="Member"
                        fill="#0f5c63"
                        radius={[4, 4, 0, 0]}
                        maxBarSize={22}
                      />
                      <Bar
                        dataKey="jumlahClient"
                        name="Client"
                        fill="#0891b2"
                        radius={[4, 4, 0, 0]}
                        maxBarSize={22}
                      />
                      <Bar
                        dataKey="rekPinjamanAktif"
                        name="Rek. Aktif"
                        fill="#10b981"
                        radius={[4, 4, 0, 0]}
                        maxBarSize={22}
                      />
                      <Bar
                        dataKey="anggotaTidakBayar"
                        name="Tidak Bayar"
                        fill="#fb7185"
                        radius={[4, 4, 0, 0]}
                        maxBarSize={22}
                      />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>
            </div>
          </div>
        </>
      )}
    </div>
  );
}

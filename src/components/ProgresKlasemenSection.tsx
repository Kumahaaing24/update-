import {
  Fragment,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import {
  ArrowDownRight,
  ArrowUpRight,
  Award,
  ChevronDown,
  ChevronUp,
  Crown,
  Flame,
  Medal,
  Search,
  ShieldAlert,
  ShieldCheck,
  Target,
  TrendingDown,
  TrendingUp,
  Trophy,
  UserCheck,
  Users,
  X,
} from 'lucide-react';
import { REKAP_COL_MAP } from '../constants/loanMargins';
import type {
  ExcelSheetsMap,
  RekapSheetConfig,
  UserProfile,
} from '../types/branch';
import {
  createGlobalStaffSessionFilter,
  DEFAULT_REKAP_SHEET_CONFIG,
  extractRekapSheetData,
  getRekapCell,
  getRekapCellByCol,
  getSheetRowsCaseInsensitive,
  isSummaryRow,
  sanitizeRekapSheetConfig,
} from '../utils/excelParser';
import {
  formatNumberID,
  formatRupiah,
  parseNumericValue,
} from '../utils/formatters';

export type KlasemenMetricFilter =
  | 'GABUNGAN'
  | 'POIN'
  | 'DELINKUENSI'
  | 'NET_ANGGOTA';

export type KlasemenStatusTier =
  | 'Unggul'
  | 'Stabil'
  | 'Aktif'
  | 'Pantau'
  | 'Fokus';

interface KlasemenStaffEntry {
  id: string;
  nama: string;
  poin: number;
  delinkuensi: number;
  netAnggota: number;
  osPokokTpk: number;
  parSelesai: number;
  parPct: number;
  monitoringCount: number;
  poinScore: number;
  delinkuensiScore: number;
  netAnggotaScore: number;
  gabunganScore: number;
  status: KlasemenStatusTier;
  rankGabungan: number;
  rankPoin: number;
  rankDelinkuensi: number;
  rankNetAnggota: number;
  isCurrentUser: boolean;
}

interface ProgresKlasemenSectionProps {
  sheets: ExcelSheetsMap;
  profile: UserProfile;
  bulananConfig?: Partial<RekapSheetConfig> | null;
}

const FILTER_TABS: {
  id: KlasemenMetricFilter;
  label: string;
  shortLabel: string;
  description: string;
}[] = [
  {
    id: 'GABUNGAN',
    label: 'Gabungan',
    shortLabel: 'Gabungan',
    description: 'Peringkat komposit Poin (40%), Delinquency (35%), & Net Anggota (25%)',
  },
  {
    id: 'POIN',
    label: 'Poin',
    shortLabel: 'Poin',
    description: 'Urutan berdasarkan akumulasi poin kinerja tertinggi',
  },
  {
    id: 'DELINKUENSI',
    label: 'Delinquency',
    shortLabel: 'Delinquency',
    description: 'Penurunan PAR (nilai negatif) menempati peringkat terbaik',
  },
  {
    id: 'NET_ANGGOTA',
    label: 'Net Anggota',
    shortLabel: 'Net Agt',
    description: 'Urutan berdasarkan pertumbuhan bersih anggota tertinggi',
  },
];

const STATUS_ORDER: KlasemenStatusTier[] = [
  'Unggul',
  'Stabil',
  'Aktif',
  'Pantau',
  'Fokus',
];

function getStatusBadgeStyle(status: KlasemenStatusTier): {
  badgeClass: string;
  dotClass: string;
  icon: typeof ShieldCheck;
  hint: string;
} {
  switch (status) {
    case 'Unggul':
      return {
        badgeClass: 'bg-emerald-50 text-emerald-800 border-emerald-200/90',
        dotClass: 'bg-emerald-500',
        icon: Crown,
        hint: 'Performa terbaik & seimbang di semua indikator',
      };
    case 'Stabil':
      return {
        badgeClass: 'bg-teal-50 text-[#0f5c63] border-teal-200/90',
        dotClass: 'bg-teal-600',
        icon: ShieldCheck,
        hint: 'Capaian solid dengan delinquency terjaga',
      };
    case 'Aktif':
      return {
        badgeClass: 'bg-sky-50 text-sky-800 border-sky-200/90',
        dotClass: 'bg-sky-500',
        icon: Flame,
        hint: 'Kontribusi aktif, dorong percepatan ke zona Stabil',
      };
    case 'Pantau':
      return {
        badgeClass: 'bg-amber-50 text-amber-800 border-amber-200/90',
        dotClass: 'bg-amber-500',
        icon: Target,
        hint: 'Perlu pemantauan rutin pada PAR & pertumbuhan',
      };
    case 'Fokus':
      return {
        badgeClass: 'bg-rose-50 text-rose-800 border-rose-200/90',
        dotClass: 'bg-rose-500',
        icon: ShieldAlert,
        hint: 'Prioritas pendampingan & penurunan PAR segera',
      };
  }
}

function formatCompactRp(value: number): string {
  const sign = value > 0 ? '+' : value < 0 ? '-' : '';
  const abs = Math.abs(value);
  if (abs >= 1_000_000_000) {
    return `${sign}Rp ${(abs / 1_000_000_000).toFixed(2).replace('.', ',')} M`;
  }
  if (abs >= 1_000_000) {
    return `${sign}Rp ${(abs / 1_000_000).toFixed(1).replace('.', ',')} Jt`;
  }
  if (abs >= 1_000) {
    return `${sign}Rp ${(abs / 1_000).toFixed(0)} Rb`;
  }
  return `${sign}Rp ${formatNumberID(abs)}`;
}

function formatSignedRp(value: number): string {
  if (value > 0) return `+${formatRupiah(value)}`;
  if (value < 0) return `-${formatRupiah(Math.abs(value))}`;
  return 'Rp 0';
}

function formatSignedAgt(value: number): string {
  if (value > 0) return `+${formatNumberID(value)} Agt`;
  if (value < 0) return `-${formatNumberID(Math.abs(value))} Agt`;
  return '0 Agt';
}

function getInitials(name: string): string {
  const parts = String(name || '')
    .trim()
    .split(/\s+/)
    .filter(Boolean);
  if (parts.length === 0) return 'ST';
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return `${parts[0][0]}${parts[1][0]}`.toUpperCase();
}

function getStaffInsight(entry: KlasemenStaffEntry): string {
  if (entry.delinkuensi > 0 && entry.netAnggota < 0) {
    return 'Fokus utama: tekan kenaikan PAR dan kejar penambahan anggota baru.';
  }
  if (entry.delinkuensi > 0) {
    return 'Delinquency naik — prioritaskan penagihan agar saldo PAR kembali turun.';
  }
  if (entry.netAnggota < 0) {
    return 'PAR sudah terjaga; dorong rekrutmen agar Net Anggota kembali positif.';
  }
  if (entry.status === 'Unggul') {
    return 'Kinerja unggul di Poin, PAR terjaga, dan pertumbuhan anggota positif.';
  }
  if (entry.status === 'Stabil') {
    return 'Tren sehat & stabil — tambah poin dan net anggota untuk menembus posisi teratas.';
  }
  return 'Pertahankan ritme penagihan & tingkatkan capaian poin bulanan.';
}

function getActiveRank(
  entry: KlasemenStaffEntry,
  metric: KlasemenMetricFilter
): number {
  switch (metric) {
    case 'POIN':
      return entry.rankPoin;
    case 'DELINKUENSI':
      return entry.rankDelinkuensi;
    case 'NET_ANGGOTA':
      return entry.rankNetAnggota;
    case 'GABUNGAN':
    default:
      return entry.rankGabungan;
  }
}

function sortEntriesByMetric(
  entries: KlasemenStaffEntry[],
  metric: KlasemenMetricFilter
): KlasemenStaffEntry[] {
  return [...entries].sort((a, b) => {
    if (metric === 'POIN') {
      if (b.poin !== a.poin) return b.poin - a.poin;
      if (b.gabunganScore !== a.gabunganScore) {
        return b.gabunganScore - a.gabunganScore;
      }
      return a.nama.localeCompare(b.nama, 'id');
    }
    if (metric === 'DELINKUENSI') {
      if (a.delinkuensi !== b.delinkuensi) return a.delinkuensi - b.delinkuensi;
      if (b.gabunganScore !== a.gabunganScore) {
        return b.gabunganScore - a.gabunganScore;
      }
      return a.nama.localeCompare(b.nama, 'id');
    }
    if (metric === 'NET_ANGGOTA') {
      if (b.netAnggota !== a.netAnggota) return b.netAnggota - a.netAnggota;
      if (b.gabunganScore !== a.gabunganScore) {
        return b.gabunganScore - a.gabunganScore;
      }
      return a.nama.localeCompare(b.nama, 'id');
    }
    if (b.gabunganScore !== a.gabunganScore) {
      return b.gabunganScore - a.gabunganScore;
    }
    if (b.poin !== a.poin) return b.poin - a.poin;
    if (a.delinkuensi !== b.delinkuensi) return a.delinkuensi - b.delinkuensi;
    if (b.netAnggota !== a.netAnggota) return b.netAnggota - a.netAnggota;
    return a.nama.localeCompare(b.nama, 'id');
  });
}

function classifyStatus(
  gabunganScore: number,
  delinkuensi: number,
  netAnggota: number,
  rankGabungan: number,
  totalCount: number
): KlasemenStatusTier {
  const topCutoff = Math.max(1, Math.ceil(totalCount * 0.22));
  if (
    (gabunganScore >= 74 && delinkuensi <= 0) ||
    (rankGabungan <= topCutoff && gabunganScore >= 68 && delinkuensi <= 0)
  ) {
    return 'Unggul';
  }
  if (gabunganScore >= 58 && delinkuensi <= 0) {
    return 'Stabil';
  }
  if (gabunganScore >= 46 && (delinkuensi <= 0 || netAnggota > 0)) {
    return 'Aktif';
  }
  if (gabunganScore >= 30) {
    return 'Pantau';
  }
  return 'Fokus';
}

export function ProgresKlasemenSection({
  sheets,
  profile,
  bulananConfig,
}: ProgresKlasemenSectionProps) {
  const [activeFilter, setActiveFilter] =
    useState<KlasemenMetricFilter>('GABUNGAN');
  const [statusFilter, setStatusFilter] = useState<'ALL' | KlasemenStatusTier>(
    'ALL'
  );
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [expandedStaffId, setExpandedStaffId] = useState<string | null>(null);

  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile),
    [profile]
  );
  const isStaffRestricted = sessionFilter.isStaffRestricted;

  const effectiveBulananConfig = useMemo(
    () => sanitizeRekapSheetConfig(bulananConfig),
    [bulananConfig]
  );

  // Extract & score all branch staff from sheet BULANAN (Ringkasan Capaian source)
  const allScoredEntries = useMemo<KlasemenStaffEntry[]>(() => {
    const rawRows = getSheetRowsCaseInsensitive(sheets, 'BULANAN');
    const { dataRows } = extractRekapSheetData(
      rawRows,
      'BULANAN',
      effectiveBulananConfig
    );

    const parsed = dataRows
      .map((r, idx) => {
        const nama = String(
          getRekapCellByCol(
            r,
            effectiveBulananConfig.namaStaf,
            DEFAULT_REKAP_SHEET_CONFIG.namaStaf
          ) ?? ''
        )
          .replace(/\s+/g, ' ')
          .trim();

        if (!nama || isSummaryRow(nama)) return null;

        const poin = parseNumericValue(
          getRekapCellByCol(
            r,
            effectiveBulananConfig.totalPoin,
            DEFAULT_REKAP_SHEET_CONFIG.totalPoin
          )
        );
        const delinkuensi = parseNumericValue(
          getRekapCellByCol(
            r,
            effectiveBulananConfig.osPerubahan,
            DEFAULT_REKAP_SHEET_CONFIG.osPerubahan
          )
        );
        const netAnggota = parseNumericValue(
          getRekapCellByCol(
            r,
            effectiveBulananConfig.netAnggota,
            DEFAULT_REKAP_SHEET_CONFIG.netAnggota
          )
        );
        const osPokokTpk = parseNumericValue(
          getRekapCellByCol(
            r,
            effectiveBulananConfig.osPokokTpk,
            DEFAULT_REKAP_SHEET_CONFIG.osPokokTpk
          )
        );
        const parSelesai = parseNumericValue(
          getRekapCellByCol(
            r,
            effectiveBulananConfig.parSelesai,
            DEFAULT_REKAP_SHEET_CONFIG.parSelesai
          )
        );
        const rawParPct = parseNumericValue(
          getRekapCell(r, REKAP_COL_MAP.pctOsPar)
        );
        const parPct =
          rawParPct > 0 && rawParPct <= 1 ? rawParPct * 100 : rawParPct;
        const monitoringCount = parseNumericValue(
          getRekapCell(r, REKAP_COL_MAP.jumlahMonitoring)
        );

        const isCurrentUser = isStaffRestricted
          ? sessionFilter.matches(nama)
          : false;

        return {
          id: `${idx}_${nama.toUpperCase()}`,
          nama,
          poin,
          delinkuensi,
          netAnggota,
          osPokokTpk,
          parSelesai,
          parPct,
          monitoringCount,
          isCurrentUser,
        };
      })
      .filter((item): item is NonNullable<typeof item> => item !== null);

    if (parsed.length === 0) return [];

    const minPoin = Math.min(...parsed.map((p) => p.poin));
    const maxPoin = Math.max(...parsed.map((p) => p.poin));
    const minDel = Math.min(...parsed.map((p) => p.delinkuensi));
    const maxDel = Math.max(...parsed.map((p) => p.delinkuensi));
    const minNet = Math.min(...parsed.map((p) => p.netAnggota));
    const maxNet = Math.max(...parsed.map((p) => p.netAnggota));

    const withScores: KlasemenStaffEntry[] = parsed.map((item) => {
      const poinScore =
        maxPoin === minPoin
          ? item.poin > 0
            ? 85
            : 50
          : ((item.poin - minPoin) / (maxPoin - minPoin)) * 100;

      // Delinkuensi: nilai negatif (PAR turun) lebih baik; nilai positif (PAR naik) perlu perhatian
      const delinkuensiScore =
        maxDel === minDel
          ? item.delinkuensi <= 0
            ? 85
            : 35
          : ((maxDel - item.delinkuensi) / (maxDel - minDel)) * 100;

      const netAnggotaScore =
        maxNet === minNet
          ? item.netAnggota > 0
            ? 85
            : item.netAnggota === 0
            ? 55
            : 30
          : ((item.netAnggota - minNet) / (maxNet - minNet)) * 100;

      const gabunganScore = Number(
        (
          poinScore * 0.4 +
          delinkuensiScore * 0.35 +
          netAnggotaScore * 0.25
        ).toFixed(1)
      );

      return {
        ...item,
        poinScore: Math.round(poinScore),
        delinkuensiScore: Math.round(delinkuensiScore),
        netAnggotaScore: Math.round(netAnggotaScore),
        gabunganScore,
        status: 'Aktif',
        rankGabungan: 1,
        rankPoin: 1,
        rankDelinkuensi: 1,
        rankNetAnggota: 1,
      };
    });

    // Assign exact ranks for each of the 4 dimensions
    const byGabungan = sortEntriesByMetric(withScores, 'GABUNGAN');
    byGabungan.forEach((item, idx) => {
      item.rankGabungan = idx + 1;
    });

    const byPoin = sortEntriesByMetric(withScores, 'POIN');
    byPoin.forEach((item, idx) => {
      item.rankPoin = idx + 1;
    });

    const byDelinkuensi = sortEntriesByMetric(withScores, 'DELINKUENSI');
    byDelinkuensi.forEach((item, idx) => {
      item.rankDelinkuensi = idx + 1;
    });

    const byNetAnggota = sortEntriesByMetric(withScores, 'NET_ANGGOTA');
    byNetAnggota.forEach((item, idx) => {
      item.rankNetAnggota = idx + 1;
    });

    byGabungan.forEach((item) => {
      item.status = classifyStatus(
        item.gabunganScore,
        item.delinkuensi,
        item.netAnggota,
        item.rankGabungan,
        byGabungan.length
      );
    });

    return byGabungan;
  }, [sheets, effectiveBulananConfig, isStaffRestricted, sessionFilter]);

  const sortedAll = useMemo(
    () => sortEntriesByMetric(allScoredEntries, activeFilter),
    [allScoredEntries, activeFilter]
  );

  const visibleTableRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return sortedAll.filter((item) => {
      if (statusFilter !== 'ALL' && item.status !== statusFilter) return false;
      if (q && !item.nama.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [sortedAll, statusFilter, searchQuery]);

  const statusCounts = useMemo(() => {
    const counts: Record<KlasemenStatusTier, number> = {
      Unggul: 0,
      Stabil: 0,
      Aktif: 0,
      Pantau: 0,
      Fokus: 0,
    };
    allScoredEntries.forEach((e) => {
      counts[e.status] += 1;
    });
    return counts;
  }, [allScoredEntries]);

  const branchTotals = useMemo(() => {
    const totalPoin = allScoredEntries.reduce((s, r) => s + r.poin, 0);
    const totalDelinkuensi = allScoredEntries.reduce(
      (s, r) => s + r.delinkuensi,
      0
    );
    const totalNetAnggota = allScoredEntries.reduce(
      (s, r) => s + r.netAnggota,
      0
    );
    const avgScore =
      allScoredEntries.length > 0
        ? Number(
            (
              allScoredEntries.reduce((s, r) => s + r.gabunganScore, 0) /
              allScoredEntries.length
            ).toFixed(1)
          )
        : 0;
    return {
      totalPoin,
      totalDelinkuensi,
      totalNetAnggota,
      avgScore,
    };
  }, [allScoredEntries]);

  // Smooth FLIP row reordering animation when switching activeFilter (compositor transform only)
  const rowRefs = useRef<Record<string, HTMLTableRowElement | null>>({});
  const prevTopsRef = useRef<Record<string, number>>({});

  useLayoutEffect(() => {
    if (isStaffRestricted) return;
    const prefersReduced =
      typeof window !== 'undefined' &&
      window.matchMedia &&
      window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (prefersReduced) return;

    const nextTops: Record<string, number> = {};
    visibleTableRows.forEach((row) => {
      const el = rowRefs.current[row.id];
      if (!el) return;
      const rect = el.getBoundingClientRect();
      nextTops[row.id] = rect.top;
      const prevTop = prevTopsRef.current[row.id];
      if (prevTop !== undefined) {
        const deltaY = prevTop - rect.top;
        if (Math.abs(deltaY) > 1 && Math.abs(deltaY) < 900) {
          el.style.transition = 'none';
          el.style.transform = `translateY(${deltaY}px)`;
          requestAnimationFrame(() => {
            el.style.transition =
              'transform 340ms cubic-bezier(0.16, 1, 0.3, 1)';
            el.style.transform = 'translateY(0)';
          });
        }
      }
    });
    prevTopsRef.current = nextTops;
  }, [visibleTableRows, activeFilter, isStaffRestricted]);

  // Reset expanded row if filtered out
  useEffect(() => {
    if (
      expandedStaffId &&
      !visibleTableRows.some((r) => r.id === expandedStaffId)
    ) {
      setExpandedStaffId(null);
    }
  }, [expandedStaffId, visibleTableRows]);

  const activeFilterMeta =
    FILTER_TABS.find((t) => t.id === activeFilter) || FILTER_TABS[0];

  // Empty state when no BULANAN data uploaded yet
  if (allScoredEntries.length === 0) {
    return (
      <div className="animate-klasemen bg-white rounded-2xl border border-slate-200 p-8 sm:p-10 text-center space-y-2.5">
        <div className="w-12 h-12 mx-auto rounded-xl bg-teal-50 text-[#0f5c63] flex items-center justify-center">
          <Trophy className="w-6 h-6" />
        </div>
        <h2 className="text-base sm:text-lg font-extrabold text-slate-900">
          Klasemen Belum Tersedia
        </h2>
        <p className="text-xs sm:text-sm text-slate-500 max-w-md mx-auto leading-relaxed">
          Data Ringkasan Capaian (sheet BULANAN) belum ditemukan. Unggah file
          Excel laporan cabang pada menu Pengaturan untuk menampilkan peringkat
          klasemen staf.
        </p>
      </div>
    );
  }

  // =========================================================================
  // VIEW B: RESTRICTED STAFF MODE (NO FULL ACCESS) — PERSONAL FOCUS & CONTEXT
  // =========================================================================
  if (isStaffRestricted) {
    const myIndex = sortedAll.findIndex((item) => item.isCurrentUser);
    const myEntry = myIndex >= 0 ? sortedAll[myIndex] : null;
    const totalStaff = sortedAll.length;

    if (!myEntry) {
      return (
        <div className="animate-klasemen bg-white rounded-2xl border border-slate-200 p-8 text-center space-y-2.5">
          <div className="w-12 h-12 mx-auto rounded-xl bg-teal-50 text-[#0f5c63] flex items-center justify-center">
            <UserCheck className="w-6 h-6" />
          </div>
          <h2 className="text-base sm:text-lg font-extrabold text-slate-900">
            Data Klasemen Anda Belum Ditemukan
          </h2>
          <p className="text-xs sm:text-sm text-slate-500 max-w-md mx-auto leading-relaxed">
            Nama akun{' '}
            <strong className="text-slate-800">
              {sessionFilter.displayName || profile.name}
            </strong>{' '}
            belum tercatat pada sheet BULANAN aktif. Hubungi Manajer Cabang jika
            ada perbedaan penulisan nama.
          </p>
        </div>
      );
    }

    const myRank = myIndex + 1;
    const aboveEntry = myIndex > 0 ? sortedAll[myIndex - 1] : null;
    const belowEntry =
      myIndex < sortedAll.length - 1 ? sortedAll[myIndex + 1] : null;
    const statusMeta = getStatusBadgeStyle(myEntry.status);
    const StatusIcon = statusMeta.icon;

    // Build gap progress toward rank above (or lead margin if Rank #1)
    const gapInfo = (() => {
      if (!aboveEntry) {
        if (!belowEntry) {
          return {
            title: 'Posisi Puncak Cabang',
            headline: 'Anda berada di Peringkat #1',
            detail:
              'Pertahankan konsistensi poin, delinquency, dan pertumbuhan anggota Anda.',
            progressPct: 100,
            isTop: true,
          };
        }
        if (activeFilter === 'POIN') {
          const lead = Math.max(0, myEntry.poin - belowEntry.poin);
          return {
            title: 'Memimpin Kategori Poin',
            headline: `Unggul +${formatNumberID(lead)} Poin di Peringkat #1`,
            detail: 'Jaga konsistensi poin Anda agar tetap berada di posisi teratas.',
            progressPct: 100,
            isTop: true,
          };
        }
        if (activeFilter === 'DELINKUENSI') {
          const lead = Math.max(0, belowEntry.delinkuensi - myEntry.delinkuensi);
          return {
            title: 'Memimpin Kategori Delinquency',
            headline: `Lebih baik ${formatCompactRp(lead)} di Peringkat #1`,
            detail: 'Kualitas PAR Anda terbaik di cabang pada periode ini.',
            progressPct: 100,
            isTop: true,
          };
        }
        if (activeFilter === 'NET_ANGGOTA') {
          const lead = Math.max(0, myEntry.netAnggota - belowEntry.netAnggota);
          return {
            title: 'Memimpin Kategori Net Anggota',
            headline: `Unggul +${formatNumberID(lead)} Agt di Peringkat #1`,
            detail: 'Pertumbuhan anggota bersih Anda memimpin klasemen cabang.',
            progressPct: 100,
            isTop: true,
          };
        }
        const leadScore = Math.max(
          0,
          Number((myEntry.gabunganScore - belowEntry.gabunganScore).toFixed(1))
        );
        return {
          title: 'Peringkat #1 Klasemen Gabungan',
          headline: `Unggul +${formatNumberID(leadScore, 1)} skor di atas Peringkat #2`,
          detail: 'Pertahankan keseimbangan Poin, Delinquency, dan Net Anggota.',
          progressPct: 100,
          isTop: true,
        };
      }

      if (activeFilter === 'POIN') {
        const diff = Math.max(0, aboveEntry.poin - myEntry.poin);
        const pct =
          aboveEntry.poin > 0
            ? Math.min(99, Math.max(8, Math.round((myEntry.poin / aboveEntry.poin) * 100)))
            : 50;
        return {
          title: `Target Menuju Peringkat #${myRank - 1} (Poin)`,
          headline:
            diff > 0
              ? `Butuh +${formatNumberID(diff)} Poin lagi`
              : `Nilai Poin setara Peringkat #${myRank - 1}`,
          detail: `Capaian Anda saat ini ${formatNumberID(myEntry.poin)} Poin — tambah poin untuk naik ke posisi #${myRank - 1}.`,
          progressPct: pct,
          isTop: false,
        };
      }

      if (activeFilter === 'DELINKUENSI') {
        const diff = Math.max(0, myEntry.delinkuensi - aboveEntry.delinkuensi);
        const span = Math.max(
          1,
          sortedAll[sortedAll.length - 1].delinkuensi - sortedAll[0].delinkuensi
        );
        const pct = Math.min(
          98,
          Math.max(
            10,
            Math.round(((span - diff) / span) * 100)
          )
        );
        return {
          title: `Target Menuju Peringkat #${myRank - 1} (Delinquency)`,
          headline:
            diff > 0
              ? `Tekan PAR ${formatCompactRp(diff)} lagi`
              : `Delinquency setara Peringkat #${myRank - 1}`,
          detail: `OS Perubahan Anda saat ini ${formatSignedRp(myEntry.delinkuensi)}. Penurunan saldo PAR langsung menaikkan posisi Anda.`,
          progressPct: pct,
          isTop: false,
        };
      }

      if (activeFilter === 'NET_ANGGOTA') {
        const diff = Math.max(0, aboveEntry.netAnggota - myEntry.netAnggota);
        const baseMin = Math.min(0, myEntry.netAnggota);
        const denom = Math.max(1, aboveEntry.netAnggota - baseMin);
        const pct = Math.min(
          98,
          Math.max(10, Math.round(((myEntry.netAnggota - baseMin) / denom) * 100))
        );
        return {
          title: `Target Menuju Peringkat #${myRank - 1} (Net Anggota)`,
          headline:
            diff > 0
              ? `Tambah +${formatNumberID(diff)} Agt lagi`
              : `Net Anggota setara Peringkat #${myRank - 1}`,
          detail: `Pertumbuhan bersih Anda saat ini ${formatSignedAgt(myEntry.netAnggota)}.`,
          progressPct: pct,
          isTop: false,
        };
      }

      const diffScore = Math.max(
        0,
        Number((aboveEntry.gabunganScore - myEntry.gabunganScore).toFixed(1))
      );
      const pct =
        aboveEntry.gabunganScore > 0
          ? Math.min(
              99,
              Math.max(
                10,
                Math.round(
                  (myEntry.gabunganScore / aboveEntry.gabunganScore) * 100
                )
              )
            )
          : 50;
      return {
        title: `Progres Menuju Peringkat #${myRank - 1}`,
        headline:
          diffScore > 0
            ? `Selisih ${formatNumberID(diffScore, 1)} skor menuju #${myRank - 1}`
            : `Skor gabungan sangat dekat dengan #${myRank - 1}`,
        detail: getStaffInsight(myEntry),
        progressPct: pct,
        isTop: false,
      };
    })();

    // Surrounding rank bracket (anonymized for other staff to strictly respect access rules)
    const startIdx = Math.max(
      0,
      Math.min(myIndex - 1, Math.max(0, sortedAll.length - 3))
    );
    const nearbySlice = sortedAll
      .slice(startIdx, startIdx + 3)
      .map((entry, offset) => ({
        entry,
        rank: startIdx + offset + 1,
      }));

    return (
      <div className="animate-klasemen space-y-4">
        {/* Filter Segmented Control */}
        <div className="bg-white rounded-2xl border border-slate-200 p-3.5 sm:p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div className="min-w-0">
            <h2 className="text-sm sm:text-base font-extrabold text-slate-900">
              Posisi Klasemen Anda
            </h2>
            <p className="text-[11px] sm:text-xs text-slate-500 mt-0.5">
              {activeFilterMeta.description}
            </p>
          </div>
          <div
            role="tablist"
            aria-label="Filter penilaian klasemen"
            className="grid grid-cols-4 sm:inline-flex rounded-xl bg-slate-100 p-1 gap-0.5 shrink-0"
          >
            {FILTER_TABS.map((tab) => {
              const isActive = activeFilter === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  role="tab"
                  aria-selected={isActive}
                  onClick={() => setActiveFilter(tab.id)}
                  className={`px-2.5 sm:px-3.5 py-2 rounded-lg text-[11px] sm:text-xs font-bold transition-all whitespace-nowrap cursor-pointer min-h-[38px] ${
                    isActive
                      ? 'bg-[#0f5c63] text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <span className="sm:hidden">{tab.shortLabel}</span>
                  <span className="hidden sm:inline">{tab.label}</span>
                </button>
              );
            })}
          </div>
        </div>

        {/* Personal Spotlight Card + Next Rank Progress */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-stretch">
          {/* Kartu Capaian Pribadi */}
          <div className="lg:col-span-7 bg-[#0f5c63] text-white rounded-2xl p-5 sm:p-6 flex flex-col justify-between gap-5 shadow-sm">
            <div className="flex items-start justify-between gap-3">
              <div className="min-w-0 space-y-1">
                <div className="text-xs font-medium text-teal-200">
                  Capaian Pribadi · {activeFilterMeta.label}
                </div>
                <h3 className="text-xl sm:text-2xl font-extrabold tracking-tight text-white break-words">
                  {myEntry.nama}
                </h3>
                <div className="flex flex-wrap items-center gap-2 pt-1">
                  <span
                    className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border text-xs font-bold ${statusMeta.badgeClass}`}
                  >
                    <StatusIcon className="w-3.5 h-3.5 shrink-0" />
                    <span>{myEntry.status}</span>
                  </span>
                  <span className="text-xs text-teal-100/90 tabular-nums">
                    Skor Gabungan{' '}
                    <strong className="text-white font-mono">
                      {formatNumberID(myEntry.gabunganScore, 1)}
                    </strong>
                    /100
                  </span>
                </div>
              </div>

              <div className="text-right shrink-0 bg-white/10 border border-white/15 rounded-2xl px-4 py-3">
                <div className="text-[11px] font-medium text-teal-100">
                  Peringkat
                </div>
                <div className="text-2xl sm:text-3xl font-extrabold font-mono tabular-nums text-white leading-none mt-1">
                  #{myRank}
                </div>
                <div className="text-[11px] text-teal-200/90 mt-1 tabular-nums">
                  dari {totalStaff} staf
                </div>
              </div>
            </div>

            {/* 3 Metrics Row */}
            <div className="grid grid-cols-3 gap-2.5 pt-3 border-t border-white/15">
              <div className="min-w-0 rounded-xl bg-white/10 p-3">
                <div className="text-[11px] text-teal-100/90">Poin</div>
                <div className="text-sm sm:text-base font-extrabold font-mono tabular-nums text-white mt-0.5 break-words">
                  {formatNumberID(myEntry.poin)}
                </div>
                <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                  Peringkat #{myEntry.rankPoin}
                </div>
              </div>
              <div className="min-w-0 rounded-xl bg-white/10 p-3">
                <div className="text-[11px] text-teal-100/90">Delinquency</div>
                <div
                  className={`text-sm sm:text-base font-extrabold font-mono tabular-nums mt-0.5 break-words ${
                    myEntry.delinkuensi > 0
                      ? 'text-rose-200'
                      : 'text-emerald-200'
                  }`}
                >
                  {formatCompactRp(myEntry.delinkuensi)}
                </div>
                <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                  Peringkat #{myEntry.rankDelinkuensi}
                </div>
              </div>
              <div className="min-w-0 rounded-xl bg-white/10 p-3">
                <div className="text-[11px] text-teal-100/90">Net Anggota</div>
                <div
                  className={`text-sm sm:text-base font-extrabold font-mono tabular-nums mt-0.5 break-words ${
                    myEntry.netAnggota < 0
                      ? 'text-rose-200'
                      : 'text-emerald-200'
                  }`}
                >
                  {formatSignedAgt(myEntry.netAnggota)}
                </div>
                <div className="text-[10px] text-teal-200/85 mt-0.5 tabular-nums">
                  Peringkat #{myEntry.rankNetAnggota}
                </div>
              </div>
            </div>
          </div>

          {/* Kartu Progres Menuju Peringkat Di Atasnya */}
          <div className="lg:col-span-5 bg-white rounded-2xl border border-slate-200 p-5 flex flex-col justify-between gap-4">
            <div className="space-y-2">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-bold text-[#0f5c63]">
                  {gapInfo.title}
                </span>
                <span className="text-xs font-mono font-bold tabular-nums text-slate-600">
                  {gapInfo.progressPct}%
                </span>
              </div>
              <div className="text-base sm:text-lg font-extrabold text-slate-900 leading-snug">
                {gapInfo.headline}
              </div>
              <p className="text-xs text-slate-600 leading-relaxed">
                {gapInfo.detail}
              </p>
            </div>

            <div className="space-y-3">
              <div className="h-2.5 w-full rounded-full bg-slate-100 overflow-hidden">
                <div
                  className={`h-full rounded-full transition-all duration-500 ease-out ${
                    gapInfo.isTop ? 'bg-emerald-500' : 'bg-[#0f5c63]'
                  }`}
                  style={{ width: `${gapInfo.progressPct}%` }}
                />
              </div>

              {/* 3 Sub-score mini bars */}
              <div className="space-y-2 pt-2 border-t border-slate-100">
                <div className="flex items-center justify-between text-[11px] text-slate-600">
                  <span>Kekuatan Poin</span>
                  <span className="font-mono font-bold tabular-nums text-slate-800">
                    {myEntry.poinScore}/100
                  </span>
                </div>
                <div className="h-1.5 w-full rounded-full bg-slate-100 overflow-hidden">
                  <div
                    className="h-full rounded-full bg-[#0f5c63] transition-all duration-500"
                    style={{ width: `${Math.max(4, myEntry.poinScore)}%` }}
                  />
                </div>

                <div className="flex items-center justify-between text-[11px] text-slate-600 pt-1">
                  <span>Kendali Delinquency</span>
                  <span className="font-mono font-bold tabular-nums text-slate-800">
                    {myEntry.delinkuensiScore}/100
                  </span>
                </div>
                <div className="h-1.5 w-full rounded-full bg-slate-100 overflow-hidden">
                  <div
                    className={`h-full rounded-full transition-all duration-500 ${
                      myEntry.delinkuensi > 0 ? 'bg-rose-500' : 'bg-emerald-500'
                    }`}
                    style={{
                      width: `${Math.max(4, myEntry.delinkuensiScore)}%`,
                    }}
                  />
                </div>

                <div className="flex items-center justify-between text-[11px] text-slate-600 pt-1">
                  <span>Pertumbuhan Net Anggota</span>
                  <span className="font-mono font-bold tabular-nums text-slate-800">
                    {myEntry.netAnggotaScore}/100
                  </span>
                </div>
                <div className="h-1.5 w-full rounded-full bg-slate-100 overflow-hidden">
                  <div
                    className={`h-full rounded-full transition-all duration-500 ${
                      myEntry.netAnggota < 0 ? 'bg-amber-500' : 'bg-sky-500'
                    }`}
                    style={{
                      width: `${Math.max(4, myEntry.netAnggotaScore)}%`,
                    }}
                  />
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Cuplikan Konteks Peringkat Sekitar (Anonim untuk rekan tim sesuai batasan hak akses) */}
        <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden">
          <div className="px-4 sm:px-5 py-3.5 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-extrabold text-slate-900">
                Konteks Peringkat Sekitar ({activeFilterMeta.label})
              </h3>
              <p className="text-[11px] text-slate-500 mt-0.5">
                Cuplikan posisi terdekat sebagai tolok ukur capaian tanpa menampilkan data pribadi staf lain.
              </p>
            </div>
            <span className="text-[11px] font-semibold text-slate-500 tabular-nums">
              Total {totalStaff} Staf Cabang
            </span>
          </div>

          <div className="divide-y divide-slate-100">
            {nearbySlice.map(({ entry, rank }) => {
              const isSelf = entry.isCurrentUser;
              const rowStatus = getStatusBadgeStyle(entry.status);
              const diffLabel = (() => {
                if (isSelf) return 'Posisi Anda';
                if (activeFilter === 'POIN') {
                  const delta = entry.poin - myEntry.poin;
                  return delta > 0
                    ? `+${formatNumberID(delta)} Poin di atas Anda`
                    : `${formatNumberID(Math.abs(delta))} Poin di bawah Anda`;
                }
                if (activeFilter === 'DELINKUENSI') {
                  const delta = myEntry.delinkuensi - entry.delinkuensi;
                  return delta > 0
                    ? `${formatCompactRp(delta)} lebih baik dari Anda`
                    : `${formatCompactRp(Math.abs(delta))} di bawah Anda`;
                }
                if (activeFilter === 'NET_ANGGOTA') {
                  const delta = entry.netAnggota - myEntry.netAnggota;
                  return delta > 0
                    ? `+${formatNumberID(delta)} Agt di atas Anda`
                    : `${formatNumberID(Math.abs(delta))} Agt di bawah Anda`;
                }
                const deltaScore = Number(
                  (entry.gabunganScore - myEntry.gabunganScore).toFixed(1)
                );
                return deltaScore > 0
                  ? `+${formatNumberID(deltaScore, 1)} skor di atas Anda`
                  : `${formatNumberID(Math.abs(deltaScore), 1)} skor di bawah Anda`;
              })();

              return (
                <div
                  key={`${entry.id}_${rank}`}
                  className={`px-4 sm:px-5 py-3.5 flex items-center justify-between gap-3 transition-colors ${
                    isSelf ? 'bg-teal-50/75' : 'bg-white'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-0">
                    <div
                      className={`w-9 h-9 rounded-xl font-mono font-extrabold text-xs flex items-center justify-center shrink-0 tabular-nums ${
                        isSelf
                          ? 'bg-[#0f5c63] text-white'
                          : 'bg-slate-100 text-slate-600'
                      }`}
                    >
                      #{rank}
                    </div>
                    <div className="min-w-0">
                      <div
                        className={`text-xs sm:text-sm font-bold truncate ${
                          isSelf ? 'text-[#0f5c63]' : 'text-slate-700'
                        }`}
                      >
                        {isSelf ? `${entry.nama} (Anda)` : `Peringkat #${rank}`}
                      </div>
                      <div className="text-[11px] text-slate-500 truncate">
                        {diffLabel}
                      </div>
                    </div>
                  </div>

                  <div className="flex items-center gap-2.5 shrink-0">
                    {isSelf && (
                      <span className="text-xs sm:text-sm font-mono font-extrabold tabular-nums text-[#0f5c63]">
                        {activeFilter === 'GABUNGAN'
                          ? `${formatNumberID(entry.gabunganScore, 1)}`
                          : activeFilter === 'POIN'
                          ? formatNumberID(entry.poin)
                          : activeFilter === 'DELINKUENSI'
                          ? formatCompactRp(entry.delinkuensi)
                          : formatSignedAgt(entry.netAnggota)}
                      </span>
                    )}
                    <span
                      className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-bold ${rowStatus.badgeClass}`}
                    >
                      {entry.status}
                    </span>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      </div>
    );
  }

  // =========================================================================
  // VIEW A: FULL ACCESS MODE (MANAJER / ASMEN / MSA-FSA / FULL ACCESS)
  // =========================================================================
  const topThree = sortedAll.slice(0, 3);
  // Desktop podium visual order: [#2, #1, #3]; mobile order stays [#1, #2, #3] via flex/grid order classes
  const podiumMeta = [
    {
      rank: 1,
      orderClass: 'order-1 md:order-2 md:-translate-y-1.5',
      cardClass:
        'bg-[#0f5c63] text-white border-[#0a4348] shadow-md hover:shadow-lg',
      medalBg: 'bg-amber-400 text-amber-950',
      titleColor: 'text-white',
      subColor: 'text-teal-100/90',
      metricBoxBg: 'bg-white/10 border-white/15',
      metricValColor: 'text-white',
      icon: Crown,
    },
    {
      rank: 2,
      orderClass: 'order-2 md:order-1',
      cardClass:
        'bg-white text-slate-900 border-slate-200 hover:border-teal-300 shadow-xs hover:shadow-md',
      medalBg: 'bg-slate-200 text-slate-800',
      titleColor: 'text-slate-900',
      subColor: 'text-slate-500',
      metricBoxBg: 'bg-slate-50 border-slate-200/80',
      metricValColor: 'text-slate-900',
      icon: Medal,
    },
    {
      rank: 3,
      orderClass: 'order-3 md:order-3',
      cardClass:
        'bg-white text-slate-900 border-slate-200 hover:border-teal-300 shadow-xs hover:shadow-md',
      medalBg: 'bg-amber-100 text-amber-900',
      titleColor: 'text-slate-900',
      subColor: 'text-slate-500',
      metricBoxBg: 'bg-slate-50 border-slate-200/80',
      metricValColor: 'text-slate-900',
      icon: Award,
    },
  ];

  const renderPrimaryMetricDisplay = (
    entry: KlasemenStaffEntry,
    isHeroCard = false
  ) => {
    if (activeFilter === 'POIN') {
      return (
        <span
          className={`font-mono font-extrabold tabular-nums ${
            isHeroCard ? 'text-amber-300' : 'text-[#0f5c63]'
          }`}
        >
          {formatNumberID(entry.poin)}{' '}
          <span className="text-xs font-sans font-semibold opacity-80">
            Poin
          </span>
        </span>
      );
    }
    if (activeFilter === 'DELINKUENSI') {
      return (
        <span
          className={`font-mono font-extrabold tabular-nums ${
            entry.delinkuensi > 0
              ? isHeroCard
                ? 'text-rose-200'
                : 'text-rose-600'
              : isHeroCard
              ? 'text-emerald-300'
              : 'text-emerald-700'
          }`}
        >
          {formatCompactRp(entry.delinkuensi)}
        </span>
      );
    }
    if (activeFilter === 'NET_ANGGOTA') {
      return (
        <span
          className={`font-mono font-extrabold tabular-nums ${
            entry.netAnggota < 0
              ? isHeroCard
                ? 'text-rose-200'
                : 'text-rose-600'
              : isHeroCard
              ? 'text-emerald-300'
              : 'text-emerald-700'
          }`}
        >
          {formatSignedAgt(entry.netAnggota)}
        </span>
      );
    }
    return (
      <span
        className={`font-mono font-extrabold tabular-nums ${
          isHeroCard ? 'text-amber-300' : 'text-[#0f5c63]'
        }`}
      >
        {formatNumberID(entry.gabunganScore, 1)}
        <span className="text-xs font-sans font-semibold opacity-75">
          {' '}
          / 100
        </span>
      </span>
    );
  };

  return (
    <div className="animate-klasemen space-y-5">
      {/* Header & Interactive Metric Filter Bar */}
      <div className="bg-white rounded-2xl border border-slate-200 p-4 sm:p-5 space-y-3.5">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div className="min-w-0">
            <div className="flex items-center gap-2">
              <Trophy className="w-5 h-5 text-[#0f5c63] shrink-0" />
              <h2 className="text-base sm:text-lg font-extrabold text-slate-900 tracking-tight">
                Klasemen Cabang
              </h2>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              {allScoredEntries.length} Staf · {activeFilterMeta.description}
            </p>
          </div>

          <div
            role="tablist"
            aria-label="Filter urutan klasemen"
            className="grid grid-cols-4 sm:inline-flex rounded-xl bg-slate-100 p-1 gap-0.5 shrink-0"
          >
            {FILTER_TABS.map((tab) => {
              const isActive = activeFilter === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  role="tab"
                  aria-selected={isActive}
                  onClick={() => setActiveFilter(tab.id)}
                  className={`px-2.5 sm:px-3.5 py-2 rounded-lg text-[11px] sm:text-xs font-bold transition-all duration-150 whitespace-nowrap cursor-pointer min-h-[38px] ${
                    isActive
                      ? 'bg-[#0f5c63] text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <span className="sm:hidden">{tab.shortLabel}</span>
                  <span className="hidden sm:inline">{tab.label}</span>
                </button>
              );
            })}
          </div>
        </div>
      </div>

      {/* Top 3 Podium Cards */}
      {topThree.length > 0 && (
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3.5 items-stretch md:pt-1.5">
          {topThree.map((entry, idx) => {
            const meta = podiumMeta[idx];
            const MedalIcon = meta.icon;
            const isHero = idx === 0;
            const stMeta = getStatusBadgeStyle(entry.status);
            const isSelected = expandedStaffId === entry.id;

            return (
              <button
                key={`${entry.id}_podium`}
                type="button"
                onClick={() =>
                  setExpandedStaffId((prev) =>
                    prev === entry.id ? null : entry.id
                  )
                }
                style={{ animationDelay: `${idx * 50}ms` }}
                className={`animate-klasemen ${meta.orderClass} ${meta.cardClass} min-w-0 w-full text-left rounded-2xl border p-4 sm:p-5 transition-all duration-200 cursor-pointer flex flex-col justify-between gap-3.5 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-600 ${
                  isSelected
                    ? isHero
                      ? 'ring-2 ring-amber-300/90'
                      : 'ring-2 ring-[#0f5c63]/70'
                    : ''
                }`}
              >
                <div className="flex items-start justify-between gap-2.5">
                  <div className="flex items-center gap-3 min-w-0">
                    <div
                      className={`w-10 h-10 rounded-xl ${meta.medalBg} flex items-center justify-center shrink-0 font-mono font-extrabold text-sm shadow-2xs`}
                    >
                      <MedalIcon className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <div
                        className={`text-[11px] font-bold ${meta.subColor} tabular-nums`}
                      >
                        Peringkat #{meta.rank}
                      </div>
                      <div
                        className={`text-sm sm:text-base font-extrabold leading-snug truncate ${meta.titleColor}`}
                        title={entry.nama}
                      >
                        {entry.nama}
                      </div>
                    </div>
                  </div>
                  <span
                    className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-bold shrink-0 ${stMeta.badgeClass}`}
                  >
                    {entry.status}
                  </span>
                </div>

                {/* Primary metric value */}
                <div className="flex items-baseline justify-between gap-2">
                  <span className={`text-[11px] font-medium ${meta.subColor}`}>
                    {activeFilter === 'GABUNGAN'
                      ? 'Skor Gabungan'
                      : activeFilterMeta.label}
                  </span>
                  <div className="text-xl sm:text-2xl leading-none">
                    {renderPrimaryMetricDisplay(entry, isHero)}
                  </div>
                </div>

                {/* 3 compact sub-metrics */}
                <div
                  className={`grid grid-cols-3 gap-1.5 rounded-xl border p-2.5 text-center ${meta.metricBoxBg}`}
                >
                  <div className="min-w-0">
                    <div className={`text-[10px] ${meta.subColor}`}>Poin</div>
                    <div
                      className={`text-xs font-mono font-bold tabular-nums truncate mt-0.5 ${meta.metricValColor}`}
                    >
                      {formatNumberID(entry.poin)}
                    </div>
                  </div>
                  <div className="min-w-0 border-x border-slate-200/20 px-1">
                    <div className={`text-[10px] ${meta.subColor}`}>PAR</div>
                    <div
                      className={`text-xs font-mono font-bold tabular-nums truncate mt-0.5 ${
                        entry.delinkuensi > 0
                          ? isHero
                            ? 'text-rose-200'
                            : 'text-rose-600'
                          : isHero
                          ? 'text-emerald-200'
                          : 'text-emerald-700'
                      }`}
                      title={formatSignedRp(entry.delinkuensi)}
                    >
                      {formatCompactRp(entry.delinkuensi).replace('Rp ', '')}
                    </div>
                  </div>
                  <div className="min-w-0">
                    <div className={`text-[10px] ${meta.subColor}`}>
                      Net Agt
                    </div>
                    <div
                      className={`text-xs font-mono font-bold tabular-nums truncate mt-0.5 ${
                        entry.netAnggota < 0
                          ? isHero
                            ? 'text-rose-200'
                            : 'text-rose-600'
                          : isHero
                          ? 'text-emerald-200'
                          : 'text-emerald-700'
                      }`}
                    >
                      {entry.netAnggota > 0 ? '+' : ''}
                      {formatNumberID(entry.netAnggota)}
                    </div>
                  </div>
                </div>
              </button>
            );
          })}
        </div>
      )}

      {/* Full Leaderboard Table Card */}
      <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden shadow-xs">
        {/* Toolbar: Search & Status Filter */}
        <div className="p-3.5 sm:p-4 border-b border-slate-100 flex flex-col md:flex-row md:items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={() => setStatusFilter('ALL')}
              className={`px-2.5 py-1.5 rounded-lg text-[11px] font-bold transition-colors cursor-pointer whitespace-nowrap ${
                statusFilter === 'ALL'
                  ? 'bg-slate-900 text-white'
                  : 'bg-slate-100 text-slate-600 hover:bg-slate-200/80'
              }`}
            >
              Semua ({allScoredEntries.length})
            </button>
            {STATUS_ORDER.map((tier) => {
              const count = statusCounts[tier];
              if (count === 0) return null;
              const isSelected = statusFilter === tier;
              const style = getStatusBadgeStyle(tier);
              return (
                <button
                  key={tier}
                  type="button"
                  onClick={() =>
                    setStatusFilter((prev) => (prev === tier ? 'ALL' : tier))
                  }
                  className={`px-2.5 py-1.5 rounded-lg text-[11px] font-bold border transition-colors cursor-pointer whitespace-nowrap ${
                    isSelected
                      ? 'bg-[#0f5c63] text-white border-[#0f5c63]'
                      : `${style.badgeClass} hover:opacity-90`
                  }`}
                >
                  {tier} ({count})
                </button>
              );
            })}
          </div>

          <div className="relative w-full md:w-60 shrink-0">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari nama staf..."
              className="w-full text-xs pl-8 pr-8 py-2 rounded-xl border border-slate-200 bg-slate-50/70 focus:bg-white focus:border-[#0f5c63] outline-none min-h-[38px]"
            />
            {searchQuery && (
              <button
                type="button"
                onClick={() => setSearchQuery('')}
                className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                aria-label="Hapus pencarian staf"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>

        <div className="px-4 py-1.5 bg-slate-50/80 border-b border-slate-100 flex items-center justify-between text-[11px] text-slate-500">
          <span>
            Ketuk baris staf untuk melihat detail ringkasan &amp; rincian peringkat
          </span>
          <span className="hidden sm:inline tabular-nums">
            Menampilkan {visibleTableRows.length} dari {allScoredEntries.length} staf
          </span>
        </div>

        {/* Responsive Table */}
        <div className="table-scroll-x max-h-[68vh]">
          <table className="w-full min-w-[680px] text-left border-collapse text-xs">
            <thead className="bg-[#0f5c63] text-white sticky top-0 z-20">
              <tr>
                <th className="py-2.5 pl-3.5 pr-2 font-bold text-[11px] w-14 text-center">
                  #
                </th>
                <th className="py-2.5 px-3 font-bold text-[11px] sticky left-0 z-30 bg-[#0f5c63] sticky-col-shadow-dark min-w-[165px]">
                  Nama Staf
                </th>
                <th
                  className={`py-2.5 px-3 font-bold text-[11px] text-right whitespace-nowrap ${
                    activeFilter === 'GABUNGAN' ? 'text-amber-200' : ''
                  }`}
                >
                  Skor
                </th>
                <th
                  className={`py-2.5 px-3 font-bold text-[11px] text-right whitespace-nowrap ${
                    activeFilter === 'POIN' ? 'text-amber-200' : ''
                  }`}
                >
                  Poin
                </th>
                <th
                  className={`py-2.5 px-3 font-bold text-[11px] text-right whitespace-nowrap ${
                    activeFilter === 'DELINKUENSI' ? 'text-amber-200' : ''
                  }`}
                >
                  Delinquency (OS)
                </th>
                <th
                  className={`py-2.5 px-3 font-bold text-[11px] text-right whitespace-nowrap ${
                    activeFilter === 'NET_ANGGOTA' ? 'text-amber-200' : ''
                  }`}
                >
                  Net Anggota
                </th>
                <th className="py-2.5 pl-3 pr-4 font-bold text-[11px] text-center whitespace-nowrap">
                  Status
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-slate-800">
              {visibleTableRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={7}
                    className="py-10 px-4 text-center text-xs text-slate-500"
                  >
                    Tidak ada staf yang cocok dengan filter pencarian.
                  </td>
                </tr>
              ) : (
                visibleTableRows.map((entry) => {
                  const rank = getActiveRank(entry, activeFilter);
                  const stStyle = getStatusBadgeStyle(entry.status);
                  const isExpanded = expandedStaffId === entry.id;
                  const rankBadgeClass =
                    rank === 1
                      ? 'bg-amber-400 text-amber-950'
                      : rank === 2
                      ? 'bg-slate-200 text-slate-800'
                      : rank === 3
                      ? 'bg-amber-100 text-amber-900'
                      : 'bg-slate-100 text-slate-600';

                  return (
                    <Fragment key={entry.id}>
                      <tr
                        ref={(el) => {
                          rowRefs.current[entry.id] = el;
                        }}
                        onClick={() =>
                          setExpandedStaffId((prev) =>
                            prev === entry.id ? null : entry.id
                          )
                        }
                        className={`group cursor-pointer transition-colors ${
                          isExpanded
                            ? 'bg-teal-50/70'
                            : 'hover:bg-slate-50/90'
                        }`}
                      >
                        <td className="py-2.5 pl-3.5 pr-2 text-center">
                          <span
                            className={`inline-flex items-center justify-center w-7 h-7 rounded-lg font-mono font-extrabold text-[11px] tabular-nums ${rankBadgeClass}`}
                          >
                            {rank}
                          </span>
                        </td>

                        <td
                          className={`py-2.5 px-3 sticky left-0 z-10 sticky-col-shadow transition-colors ${
                            isExpanded
                              ? 'bg-teal-50'
                              : 'bg-white group-hover:bg-slate-50'
                          }`}
                        >
                          <div className="flex items-center justify-between gap-2 min-w-0">
                            <div className="flex items-center gap-2.5 min-w-0">
                              <div className="w-7 h-7 rounded-lg bg-teal-50 text-[#0f5c63] font-bold text-[10px] flex items-center justify-center shrink-0">
                                {getInitials(entry.nama)}
                              </div>
                              <div className="min-w-0">
                                <div className="font-bold text-slate-900 truncate max-w-[140px] sm:max-w-[200px]">
                                  {entry.nama}
                                </div>
                                <div className="text-[10px] text-slate-400 hidden sm:block tabular-nums">
                                  Gabungan #{entry.rankGabungan} · Poin #
                                  {entry.rankPoin}
                                </div>
                              </div>
                            </div>
                            <span className="text-slate-400 group-hover:text-[#0f5c63] transition-colors shrink-0">
                              {isExpanded ? (
                                <ChevronUp className="w-4 h-4" />
                              ) : (
                                <ChevronDown className="w-4 h-4" />
                              )}
                            </span>
                          </div>
                        </td>

                        <td className="py-2.5 px-3 text-right">
                          <div className="inline-flex flex-col items-end gap-1">
                            <span
                              className={`font-mono font-extrabold tabular-nums ${
                                activeFilter === 'GABUNGAN'
                                  ? 'text-[#0f5c63]'
                                  : 'text-slate-700'
                              }`}
                            >
                              {formatNumberID(entry.gabunganScore, 1)}
                            </span>
                            <div className="w-14 h-1 rounded-full bg-slate-100 overflow-hidden">
                              <div
                                className="h-full rounded-full bg-[#0f5c63]"
                                style={{
                                  width: `${Math.max(
                                    6,
                                    Math.min(100, entry.gabunganScore)
                                  )}%`,
                                }}
                              />
                            </div>
                          </div>
                        </td>

                        <td
                          className={`py-2.5 px-3 text-right font-mono tabular-nums ${
                            activeFilter === 'POIN'
                              ? 'font-extrabold text-[#0f5c63]'
                              : 'font-bold text-slate-800'
                          }`}
                        >
                          {formatNumberID(entry.poin)}
                        </td>

                        <td
                          className={`py-2.5 px-3 text-right font-mono tabular-nums whitespace-nowrap ${
                            entry.delinkuensi > 0
                              ? 'text-rose-600 font-bold'
                              : entry.delinkuensi < 0
                              ? 'text-emerald-700 font-bold'
                              : 'text-slate-500 font-medium'
                          }`}
                          title={formatSignedRp(entry.delinkuensi)}
                        >
                          <span className="inline-flex items-center justify-end gap-1">
                            {entry.delinkuensi > 0 ? (
                              <ArrowUpRight className="w-3.5 h-3.5 shrink-0" />
                            ) : entry.delinkuensi < 0 ? (
                              <ArrowDownRight className="w-3.5 h-3.5 shrink-0" />
                            ) : null}
                            <span>{formatSignedRp(entry.delinkuensi)}</span>
                          </span>
                        </td>

                        <td
                          className={`py-2.5 px-3 text-right font-mono tabular-nums whitespace-nowrap ${
                            entry.netAnggota > 0
                              ? 'text-emerald-700 font-bold'
                              : entry.netAnggota < 0
                              ? 'text-rose-600 font-bold'
                              : 'text-slate-500 font-medium'
                          }`}
                        >
                          {formatSignedAgt(entry.netAnggota)}
                        </td>

                        <td className="py-2.5 pl-3 pr-4 text-center">
                          <span
                            className={`inline-flex items-center justify-center px-2.5 py-1 rounded-lg border text-[11px] font-bold whitespace-nowrap ${stStyle.badgeClass}`}
                          >
                            {entry.status}
                          </span>
                        </td>
                      </tr>

                      {/* Expandable Staff Detail Summary Row */}
                      {isExpanded && (
                        <tr className="bg-slate-50/90">
                          <td colSpan={7} className="p-3.5 sm:p-4">
                            <div className="animate-klasemen grid grid-cols-1 lg:grid-cols-12 gap-3.5 items-start">
                              {/* Left: 4 Category Ranks + Insight */}
                              <div className="lg:col-span-5 space-y-2.5">
                                <div className="flex items-center justify-between gap-2">
                                  <span className="text-xs font-extrabold text-slate-900">
                                    Ringkasan Detail · {entry.nama}
                                  </span>
                                  <span className="text-[11px] text-slate-500">
                                    {stStyle.hint}
                                  </span>
                                </div>
                                <div className="grid grid-cols-4 gap-2">
                                  {[
                                    {
                                      label: 'Gabungan',
                                      rank: entry.rankGabungan,
                                      filter: 'GABUNGAN' as const,
                                    },
                                    {
                                      label: 'Poin',
                                      rank: entry.rankPoin,
                                      filter: 'POIN' as const,
                                    },
                                    {
                                      label: 'PAR',
                                      rank: entry.rankDelinkuensi,
                                      filter: 'DELINKUENSI' as const,
                                    },
                                    {
                                      label: 'Net Agt',
                                      rank: entry.rankNetAnggota,
                                      filter: 'NET_ANGGOTA' as const,
                                    },
                                  ].map((rItem) => (
                                    <button
                                      key={rItem.label}
                                      type="button"
                                      onClick={(e) => {
                                        e.stopPropagation();
                                        setActiveFilter(rItem.filter);
                                      }}
                                      className={`rounded-xl border p-2 text-center transition-colors cursor-pointer ${
                                        activeFilter === rItem.filter
                                          ? 'bg-[#0f5c63] text-white border-[#0f5c63]'
                                          : 'bg-white text-slate-700 border-slate-200 hover:border-teal-300'
                                      }`}
                                    >
                                      <div className="text-[10px] opacity-80">
                                        {rItem.label}
                                      </div>
                                      <div className="text-xs sm:text-sm font-mono font-extrabold tabular-nums mt-0.5">
                                        #{rItem.rank}
                                      </div>
                                    </button>
                                  ))}
                                </div>
                                <p className="text-xs text-slate-600 leading-relaxed bg-white rounded-xl border border-slate-200/80 px-3 py-2">
                                  {getStaffInsight(entry)}
                                </p>
                              </div>

                              {/* Right: Sub-scores & Extra Metrics */}
                              <div className="lg:col-span-7 grid grid-cols-1 sm:grid-cols-2 gap-3">
                                <div className="bg-white rounded-xl border border-slate-200/80 p-3 space-y-2">
                                  <div className="text-[11px] font-bold text-slate-700">
                                    Komposisi Skor Gabungan
                                  </div>
                                  <div className="space-y-1.5">
                                    <div className="flex justify-between text-[11px] text-slate-600">
                                      <span>Poin (40%)</span>
                                      <span className="font-mono font-bold text-slate-800">
                                        {entry.poinScore}/100
                                      </span>
                                    </div>
                                    <div className="h-1.5 w-full rounded-full bg-slate-100 overflow-hidden">
                                      <div
                                        className="h-full rounded-full bg-[#0f5c63]"
                                        style={{
                                          width: `${Math.max(4, entry.poinScore)}%`,
                                        }}
                                      />
                                    </div>

                                    <div className="flex justify-between text-[11px] text-slate-600 pt-0.5">
                                      <span>Delinquency (35%)</span>
                                      <span className="font-mono font-bold text-slate-800">
                                        {entry.delinkuensiScore}/100
                                      </span>
                                    </div>
                                    <div className="h-1.5 w-full rounded-full bg-slate-100 overflow-hidden">
                                      <div
                                        className={`h-full rounded-full ${
                                          entry.delinkuensi > 0
                                            ? 'bg-rose-500'
                                            : 'bg-emerald-500'
                                        }`}
                                        style={{
                                          width: `${Math.max(
                                            4,
                                            entry.delinkuensiScore
                                          )}%`,
                                        }}
                                      />
                                    </div>

                                    <div className="flex justify-between text-[11px] text-slate-600 pt-0.5">
                                      <span>Net Anggota (25%)</span>
                                      <span className="font-mono font-bold text-slate-800">
                                        {entry.netAnggotaScore}/100
                                      </span>
                                    </div>
                                    <div className="h-1.5 w-full rounded-full bg-slate-100 overflow-hidden">
                                      <div
                                        className={`h-full rounded-full ${
                                          entry.netAnggota < 0
                                            ? 'bg-amber-500'
                                            : 'bg-sky-500'
                                        }`}
                                        style={{
                                          width: `${Math.max(
                                            4,
                                            entry.netAnggotaScore
                                          )}%`,
                                        }}
                                      />
                                    </div>
                                  </div>
                                </div>

                                <div className="bg-white rounded-xl border border-slate-200/80 p-3 space-y-2">
                                  <div className="text-[11px] font-bold text-slate-700">
                                    Indikator Pendukung
                                  </div>
                                  <div className="space-y-1.5 text-xs">
                                    <div className="flex items-center justify-between gap-2">
                                      <span className="text-slate-500">
                                        OS Pokok TPK
                                      </span>
                                      <span className="font-mono font-bold tabular-nums text-slate-800">
                                        {formatRupiah(entry.osPokokTpk)}
                                      </span>
                                    </div>
                                    <div className="flex items-center justify-between gap-2">
                                      <span className="text-slate-500">
                                        PAR Selesai
                                      </span>
                                      <span className="font-mono font-bold tabular-nums text-emerald-700">
                                        {formatRupiah(entry.parSelesai)}
                                      </span>
                                    </div>
                                    <div className="flex items-center justify-between gap-2">
                                      <span className="text-slate-500">
                                        Monitoring
                                      </span>
                                      <span className="font-mono font-bold tabular-nums text-slate-800">
                                        {formatNumberID(entry.monitoringCount)}{' '}
                                        Item
                                      </span>
                                    </div>
                                    {entry.parPct > 0 && (
                                      <div className="flex items-center justify-between gap-2">
                                        <span className="text-slate-500">
                                          % OS PAR
                                        </span>
                                        <span className="font-mono font-bold tabular-nums text-slate-800">
                                          {formatNumberID(entry.parPct, 2)}%
                                        </span>
                                      </div>
                                    )}
                                  </div>
                                </div>
                              </div>
                            </div>
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  );
                })
              )}
            </tbody>

            {/* Branch Summary Total Row */}
            <tfoot className="bg-[#08383d] text-white font-extrabold sticky bottom-0 z-20 border-t-2 border-cyan-600">
              <tr>
                <td className="py-3 pl-3.5 pr-2 text-center text-cyan-200">
                  <Users className="w-4 h-4 mx-auto" />
                </td>
                <td className="py-3 px-3 sticky left-0 z-30 bg-[#08383d] sticky-col-shadow-dark">
                  <div className="text-xs font-extrabold text-white">
                    TOTAL CABANG ({allScoredEntries.length} Staf)
                  </div>
                </td>
                <td className="py-3 px-3 text-right font-mono tabular-nums text-cyan-100">
                  Rata {formatNumberID(branchTotals.avgScore, 1)}
                </td>
                <td className="py-3 px-3 text-right font-mono tabular-nums text-white">
                  {formatNumberID(branchTotals.totalPoin)}
                </td>
                <td
                  className={`py-3 px-3 text-right font-mono tabular-nums whitespace-nowrap ${
                    branchTotals.totalDelinkuensi > 0
                      ? 'text-rose-300'
                      : 'text-emerald-300'
                  }`}
                >
                  <span className="inline-flex items-center justify-end gap-1">
                    {branchTotals.totalDelinkuensi > 0 ? (
                      <TrendingUp className="w-3.5 h-3.5 shrink-0" />
                    ) : (
                      <TrendingDown className="w-3.5 h-3.5 shrink-0" />
                    )}
                    <span>{formatSignedRp(branchTotals.totalDelinkuensi)}</span>
                  </span>
                </td>
                <td
                  className={`py-3 px-3 text-right font-mono tabular-nums whitespace-nowrap ${
                    branchTotals.totalNetAnggota < 0
                      ? 'text-rose-300'
                      : 'text-emerald-300'
                  }`}
                >
                  {formatSignedAgt(branchTotals.totalNetAnggota)}
                </td>
                <td className="py-3 pl-3 pr-4 text-center text-[11px] font-semibold text-cyan-100 whitespace-nowrap">
                  {statusCounts.Unggul + statusCounts.Stabil} Unggul/Stabil
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    </div>
  );
}

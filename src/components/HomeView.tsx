import { useMemo, useState } from 'react';
import {
  Activity,
  AlertCircle,
  ArrowRight,
  Calculator,
  CircleDollarSign,
  ClipboardCheck,
  FileSpreadsheet,
  FileText,
  LayoutGrid,
  TrendingUp,
} from 'lucide-react';
import { StaffNaikParModal } from '../features/sampling/components/StaffNaikParModal';
import type {
  SharedNaikParItem,
  SharedNaikParMeta,
} from '../features/sampling/utils/sharedNaikParSync';
import { REKAP_COL_MAP } from '../constants/loanMargins';
import type {
  AdmChecklistMap,
  AdminNotification,
  ExcelDataState,
  ManagerAssignedTarget,
  MonitoringColumnsConfig,
  ParColumnsConfig,
  PencairanColumnsConfig,
  SettingsSection,
  UserProfile,
  ViewId,
} from '../types/branch';
import { normalizeNikText } from '../utils/authCrypto';
import {
  buildStableAdmChecklistKey,
  createGlobalStaffSessionFilter,
  getAccessibleRekapRows,
  getAdmChecklistEntry,
  getMonitoringRowFields,
  getParRowFields,
  getPencairanRowFields,
  getRekapCell,
  getSheetRowsCaseInsensitive,
  isMonitoringItemCompleted,
  isSummaryRow,
} from '../utils/excelParser';
import {
  formatDisplayUploadLabel,
  formatNumberID,
  formatRupiah,
  parseNumericValue,
} from '../utils/formatters';
import { hasValidParChangeRow } from '../utils/parTrafficAnalytics';

interface HomeViewProps {
  profile: UserProfile;
  branchName?: string;
  excelData: ExcelDataState;
  admChecklist: AdmChecklistMap;
  adminNotifications: AdminNotification[];
  cloudAccessStatus: 'GUEST' | 'ADMIN' | 'APPROVED' | 'PENDING' | 'REJECTED';
  canAccessSampling?: boolean;
  staffNaikParItems?: SharedNaikParItem[];
  staffNaikParMeta?: SharedNaikParMeta | null;
  onSaveStaffNaikParNotes?: (params: {
    itemId: string;
    safeKey: string;
    keterangan: string;
    rtl: string;
  }) => Promise<{ ok: boolean; syncedToCloud: boolean }>;
  managerAssignedTargets?: ManagerAssignedTarget[];
  monitoringColumns?: MonitoringColumnsConfig;
  parColumns?: ParColumnsConfig;
  pencairanColumns?: PencairanColumnsConfig;
  onNavigate: (view: ViewId) => void;
  onOpenSettingsSection: (section: SettingsSection) => void;
}

const EMPTY_HOME_ASSIGNED_TARGETS: ManagerAssignedTarget[] = [];
const EMPTY_STAFF_NAIK_PAR_ITEMS: SharedNaikParItem[] = [];

export function HomeView({
  profile,
  branchName,
  excelData,
  admChecklist,
  adminNotifications,
  cloudAccessStatus,
  canAccessSampling = false,
  staffNaikParItems = EMPTY_STAFF_NAIK_PAR_ITEMS,
  staffNaikParMeta = null,
  onSaveStaffNaikParNotes,
  managerAssignedTargets = EMPTY_HOME_ASSIGNED_TARGETS,
  monitoringColumns,
  parColumns,
  pencairanColumns,
  onNavigate,
  onOpenSettingsSection,
}: HomeViewProps) {
  const [naikParModalOpen, setNaikParModalOpen] = useState(false);
  const cleanBranchName = (branchName || '').trim();
  const sheets = excelData.sheets;
  const sessionFilter = useMemo(
    () => createGlobalStaffSessionFilter(profile, cloudAccessStatus),
    [profile, cloudAccessStatus]
  );

  const par = getSheetRowsCaseInsensitive(sheets, 'DETAIL PAR').filter((r) => {
    const {
      clientName: client,
      officerName: officer,
      ketPar,
      rawTotalBalance,
    } = getParRowFields(r, parColumns);
    if (isSummaryRow(client) || isSummaryRow(officer) || isSummaryRow(ketPar)) {
      return false;
    }
    if (!hasValidParChangeRow(ketPar, rawTotalBalance)) return false;
    return sessionFilter.matches(officer);
  });

  const pencairan = getSheetRowsCaseInsensitive(
    sheets,
    'DETAIL PENCAIRAN dan TPK'
  ).filter((r) => {
    const { namaAnggota: anggota, namaStaf: staf } = getPencairanRowFields(
      r,
      pencairanColumns
    );
    if (isSummaryRow(anggota)) return false;
    return sessionFilter.matches(staf);
  });

  const monitoring = getSheetRowsCaseInsensitive(sheets, 'DETAIL MONITORING')
    .map((r, idx) => {
      const {
        namaAnggota: anggota,
        center,
        namaStaf: staf,
        statusMonitoring,
      } = getMonitoringRowFields(r, monitoringColumns);
      const legacyKey = `MON_${idx}_${anggota}_${center}`.replace(
        /[^a-zA-Z0-9_]/g,
        '_'
      );
      const stableKey = buildStableAdmChecklistKey('Monitoring', anggota, center);
      const isDone = isMonitoringItemCompleted(
        statusMonitoring,
        getAdmChecklistEntry(admChecklist, stableKey, legacyKey)
      );
      return {
        anggota,
        staf,
        isDone,
      };
    })
    .filter(
      (item) => !isSummaryRow(item.anggota) && sessionFilter.matches(item.staf)
    );

  const monitoringOkeCount = monitoring.filter((item) => item.isDone).length;
  const monitoringRemainingCount = monitoring.length - monitoringOkeCount;

  const adm = getSheetRowsCaseInsensitive(sheets, 'ADM');

  const scopedBulanan = getAccessibleRekapRows(
    sheets,
    'BULANAN',
    profile,
    undefined,
    cloudAccessStatus
  );

  const osPerubahanBulanan = scopedBulanan.reduce(
    (sum, r) =>
      sum + parseNumericValue(getRekapCell(r, REKAP_COL_MAP.osPerubahan)),
    0
  );

  const validAdm = adm.filter((r) => {
    const cols = Array.isArray(r._cols) ? r._cols : [];
    const staf = String(
      cols[1] !== undefined && cols[1] !== ''
        ? cols[1]
        : r['NAMA STAF '] || r['NAMA STAF'] || r['Nama Staf'] || ''
    ).trim();
    const anggota = String(
      cols[2] !== undefined && cols[2] !== ''
        ? cols[2]
        : r['NAMA ANGGOTA '] || r['NAMA ANGGOTA'] || ''
    ).trim();
    return (
      staf !== '' &&
      anggota !== '' &&
      !isSummaryRow(anggota) &&
      sessionFilter.matches(staf)
    );
  });

  const netAgt = scopedBulanan.reduce(
    (sum, r) => sum + parseNumericValue(getRekapCell(r, REKAP_COL_MAP.agt)),
    0
  );

  const osPokokTpkBulanan = scopedBulanan.reduce(
    (sum, r) =>
      sum + parseNumericValue(getRekapCell(r, REKAP_COL_MAP.osPokokTpk)),
    0
  );
  const tpkAgtBulanan = scopedBulanan.reduce(
    (sum, r) => sum + parseNumericValue(getRekapCell(r, REKAP_COL_MAP.tpk)),
    0
  );

  const totalPoin = scopedBulanan.reduce(
    (sum, r) =>
      sum + parseNumericValue(getRekapCell(r, REKAP_COL_MAP.totalPoinStaf)),
    0
  );

  const isManagerOrAdmin = sessionFilter.canEditBranchConfig;
  const isTamuGuest = sessionFilter.isReadOnlyGuest;

  const activeTargetSummary = useMemo(() => {
    if (isTamuGuest) return null;

    if (isManagerOrAdmin) {
      if (managerAssignedTargets.length === 0) return null;
      return managerAssignedTargets.reduce(
        (acc, item) => ({
          netAnggota: acc.netAnggota + Math.max(0, Math.round(item.netAnggota || 0)),
          monitoring: acc.monitoring + Math.max(0, Math.round(item.monitoring || 0)),
          jumlahTpk: acc.jumlahTpk + Math.max(0, Math.round(item.jumlahTpk || 0)),
          nominalTpk: acc.nominalTpk + Math.max(0, Math.round(item.nominalTpk || 0)),
          pu: acc.pu + Math.max(0, Math.round(item.pu || 0)),
          outstandingPar:
            acc.outstandingPar - Math.abs(Math.round(item.outstandingPar || 0)),
        }),
        {
          netAnggota: 0,
          monitoring: 0,
          jumlahTpk: 0,
          nominalTpk: 0,
          pu: 0,
          outstandingPar: 0,
        }
      );
    }

    const myNormNik = normalizeNikText(profile.nik);
    const ownTarget = managerAssignedTargets.find(
      (item) =>
        (Boolean(myNormNik) &&
          myNormNik !== '-' &&
          normalizeNikText(item.staffNik) === myNormNik) ||
        sessionFilter.matches(item.staffName)
    );
    if (!ownTarget) return null;

    return {
      netAnggota: Math.max(0, Math.round(ownTarget.netAnggota || 0)),
      monitoring: Math.max(0, Math.round(ownTarget.monitoring || 0)),
      jumlahTpk: Math.max(0, Math.round(ownTarget.jumlahTpk || 0)),
      nominalTpk: Math.max(0, Math.round(ownTarget.nominalTpk || 0)),
      pu: Math.max(0, Math.round(ownTarget.pu || 0)),
      outstandingPar: -Math.abs(Math.round(ownTarget.outstandingPar || 0)),
    };
  }, [
    isTamuGuest,
    isManagerOrAdmin,
    managerAssignedTargets,
    profile.nik,
    sessionFilter,
  ]);

  const delinquencyProgress = useMemo(() => {
    if (!activeTargetSummary) return null;
    const targetAbs = Math.abs(activeTargetSummary.outstandingPar);
    if (osPerubahanBulanan > 0) {
      return { pct: 100, barClass: 'bg-[#FF6B6B]' };
    }
    if (osPerubahanBulanan < 0) {
      const pct =
        targetAbs > 0
          ? Math.min(100, Math.round((Math.abs(osPerubahanBulanan) / targetAbs) * 100))
          : 100;
      return { pct: Math.max(6, pct), barClass: 'bg-emerald-400' };
    }
    return { pct: 0, barClass: 'bg-emerald-400' };
  }, [activeTargetSummary, osPerubahanBulanan]);

  const netAnggotaProgress = useMemo(() => {
    if (!activeTargetSummary) return null;
    if (netAgt < 0) {
      return { pct: 100, barClass: 'bg-[#FF6B6B]' };
    }
    const targetNet = Math.max(0, activeTargetSummary.netAnggota);
    if (netAgt > 0) {
      const pct =
        targetNet > 0 ? Math.min(100, Math.round((netAgt / targetNet) * 100)) : 100;
      return { pct: Math.max(6, pct), barClass: 'bg-emerald-400' };
    }
    return { pct: 0, barClass: 'bg-emerald-400' };
  }, [activeTargetSummary, netAgt]);

  const monitoringProgress = useMemo(() => {
    if (!activeTargetSummary) return null;
    const targetMon = Math.max(0, activeTargetSummary.monitoring);
    if (monitoringOkeCount <= 0) {
      return { pct: 0, barClass: 'bg-emerald-400' };
    }
    const pct =
      targetMon > 0
        ? Math.min(100, Math.round((monitoringOkeCount / targetMon) * 100))
        : 100;
    return { pct: Math.max(6, pct), barClass: 'bg-emerald-400' };
  }, [activeTargetSummary, monitoringOkeCount]);

  const tpkProgress = useMemo(() => {
    if (!activeTargetSummary) return null;
    const targetNom = Math.max(0, activeTargetSummary.nominalTpk);
    const targetQty = Math.max(0, activeTargetSummary.jumlahTpk);
    let pct = 0;
    if (targetNom > 0) {
      pct = Math.min(100, Math.round((osPokokTpkBulanan / targetNom) * 100));
    } else if (targetQty > 0) {
      pct = Math.min(100, Math.round((tpkAgtBulanan / targetQty) * 100));
    } else if (osPokokTpkBulanan > 0 || tpkAgtBulanan > 0) {
      pct = 100;
    }
    return {
      pct: pct > 0 ? Math.max(6, pct) : 0,
      barClass: 'bg-emerald-400',
    };
  }, [activeTargetSummary, osPokokTpkBulanan, tpkAgtBulanan]);

  const lastUploadText = formatDisplayUploadLabel(excelData.uploadedAt);

  const menuCards: {
    id: ViewId;
    title: string;
    subtitle: string;
    icon: typeof TrendingUp;
    iconBoxClass: string;
    subtitleClass: string;
  }[] = [
    {
      id: 'progres',
      title: 'Progres',
      subtitle: 'Capaian bulanan & tahunan',
      icon: TrendingUp,
      iconBoxClass: 'bg-teal-50 text-[#0f5c63]',
      subtitleClass: 'text-slate-500',
    },
    {
      id: 'par',
      title: 'Detail PAR',
      subtitle: 'Lihat rincian PAR & perubahan',
      icon: FileSpreadsheet,
      iconBoxClass: 'bg-rose-50 text-rose-600',
      subtitleClass: 'text-slate-500',
    },
    {
      id: 'pencairan',
      title: 'Detail Pencairan',
      subtitle: 'Rincian realisasi pencairan & TPK',
      icon: CircleDollarSign,
      iconBoxClass: 'bg-cyan-50 text-[#0891b2]',
      subtitleClass: 'text-slate-500',
    },
    {
      id: 'adm',
      title: 'Detail Administrasi',
      subtitle: 'Cek kekurangan & monitoring',
      icon: ClipboardCheck,
      iconBoxClass: 'bg-amber-50 text-amber-600',
      subtitleClass: 'text-slate-500',
    },
    {
      id: 'lainlain',
      title: 'Target',
      subtitle: 'Input rencana target & laporan capaian',
      icon: LayoutGrid,
      iconBoxClass: 'bg-indigo-50 text-indigo-600',
      subtitleClass: 'text-slate-500',
    },
    {
      id: 'kalkulator',
      title: 'Kalkulator Pinjaman',
      subtitle: 'Lihat angsuran',
      icon: Calculator,
      iconBoxClass: 'bg-emerald-50 text-emerald-700',
      subtitleClass: 'text-slate-500',
    },
  ];

  return (
    <section className="animate-view space-y-6">
      {/* Hero Sambutan Bersih (Clean Canvas + Soft Mint Info Strip) */}
      <div className="space-y-4">
        <div className="space-y-1.5 max-w-2xl">
          <div className="text-lg sm:text-xl font-bold text-slate-900 font-display text-balance break-words">
            {cleanBranchName
              ? `Selamat datang di ${cleanBranchName}`
              : 'Selamat datang'}
          </div>
          <h1 className="text-2xl sm:text-4xl font-extrabold tracking-tight text-[#0f5c63] text-balance break-words font-display">
            {profile.name}
          </h1>
          <p className="text-xs sm:text-sm text-slate-600 leading-relaxed whitespace-pre-line max-w-xl pt-0.5">
            {profile.motivation}
          </p>
        </div>

        {/* Soft Mint Identity Bar */}
        <div className="rounded-xl bg-[#eaf6f7] px-4 py-3 flex flex-wrap items-center justify-between gap-2">
          <div className="text-sm font-bold text-[#0f5c63]">
            {profile.idTitle}
          </div>

          {!canAccessSampling && !isTamuGuest && staffNaikParItems.length > 0 && (
            <button
              type="button"
              onClick={() => setNaikParModalOpen(true)}
              aria-label={`Buka daftar Kenaikan PAR (${staffNaikParItems.length} anggota)`}
              className="inline-flex items-center gap-2 px-3 py-1.5 rounded-xl bg-rose-600 hover:bg-rose-700 active:scale-[0.98] text-white text-xs font-extrabold shadow-sm shadow-rose-600/25 transition-all cursor-pointer shrink-0"
            >
              <AlertCircle className="w-4 h-4 shrink-0" strokeWidth={2.2} />
              <span>Kenaikan PAR</span>
              <span className="px-1.5 py-0.5 rounded-md bg-white text-rose-700 text-[11px] font-extrabold tabular-nums leading-none">
                {staffNaikParItems.length}
              </span>
            </button>
          )}
        </div>
      </div>

      {/* Ringkasan Capaian (2x3 Grid Mobile, 3x2 Desktop, Opsi A Proporsional HP) */}
      <div className="space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-base sm:text-lg font-extrabold text-slate-900">
            Ringkasan capaian
          </h2>
          {excelData.fileName && (
            <span className="text-xs text-slate-500">
              Sumber:{' '}
              <strong className="text-[#0f5c63]">{excelData.fileName}</strong>
            </span>
          )}
        </div>

        <div className="grid grid-cols-2 lg:grid-cols-3 gap-3">
          {/* 1. Delinquency */}
          <button
            type="button"
            onClick={() => onNavigate('progres')}
            className="min-w-0 w-full text-left rounded-xl bg-teal-900 border border-teal-800/80 hover:bg-teal-800 active:bg-teal-800 hover:border-teal-400/50 active:border-teal-400/50 hover:shadow-md hover:shadow-teal-500/20 hover:-translate-y-0.5 active:scale-[0.98] text-white transition-all duration-200 ease-out cursor-pointer overflow-hidden flex flex-col justify-between focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-400"
          >
            <div className="p-3.5 sm:p-4 flex-1 min-w-0">
              <div className="text-xs sm:text-sm font-semibold text-white/95">
                Delinquency
              </div>
              <div
                className={`text-lg sm:text-xl font-bold leading-tight font-display tabular-nums break-words mt-1.5 ${
                  osPerubahanBulanan > 0
                    ? 'text-rose-300'
                    : osPerubahanBulanan < 0
                    ? 'text-emerald-300'
                    : 'text-white'
                }`}
              >
                {osPerubahanBulanan > 0
                  ? `+${formatRupiah(osPerubahanBulanan)}`
                  : osPerubahanBulanan < 0
                  ? `-${formatRupiah(Math.abs(osPerubahanBulanan))}`
                  : 'Rp 0'}
              </div>
              <div className="text-[11px] font-medium text-teal-100/90 mt-1">
                {osPerubahanBulanan > 0
                  ? 'PAR Naik'
                  : osPerubahanBulanan < 0
                  ? 'PAR Turun'
                  : 'Tetap'}
              </div>
            </div>
            {activeTargetSummary && delinquencyProgress && (
              <div className="bg-teal-950/65 px-3.5 py-2 border-t border-white/10 space-y-1.5 min-w-0">
                <div className="text-[10px] sm:text-[11px] font-medium text-teal-100/95 leading-snug break-words">
                  Target: -{formatRupiah(Math.abs(activeTargetSummary.outstandingPar))}
                </div>
                <div className="h-1.5 w-full rounded-full bg-white/15 overflow-hidden">
                  <div
                    className={`h-full rounded-full transition-all duration-300 ${delinquencyProgress.barClass}`}
                    style={{ width: `${delinquencyProgress.pct}%` }}
                  />
                </div>
              </div>
            )}
          </button>

          {/* 2. Net Anggota */}
          <button
            type="button"
            onClick={() => onNavigate('progres')}
            className="min-w-0 w-full text-left rounded-xl bg-teal-900 border border-teal-800/80 hover:bg-teal-800 active:bg-teal-800 hover:border-teal-400/50 active:border-teal-400/50 hover:shadow-md hover:shadow-teal-500/20 hover:-translate-y-0.5 active:scale-[0.98] text-white transition-all duration-200 ease-out cursor-pointer overflow-hidden flex flex-col justify-between focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-400"
          >
            <div className="p-3.5 sm:p-4 flex-1 min-w-0">
              <div className="text-xs sm:text-sm font-semibold text-white/95">
                Net Anggota
              </div>
              <div
                className={`text-lg sm:text-xl font-bold leading-tight font-display tabular-nums break-words mt-1.5 ${
                  netAgt > 0
                    ? 'text-emerald-300'
                    : netAgt < 0
                    ? 'text-rose-300'
                    : 'text-white'
                }`}
              >
                {netAgt > 0
                  ? `+${formatNumberID(netAgt)}`
                  : netAgt < 0
                  ? `-${formatNumberID(Math.abs(netAgt))}`
                  : '0'}{' '}
                <span className="text-sm sm:text-base font-semibold">Agt</span>
              </div>
              <div className="text-[11px] font-medium text-teal-100/90 mt-1">
                {netAgt > 0
                  ? 'Status: Naik'
                  : netAgt < 0
                  ? 'Status: Turun'
                  : 'Status: Tetap'}
              </div>
            </div>
            {activeTargetSummary && netAnggotaProgress && (
              <div className="bg-teal-950/65 px-3.5 py-2 border-t border-white/10 space-y-1.5 min-w-0">
                <div className="text-[10px] sm:text-[11px] font-medium text-teal-100/95 leading-snug break-words">
                  Target: +{formatNumberID(Math.max(0, activeTargetSummary.netAnggota))} Agt
                </div>
                <div className="h-1.5 w-full rounded-full bg-white/15 overflow-hidden">
                  <div
                    className={`h-full rounded-full transition-all duration-300 ${netAnggotaProgress.barClass}`}
                    style={{ width: `${netAnggotaProgress.pct}%` }}
                  />
                </div>
              </div>
            )}
          </button>

          {/* 3. Monitoring */}
          <button
            type="button"
            onClick={() => onNavigate('adm')}
            className="min-w-0 w-full text-left rounded-xl bg-teal-900 border border-teal-800/80 hover:bg-teal-800 active:bg-teal-800 hover:border-teal-400/50 active:border-teal-400/50 hover:shadow-md hover:shadow-teal-500/20 hover:-translate-y-0.5 active:scale-[0.98] text-white transition-all duration-200 ease-out cursor-pointer overflow-hidden flex flex-col justify-between focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-400"
          >
            <div className="p-3.5 sm:p-4 flex-1 min-w-0">
              <div className="text-xs sm:text-sm font-semibold text-white/95">
                Monitoring
              </div>
              <div className="text-lg sm:text-xl font-bold leading-tight font-display tabular-nums text-white break-words mt-1.5">
                {formatNumberID(monitoringRemainingCount)}
              </div>
              <div className="text-[11px] font-medium text-teal-100/90 mt-1">
                perlu dilengkapi ({formatNumberID(monitoringOkeCount)} selesai)
              </div>
            </div>
            {activeTargetSummary && monitoringProgress && (
              <div className="bg-teal-950/65 px-3.5 py-2 border-t border-white/10 space-y-1.5 min-w-0">
                <div className="text-[10px] sm:text-[11px] font-medium text-teal-100/95 leading-snug break-words">
                  Target: {formatNumberID(Math.max(0, activeTargetSummary.monitoring))} Selesai
                </div>
                <div className="h-1.5 w-full rounded-full bg-white/15 overflow-hidden">
                  <div
                    className={`h-full rounded-full transition-all duration-300 ${monitoringProgress.barClass}`}
                    style={{ width: `${monitoringProgress.pct}%` }}
                  />
                </div>
              </div>
            )}
          </button>

          {/* 4. Tpk */}
          <button
            type="button"
            onClick={() => onNavigate('progres')}
            className="min-w-0 w-full text-left rounded-xl bg-teal-900 border border-teal-800/80 hover:bg-teal-800 active:bg-teal-800 hover:border-teal-400/50 active:border-teal-400/50 hover:shadow-md hover:shadow-teal-500/20 hover:-translate-y-0.5 active:scale-[0.98] text-white transition-all duration-200 ease-out cursor-pointer overflow-hidden flex flex-col justify-between focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-400"
          >
            <div className="p-3.5 sm:p-4 flex-1 min-w-0">
              <div className="text-xs sm:text-sm font-semibold text-white/95">
                Tpk
              </div>
              <div className="text-lg sm:text-xl font-bold leading-tight font-display tabular-nums text-white break-words mt-1.5">
                {osPokokTpkBulanan > 0 ? formatRupiah(osPokokTpkBulanan) : 'Rp 0'}
              </div>
              <div className="text-[11px] tabular-nums font-medium text-teal-100/90 mt-1">
                {formatNumberID(tpkAgtBulanan)} Agt
              </div>
            </div>
            {activeTargetSummary && tpkProgress && (
              <div className="bg-teal-950/65 px-3.5 py-2 border-t border-white/10 space-y-1.5 min-w-0">
                <div className="text-[10px] sm:text-[11px] font-medium text-teal-100/95 leading-snug break-words">
                  Target: {formatNumberID(Math.max(0, activeTargetSummary.jumlahTpk))} Agt /{' '}
                  {formatRupiah(Math.max(0, activeTargetSummary.nominalTpk))}
                </div>
                <div className="h-1.5 w-full rounded-full bg-white/15 overflow-hidden">
                  <div
                    className={`h-full rounded-full transition-all duration-300 ${tpkProgress.barClass}`}
                    style={{ width: `${tpkProgress.pct}%` }}
                  />
                </div>
              </div>
            )}
          </button>

          {/* 5. Kekurangan Adm */}
          <button
            type="button"
            onClick={() => onNavigate('adm')}
            className="min-w-0 w-full text-left rounded-xl bg-teal-900 border border-teal-800/80 hover:bg-teal-800 active:bg-teal-800 hover:border-teal-400/50 active:border-teal-400/50 hover:shadow-md hover:shadow-teal-500/20 hover:-translate-y-0.5 active:scale-[0.98] text-white transition-all duration-200 ease-out cursor-pointer overflow-hidden flex flex-col justify-between focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-400"
          >
            <div className="p-3.5 sm:p-4 flex-1 min-w-0">
              <div className="text-xs sm:text-sm font-semibold text-white/95">
                Kekurangan Adm
              </div>
              <div className="text-lg sm:text-xl font-bold leading-tight font-display tabular-nums text-white break-words mt-1.5">
                {formatNumberID(validAdm.length)}{' '}
                <span className="text-sm sm:text-base font-semibold">berkas</span>
              </div>
              <div className="text-[11px] font-medium text-teal-100/90 mt-1">
                {validAdm.length > 0 ? 'Perlu dilengkapi' : 'Berkas lengkap'}
              </div>
            </div>
          </button>

          {/* 6. Capaian Poin */}
          <button
            type="button"
            onClick={() => onNavigate('progres')}
            className="min-w-0 w-full text-left rounded-xl bg-teal-900 border border-teal-800/80 hover:bg-teal-800 active:bg-teal-800 hover:border-teal-400/50 active:border-teal-400/50 hover:shadow-md hover:shadow-teal-500/20 hover:-translate-y-0.5 active:scale-[0.98] text-white transition-all duration-200 ease-out cursor-pointer overflow-hidden flex flex-col justify-between focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-400"
          >
            <div className="p-3.5 sm:p-4 flex-1 min-w-0">
              <div className="text-xs sm:text-sm font-semibold text-white/95">
                Capaian Poin
              </div>
              <div className="text-lg sm:text-xl font-bold leading-tight font-display tabular-nums text-white break-words mt-1.5">
                {formatNumberID(totalPoin)}
              </div>
              <div className="text-[11px] font-medium text-teal-100/90 mt-1">
                Akumulasi poin bulanan
              </div>
            </div>
          </button>
        </div>
      </div>

      {/* Menu Utama (2-Column Mobile Grid, 3-Column Desktop Grid) */}
      <div className="space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-base sm:text-lg font-extrabold text-slate-900">
            Menu Utama
          </h2>

          {!canAccessSampling && !isTamuGuest && staffNaikParItems.length > 0 && (
            <button
              type="button"
              onClick={() => setNaikParModalOpen(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-rose-50 hover:bg-rose-100 border border-rose-200 text-rose-700 text-xs font-extrabold transition-colors cursor-pointer"
            >
              <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" strokeWidth={2.2} />
              <span>Kenaikan PAR</span>
              <span className="px-1.5 py-0.5 rounded-md bg-rose-600 text-white text-[11px] font-bold tabular-nums leading-none">
                {staffNaikParItems.length}
              </span>
            </button>
          )}
        </div>

        {/* Kartu Ikon Merah Kenaikan PAR (Khusus Staf Lapangan saat ada kiriman Naik PAR) */}
        {!canAccessSampling && !isTamuGuest && staffNaikParItems.length > 0 && (
          <button
            type="button"
            onClick={() => setNaikParModalOpen(true)}
            className="group w-full text-left bg-rose-50/90 hover:bg-rose-600 active:bg-rose-700 border border-rose-200 border-l-4 border-l-rose-600 rounded-2xl p-4 sm:p-4.5 transition-all duration-200 ease-out hover:-translate-y-0.5 hover:shadow-lg hover:shadow-rose-600/20 active:scale-[0.99] cursor-pointer flex items-center justify-between gap-3.5 shadow-xs focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-rose-600"
          >
            <div className="flex items-center gap-3.5 min-w-0">
              <div className="relative w-11 h-11 rounded-xl bg-rose-600 text-white group-hover:bg-white/20 flex items-center justify-center shrink-0 transition-colors">
                <AlertCircle className="w-5 h-5" strokeWidth={2.2} />
                <span className="absolute -top-1.5 -right-1.5 min-w-[20px] h-5 px-1 rounded-full bg-rose-700 group-hover:bg-white group-hover:text-rose-700 text-white text-[11px] font-extrabold tabular-nums flex items-center justify-center border-2 border-rose-50">
                  {staffNaikParItems.length}
                </span>
              </div>
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-extrabold text-sm sm:text-base text-rose-900 group-hover:text-white leading-snug font-display transition-colors">
                    Kenaikan PAR ({staffNaikParItems.length} Anggota)
                  </span>
                </div>
                <div className="text-xs text-rose-700/90 group-hover:text-rose-100 leading-snug mt-0.5 transition-colors">
                  Total OS{' '}
                  <strong className="tabular-nums">
                    {formatRupiah(
                      staffNaikParItems.reduce(
                        (sum, it) => sum + (Number(it.jumlahOs) || 0),
                        0
                      )
                    )}
                  </strong>{' '}
                  · Klik untuk lihat rincian &amp; isi Keterangan Manual / RTL
                </div>
              </div>
            </div>
            <div className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-rose-600 text-white group-hover:bg-white/20 font-bold text-xs shrink-0 transition-colors">
              <span className="hidden sm:inline">Buka Rincian</span>
              <ArrowRight className="w-4 h-4" />
            </div>
          </button>
        )}

        <div className="grid grid-cols-2 lg:grid-cols-3 gap-3">
          {menuCards
            .filter((card) => !(isTamuGuest && card.id === 'lainlain'))
            .map((card) => {
            const Icon = card.icon;
            return (
              <button
                key={card.id}
                type="button"
                onClick={() => onNavigate(card.id)}
                className="group text-left bg-white border border-slate-200 hover:bg-teal-900 active:bg-teal-900 hover:border-teal-800 active:border-teal-800 rounded-2xl p-4 sm:p-5 transition-all duration-200 ease-out hover:-translate-y-1 hover:shadow-lg hover:shadow-teal-900/20 active:scale-[0.98] cursor-pointer flex flex-col items-start justify-between gap-3.5 min-h-[124px] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-800"
              >
                <div
                  className={`w-11 h-11 rounded-xl ${card.iconBoxClass} group-hover:bg-white/15 group-active:bg-white/15 group-hover:text-white group-active:text-white flex items-center justify-center shrink-0 transition-all duration-200 ease-out group-hover:scale-105`}
                >
                  <Icon className="w-5 h-5" />
                </div>
                <div className="w-full min-w-0 space-y-0.5">
                  <div className="font-bold text-sm sm:text-base text-slate-900 group-hover:text-white group-active:text-white leading-snug font-display transition-colors duration-200">
                    {card.title}
                  </div>
                  <div
                    className={`text-xs leading-snug line-clamp-2 ${card.subtitleClass} group-hover:text-teal-100/90 group-active:text-teal-100/90 transition-colors duration-200`}
                  >
                    {card.subtitle}
                  </div>
                </div>
              </button>
            );
          })}
        </div>

        {/* Kartu Berdampingan: Analisa Progres & Sampling */}
        <div
          className={
            canAccessSampling
              ? 'grid grid-cols-1 sm:grid-cols-2 gap-3'
              : 'grid grid-cols-1 gap-3'
          }
        >
          {/* Pintasan Analisa Progres */}
          <button
            type="button"
            onClick={() => onNavigate('analisa')}
            className="group w-full h-full text-left bg-white border border-slate-200 border-l-4 border-l-teal-800 hover:bg-teal-900 active:bg-teal-900 hover:border-teal-800 active:border-teal-800 rounded-2xl p-4 sm:p-5 transition-all duration-200 ease-out hover:-translate-y-1 hover:shadow-lg hover:shadow-teal-900/20 active:scale-[0.99] cursor-pointer flex items-center justify-between gap-3.5 shadow-xs focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-800"
          >
            <div className="flex items-center gap-3.5 min-w-0">
              <div className="w-11 h-11 rounded-xl bg-teal-50 text-[#0f5c63] group-hover:bg-white/15 group-active:bg-white/15 group-hover:text-white group-active:text-white flex items-center justify-center shrink-0 transition-all duration-200 ease-out group-hover:scale-105">
                <Activity className="w-5 h-5" />
              </div>
              <div className="min-w-0">
                <div className="font-bold text-sm sm:text-base text-slate-900 group-hover:text-white group-active:text-white leading-snug font-display transition-colors duration-200">
                  Analisa Progres
                </div>
                <div className="text-xs text-slate-500 group-hover:text-teal-100/90 group-active:text-teal-100/90 transition-colors duration-200 line-clamp-1">
                  Evaluasi capaian &amp; rekomendasi cabang
                </div>
              </div>
            </div>
            <div className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-teal-50 text-[#0f5c63] font-bold text-xs shrink-0 group-hover:bg-white/15 group-active:bg-white/15 group-hover:text-white group-active:text-white transition-colors duration-200">
              <span className="hidden lg:inline">Buka</span>
              <ArrowRight className="w-4 h-4" />
            </div>
          </button>

          {/* Menu Sampling (Hanya Manajer Cabang, ASMEN, FSA, dan MSA) */}
          {canAccessSampling && (
            <button
              type="button"
              onClick={() => onNavigate('sampling')}
              className="group w-full h-full text-left bg-white border border-slate-200 border-l-4 border-l-teal-600 hover:bg-teal-900 active:bg-teal-900 hover:border-teal-800 active:border-teal-800 rounded-2xl p-4 sm:p-5 transition-all duration-200 ease-out hover:-translate-y-1 hover:shadow-lg hover:shadow-teal-900/20 active:scale-[0.99] cursor-pointer flex items-center justify-between gap-3.5 shadow-xs focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-800"
            >
              <div className="flex items-center gap-3.5 min-w-0">
                <div className="w-11 h-11 rounded-xl bg-teal-50 text-teal-700 group-hover:bg-white/15 group-active:bg-white/15 group-hover:text-white group-active:text-white flex items-center justify-center shrink-0 transition-all duration-200 ease-out group-hover:scale-105">
                  <FileText className="w-5 h-5" />
                </div>
                <div className="min-w-0">
                  <div className="font-bold text-sm sm:text-base text-slate-900 group-hover:text-white group-active:text-white leading-snug font-display transition-colors duration-200">
                    Sampling
                  </div>
                  <div className="text-xs text-slate-500 group-hover:text-teal-100/90 group-active:text-teal-100/90 transition-colors duration-200 line-clamp-1">
                    Sampling PAR, Tabungan &amp; CTR NOL
                  </div>
                </div>
              </div>
              <div className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-teal-50 text-teal-700 font-bold text-xs shrink-0 group-hover:bg-white/15 group-active:bg-white/15 group-hover:text-white group-active:text-white transition-colors duration-200">
                <span className="hidden lg:inline">Buka</span>
                <ArrowRight className="w-4 h-4" />
              </div>
            </button>
          )}
        </div>
      </div>

      {/* Informasi Terbaru Bottom Banner */}
      <div className="space-y-3">
        <div className="rounded-xl bg-[#0f5c63] text-white p-4 sm:p-5 flex items-center justify-between gap-3 sm:gap-4">
          <div className="space-y-1 min-w-0 border-l-4 border-[#22d3ee] pl-3">
            <div className="text-xs sm:text-sm text-cyan-100/90 leading-relaxed">
              {lastUploadText ? (
                <span>
                  Update: <strong>{lastUploadText}</strong>
                  {excelData.sharedAtLabel ? (
                    <span> · Dibagikan ke staf: <strong>{excelData.sharedAtLabel}</strong></span>
                  ) : excelData.fileName ? (
                    <span> · <strong className="text-amber-200">Belum dibagikan ke staf</strong></span>
                  ) : null}
                </span>
              ) : (
                <span>Belum ada file yang diupload.</span>
              )}
            </div>
            <div className="text-base font-extrabold text-white font-display">
              Informasi terbaru
            </div>
          </div>

          {(!isTamuGuest || (isManagerOrAdmin && adminNotifications.length > 0)) && (
            <button
              type="button"
              onClick={() => {
                if (isManagerOrAdmin && adminNotifications.length > 0) {
                  onOpenSettingsSection('notif');
                } else if (!isTamuGuest) {
                  onNavigate('lainlain');
                }
              }}
              className="px-4 sm:px-5 py-2.5 rounded-lg bg-[#0891b2] hover:bg-[#0e7490] text-white font-bold text-xs tracking-wide uppercase transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              TERBARU
            </button>
          )}
        </div>

        {isManagerOrAdmin && adminNotifications.length > 0 && (
          <div className="bg-white rounded-xl p-4 border border-slate-200 space-y-2.5">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-[#0f5c63]">
                Notifikasi Penyelesaian Staf ({adminNotifications.length})
              </span>
              <button
                type="button"
                onClick={() => onOpenSettingsSection('notif')}
                className="text-xs font-semibold text-[#0f5c63] hover:underline cursor-pointer"
              >
                Lihat Semua
              </button>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
              {adminNotifications.slice(0, 2).map((n) => (
                <div
                  key={n.id}
                  className="p-3 rounded-xl bg-[#eaf6f7] border border-teal-200/70 text-xs text-slate-700"
                >
                  <div className="font-bold text-[#0f5c63]">
                    Selesai · {n.category}: {n.anggota} (Ctr {n.center || '-'})
                  </div>
                  <div className="text-slate-600 mt-0.5">
                    Staf: <strong>{n.staffName}</strong> · Ket:{' '}
                    <strong>
                      {n.manualNote || n.systemNote || 'Sudah dikerjakan'}
                    </strong>{' '}
                    · <span className="font-mono text-slate-500">{n.time}</span>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
      {/* Modal Daftar Kenaikan PAR Staf */}
      {!canAccessSampling && !isTamuGuest && (
        <StaffNaikParModal
          open={naikParModalOpen}
          staffDisplayName={profile.name || profile.assignedStaff || 'Staf'}
          items={staffNaikParItems}
          meta={staffNaikParMeta}
          onSaveItemNotes={async (params) => {
            if (!onSaveStaffNaikParNotes) {
              return { ok: false, syncedToCloud: false };
            }
            return onSaveStaffNaikParNotes(params);
          }}
          onClose={() => setNaikParModalOpen(false)}
        />
      )}
    </section>
  );
}

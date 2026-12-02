import {
  Calculator,
  CircleDollarSign,
  ClipboardCheck,
  FileSpreadsheet,
  LayoutGrid,
  TrendingUp,
} from 'lucide-react';
import { REKAP_COL_MAP } from '../constants/loanMargins';
import type {
  AdminNotification,
  ExcelDataState,
  SettingsSection,
  UserProfile,
  ViewId,
} from '../types/branch';
import {
  getAccessibleRekapRows,
  getRekapCell,
  getStaffAccessFilter,
  isManagerOrAdminProfile,
  matchesStaffFilter,
} from '../utils/excelParser';
import {
  formatDisplayUploadLabel,
  formatNumberID,
  formatRupiah,
  parseNumericValue,
} from '../utils/formatters';

interface HomeViewProps {
  profile: UserProfile;
  excelData: ExcelDataState;
  adminNotifications: AdminNotification[];
  cloudAccessStatus: 'GUEST' | 'ADMIN' | 'APPROVED' | 'PENDING' | 'REJECTED';
  onNavigate: (view: ViewId) => void;
  onOpenSettingsSection: (section: SettingsSection) => void;
}

export function HomeView({
  profile,
  excelData,
  adminNotifications,
  cloudAccessStatus,
  onNavigate,
  onOpenSettingsSection,
}: HomeViewProps) {
  const sheets = excelData.sheets;
  const staffFilterName = getStaffAccessFilter(profile);

  const par = (sheets['DETAIL PAR'] || []).filter((r) => {
    const cols = Array.isArray(r._cols) ? r._cols : [];
    const client = String(
      cols[4] !== undefined && cols[4] !== '' ? cols[4] : r['Client Name'] || ''
    ).trim();
    if (!client || client.toUpperCase() === 'TOTAL') return false;
    const officer = String(
      cols[38] !== undefined && cols[38] !== ''
        ? cols[38]
        : r['Officer Name'] || r['OFFICER NAME'] || r['Nama Staf'] || r['NAMA STAF'] || ''
    ).trim();
    return matchesStaffFilter(officer, staffFilterName);
  });

  const pencairan = (sheets['DETAIL PENCAIRAN DAN TPK'] || []).filter((r) => {
    const cols = Array.isArray(r._cols) ? r._cols : [];
    const anggota = String(
      cols[5] !== undefined && cols[5] !== '' ? cols[5] : r['Nama Anggota'] || ''
    ).trim();
    if (!anggota || anggota.toUpperCase() === 'TOTAL') return false;
    const staf = String(
      cols[6] !== undefined && cols[6] !== ''
        ? cols[6]
        : r['Officer Name'] || r['OFFICER NAME'] || r['Nama Staf'] || r['NAMA STAF'] || ''
    ).trim();
    return matchesStaffFilter(staf, staffFilterName);
  });

  const monitoring = (sheets['DETAIL MONITORING'] || []).filter((r) => {
    const cols = Array.isArray(r._cols) ? r._cols : [];
    const anggota = String(
      cols[4] !== undefined && cols[4] !== '' ? cols[4] : r['Nama Anggota'] || ''
    ).trim();
    if (!anggota || anggota.toUpperCase() === 'TOTAL') return false;
    const staf = String(
      cols[13] !== undefined && cols[13] !== ''
        ? cols[13]
        : r['Nama Staf'] || r['NAMA STAF'] || r['Officer Name'] || ''
    ).trim();
    return matchesStaffFilter(staf, staffFilterName);
  });

  const adm = sheets['ADM'] || [];

  const scopedBulanan = getAccessibleRekapRows(sheets, 'BULANAN', profile);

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
      matchesStaffFilter(staf, staffFilterName)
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

  const isManagerOrAdmin = isManagerOrAdminProfile(profile, cloudAccessStatus);

  const lastUploadText = formatDisplayUploadLabel(excelData.uploadedAt);

  const menuCards: {
    id: ViewId;
    title: string;
    subtitle: string;
    icon: typeof TrendingUp;
    iconBoxClass: string;
    cardClass: string;
    subtitleClass: string;
  }[] = [
    {
      id: 'progres',
      title: 'Progres',
      subtitle: 'Capaian bulanan & tahunan',
      icon: TrendingUp,
      iconBoxClass: 'bg-teal-50 text-[#0f5c63]',
      cardClass: 'border-slate-200/80 hover:border-teal-300',
      subtitleClass: 'text-slate-500',
    },
    {
      id: 'pencairan',
      title: 'Detail Pencairan',
      subtitle: 'Rincian realisasi pencairan & TPK',
      icon: CircleDollarSign,
      iconBoxClass: 'bg-cyan-50 text-[#0891b2]',
      cardClass: 'border-slate-200/80 hover:border-cyan-300',
      subtitleClass: 'text-slate-500',
    },
    {
      id: 'par',
      title: 'Detail PAR',
      subtitle: 'Lihat rincian PAR & perubahan',
      icon: FileSpreadsheet,
      iconBoxClass: 'bg-rose-50 text-rose-600',
      cardClass: 'border-slate-200/80 hover:border-rose-200',
      subtitleClass: 'text-slate-500',
    },
    {
      id: 'kalkulator',
      title: 'Kalkulator Pinjaman',
      subtitle: 'Lihat angsuran',
      icon: Calculator,
      iconBoxClass: 'bg-[#0f5c63] text-white',
      cardClass: 'border-teal-400/80 hover:border-[#0f5c63]',
      subtitleClass: 'text-[#0f5c63] font-semibold',
    },
    {
      id: 'adm',
      title: 'Detail Administrasi',
      subtitle: 'Cek kekurangan & monitoring',
      icon: ClipboardCheck,
      iconBoxClass: 'bg-amber-50 text-amber-600',
      cardClass: 'border-slate-200/80 hover:border-amber-200',
      subtitleClass: 'text-slate-500',
    },
    {
      id: 'lainlain',
      title: 'Lain - Lain',
      subtitle: 'Catatan cabang & data tambahan',
      icon: LayoutGrid,
      iconBoxClass: 'bg-indigo-50 text-indigo-600',
      cardClass: 'border-slate-200/80 hover:border-indigo-200',
      subtitleClass: 'text-slate-500',
    },
  ];

  return (
    <section className="animate-view space-y-6">
      {/* Hero Sambutan Bersih (Clean Canvas + Soft Mint Info Strip) */}
      <div className="space-y-4">
        <div className="space-y-1.5 max-w-2xl">
          <div className="text-lg sm:text-xl font-bold text-slate-900 font-display">
            Selamat datang
          </div>
          <h1 className="text-2xl sm:text-4xl font-extrabold tracking-tight text-[#0f5c63] text-balance font-display">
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
        </div>
      </div>

      {/* Ringkasan Capaian (2x3 Grid Mobile, 3x2 Desktop, Forest Green Cards) */}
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
            className="text-left rounded-xl p-4 bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors cursor-pointer min-h-[96px] flex flex-col justify-between"
          >
            <div className="text-xs sm:text-sm font-semibold text-white/95">
              Delinquency
            </div>
            <div
              className={`text-2xl sm:text-3xl font-extrabold font-display tabular-nums mt-1 ${
                osPerubahanBulanan > 0 ? 'text-[#FF6B6B]' : 'text-white'
              }`}
            >
              {osPerubahanBulanan > 0
                ? `+${formatNumberID(osPerubahanBulanan)}`
                : osPerubahanBulanan < 0
                ? `-${formatNumberID(Math.abs(osPerubahanBulanan))}`
                : '0'}
            </div>
            <div className="text-[11px] font-medium text-cyan-100/85 mt-0.5">
              {osPerubahanBulanan > 0
                ? 'PAR Naik'
                : osPerubahanBulanan < 0
                ? 'PAR Turun'
                : 'Tetap'}
            </div>
          </button>

          {/* 2. Net Anggota */}
          <button
            type="button"
            onClick={() => onNavigate('progres')}
            className="text-left rounded-xl p-4 bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors cursor-pointer min-h-[96px] flex flex-col justify-between"
          >
            <div className="text-xs sm:text-sm font-semibold text-white/95">
              Net Anggota
            </div>
            <div
              className={`text-2xl sm:text-3xl font-extrabold font-display tabular-nums mt-1 ${
                netAgt < 0 ? 'text-[#FF6B6B]' : 'text-white'
              }`}
            >
              {netAgt > 0
                ? `+${formatNumberID(netAgt)}`
                : netAgt < 0
                ? `-${formatNumberID(Math.abs(netAgt))}`
                : '0'}{' '}
              <span className="text-base sm:text-lg font-bold">Agt</span>
            </div>
            <div className="text-[11px] font-medium text-cyan-100/85 mt-0.5">
              {netAgt > 0
                ? 'Status: Naik'
                : netAgt < 0
                ? 'Status: Turun'
                : 'Status: Tetap'}
            </div>
          </button>

          {/* 3. Monitoring */}
          <button
            type="button"
            onClick={() => onNavigate('adm')}
            className="text-left rounded-xl p-4 bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors cursor-pointer min-h-[96px] flex flex-col justify-between"
          >
            <div className="text-xs sm:text-sm font-semibold text-white/95">
              Monitoring
            </div>
            <div className="text-2xl sm:text-3xl font-extrabold font-display tabular-nums text-white mt-1">
              {formatNumberID(monitoring.length)}
            </div>
            <div className="text-[11px] font-medium text-cyan-100/85 mt-0.5">
              Perlu dilengkapi
            </div>
          </button>

          {/* 4. Tpk */}
          <button
            type="button"
            onClick={() => onNavigate('progres')}
            className="text-left rounded-xl p-4 bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors cursor-pointer min-h-[96px] flex flex-col justify-between"
          >
            <div className="text-xs sm:text-sm font-semibold text-white/95">
              Tpk
            </div>
            <div className="text-xl sm:text-2xl font-extrabold font-display tabular-nums text-white mt-1 truncate">
              {osPokokTpkBulanan > 0 ? formatRupiah(osPokokTpkBulanan) : '0'}
            </div>
            <div className="text-[11px] tabular-nums font-medium text-cyan-100/85 mt-0.5">
              {formatNumberID(tpkAgtBulanan)} Agt
            </div>
          </button>

          {/* 5. Kekurangan Adm */}
          <button
            type="button"
            onClick={() => onNavigate('adm')}
            className="text-left rounded-xl p-4 bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors cursor-pointer min-h-[96px] flex flex-col justify-between"
          >
            <div className="text-xs sm:text-sm font-semibold text-white/95">
              Kekurangan Adm
            </div>
            <div className="text-2xl sm:text-3xl font-extrabold font-display tabular-nums text-white mt-1">
              {formatNumberID(validAdm.length)}{' '}
              <span className="text-sm sm:text-base font-bold">berkas</span>
            </div>
            <div className="text-[11px] font-medium text-cyan-100/85 mt-0.5">
              {validAdm.length > 0 ? 'Perlu dilengkapi' : 'Berkas lengkap'}
            </div>
          </button>

          {/* 6. Capaian Poin */}
          <button
            type="button"
            onClick={() => onNavigate('progres')}
            className="text-left rounded-xl p-4 bg-[#0f5c63] hover:bg-[#0b474d] text-white transition-colors cursor-pointer min-h-[96px] flex flex-col justify-between"
          >
            <div className="text-xs sm:text-sm font-semibold text-white/95">
              Capaian Poin
            </div>
            <div className="text-2xl sm:text-3xl font-extrabold font-display tabular-nums text-white mt-1">
              {formatNumberID(totalPoin)}
            </div>
            <div className="text-[11px] font-medium text-cyan-100/85 mt-0.5">
              Akumulasi poin bulanan
            </div>
          </button>
        </div>
      </div>

      {/* Menu Utama (2-Column Mobile Grid, 3-Column Desktop Grid) */}
      <div className="space-y-3">
        <h2 className="text-base sm:text-lg font-extrabold text-slate-900">
          Menu Utama
        </h2>
        <div className="grid grid-cols-2 lg:grid-cols-3 gap-3">
          {menuCards.map((card) => {
            const Icon = card.icon;
            return (
              <button
                key={card.id}
                type="button"
                onClick={() => onNavigate(card.id)}
                className={`group text-left bg-white border ${card.cardClass} rounded-2xl p-4 sm:p-5 transition-all duration-150 active:scale-[0.98] cursor-pointer flex flex-col items-start justify-between gap-3.5 min-h-[124px] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#0f5c63]`}
              >
                <div
                  className={`w-11 h-11 rounded-xl ${card.iconBoxClass} flex items-center justify-center shrink-0 transition-transform duration-150 group-hover:scale-105`}
                >
                  <Icon className="w-5 h-5" />
                </div>
                <div className="w-full min-w-0 space-y-0.5">
                  <div className="font-bold text-sm sm:text-base text-slate-900 leading-snug font-display">
                    {card.title}
                  </div>
                  <div
                    className={`text-xs leading-snug line-clamp-2 ${card.subtitleClass}`}
                  >
                    {card.subtitle}
                  </div>
                </div>
              </button>
            );
          })}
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
                  {excelData.sharedAtLabel && (
                    <span> · Dibagikan ke staf: <strong>{excelData.sharedAtLabel}</strong></span>
                  )}
                </span>
              ) : (
                <span>Belum ada file yang diupload.</span>
              )}
            </div>
            <div className="text-base font-extrabold text-white font-display">
              Informasi terbaru
            </div>
          </div>

          <button
            type="button"
            onClick={() => {
              if (isManagerOrAdmin && adminNotifications.length > 0) {
                onOpenSettingsSection('notif');
              } else {
                onNavigate('lainlain');
              }
            }}
            className="px-4 sm:px-5 py-2.5 rounded-lg bg-[#0891b2] hover:bg-[#0e7490] text-white font-bold text-xs tracking-wide uppercase transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            TERBARU
          </button>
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
    </section>
  );
}

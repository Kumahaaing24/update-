import { useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  CheckCircle2,
  Download,
  HardDrive,
  RefreshCw,
  Smartphone,
  Sparkles,
  Wifi,
  WifiOff,
  X,
} from 'lucide-react';
import {
  useOnlineStatus,
  usePWAInstall,
  usePWAOfflineStatus,
} from '../hooks/usePWAInstall';

interface PWAInstallButtonProps {
  variant?: 'hero' | 'settings';
}

export function PWAInstallButton({ variant = 'hero' }: PWAInstallButtonProps) {
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();
  const [showGuide, setShowGuide] = useState(false);

  const openGuide = () => {
    setShowGuide(true);
    window.history.pushState({ __myBranchGuideModal: true }, '');
  };

  const closeGuide = () => {
    if (window.history.state?.__myBranchGuideModal) {
      window.history.back();
    } else {
      setShowGuide(false);
    }
  };

  useEffect(() => {
    if (!showGuide) return;
    const handlePopState = () => {
      if (!window.history.state?.__myBranchGuideModal) {
        setShowGuide(false);
      }
    };
    window.addEventListener('popstate', handlePopState);
    return () => window.removeEventListener('popstate', handlePopState);
  }, [showGuide]);

  if (isInstalled) {
    return null;
  }

  const buttonClass =
    variant === 'hero'
      ? 'inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-[#eaf6f7] hover:bg-[#d8eef0] border border-[#0f5c63]/20 text-[#0f5c63] text-xs sm:text-sm font-bold transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[42px]'
      : 'w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] text-white text-xs sm:text-sm font-bold transition-colors whitespace-nowrap shrink-0 cursor-pointer min-h-[42px]';

  if (isInstallable) {
    return (
      <button type="button" onClick={install} className={buttonClass}>
        <Download className="w-4 h-4" />
        <span>Install App / Tambahkan ke Layar Utama</span>
      </button>
    );
  }

  return (
    <>
      <button
        type="button"
        onClick={openGuide}
        className={buttonClass}
      >
        <Smartphone className="w-4 h-4" />
        <span>
          {isIOS
            ? 'Instal Offline di iPhone / iPad'
            : 'Install App / Tambahkan ke Layar Utama'}
        </span>
      </button>

      {showGuide &&
        createPortal(
          <div
            className="fixed inset-0 z-50 flex items-center justify-center p-3"
            role="dialog"
            aria-modal="true"
            aria-label="Panduan Instalasi Aplikasi"
          >
            <div className="w-full max-w-md max-h-[85vh] overflow-y-auto overflow-x-hidden bg-white border border-slate-200 shadow-2xl rounded-2xl p-6 space-y-4 text-slate-900 animate-view">
            <div className="flex items-center justify-between">
              <h3 className="text-base font-extrabold text-slate-900">
                {isIOS
                  ? 'Instal MY BRANCH di iPhone / iPad'
                  : 'Instal MY BRANCH di Android / Desktop'}
              </h3>
              <button
                type="button"
                onClick={closeGuide}
                className="p-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-600 cursor-pointer"
                aria-label="Tutup panduan"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {isIOS ? (
              <ol className="text-xs sm:text-sm text-slate-600 space-y-2 list-decimal pl-4 leading-relaxed">
                <li>
                  Buka aplikasi ini di browser <strong>Safari</strong>.
                </li>
                <li>
                  Ketuk tombol <strong>Share (Bagikan)</strong> di toolbar
                  bawah Safari.
                </li>
                <li>
                  Pilih{' '}
                  <strong>Add to Home Screen / Tambah ke Layar Utama</strong>,
                  lalu ketuk <strong>Add</strong> agar dapat dipakai offline.
                </li>
              </ol>
            ) : (
              <ol className="text-xs sm:text-sm text-slate-600 space-y-2 list-decimal pl-4 leading-relaxed">
                <li>
                  Buka tautan aplikasi ini di browser{' '}
                  <strong>Google Chrome</strong> atau <strong>Edge</strong>.
                </li>
                <li>
                  Ketuk ikon menu titik tiga (⋮) di pojok kanan atas browser.
                </li>
                <li>
                  Pilih{' '}
                  <strong>Install app / Tambahkan ke layar utama</strong> agar
                  ikon <strong>MY BRANCH</strong> muncul di HP dan tetap aktif
                  tanpa internet.
                </li>
              </ol>
            )}

            <button
              type="button"
              onClick={closeGuide}
              className="w-full py-2.5 rounded-xl bg-teal-700 hover:bg-teal-800 text-white text-xs sm:text-sm font-bold transition-colors cursor-pointer"
            >
              Mengerti
            </button>
          </div>
        </div>,
          document.body
        )}
    </>
  );
}

export function OfflineReadinessBadge() {
  const { isOnline, isOfflineReady, hasPendingUpdate, isUpdating, applyUpdate } =
    usePWAOfflineStatus();

  return (
    <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
      <div
        className={`inline-flex items-center gap-1.5 text-[11px] font-bold px-2.5 py-1 rounded-lg border ${
          isOfflineReady
            ? 'bg-white text-[#0f5c63] border-teal-200'
            : 'bg-white text-slate-600 border-slate-200'
        }`}
      >
        <CheckCircle2 className="w-3.5 h-3.5 shrink-0 text-[#0f5c63]" />
        <span>
          {isOfflineReady
            ? 'Mode Offline PWA Siap (Cache & Data Tersimpan)'
            : 'Menyiapkan Cache Offline PWA...'}
        </span>
      </div>

      {isOnline && hasPendingUpdate ? (
        <button
          type="button"
          disabled={isUpdating}
          onClick={() => void applyUpdate()}
          className="inline-flex items-center gap-1 text-[11px] font-bold px-2.5 py-1 rounded-lg bg-[#0f5c63] text-white hover:bg-[#0b474d] disabled:opacity-75 cursor-pointer"
        >
          <RefreshCw
            className={`w-3 h-3 ${isUpdating ? 'animate-spin' : ''}`}
          />
          <span>
            {isUpdating ? 'Memperbarui aplikasi...' : 'Update Sekarang'}
          </span>
        </button>
      ) : (
        <span className="text-[11px] font-semibold text-slate-500 inline-flex items-center gap-1">
          {isOnline ? (
            <>
              <Wifi className="w-3 h-3 text-teal-700" />
              <span>Online</span>
            </>
          ) : (
            <>
              <WifiOff className="w-3 h-3 text-amber-600" />
              <span>Offline</span>
            </>
          )}
        </span>
      )}
    </div>
  );
}

interface AppUpdateBannerProps {
  visible: boolean;
  isUpdating: boolean;
  onUpdate: () => void;
  onDismiss: () => void;
}

export function AppUpdateBanner({
  visible,
  isUpdating,
  onUpdate,
  onDismiss,
}: AppUpdateBannerProps) {
  if (!visible) return null;

  return (
    <div
      role="status"
      aria-live="polite"
      className="rounded-2xl border border-teal-300/80 bg-gradient-to-r from-[#e6f6f7] via-[#f2fbfb] to-amber-50/90 px-3.5 py-3 sm:px-4 sm:py-3 shadow-sm animate-view"
    >
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5 sm:gap-4">
        <div className="flex items-start sm:items-center gap-2.5 min-w-0">
          <span className="w-8 h-8 rounded-xl bg-amber-100 border border-amber-200/90 text-amber-700 flex items-center justify-center shrink-0 mt-0.5 sm:mt-0">
            {isUpdating ? (
              <RefreshCw className="w-4 h-4 animate-spin text-[#0f5c63]" />
            ) : (
              <Sparkles className="w-4 h-4" />
            )}
          </span>
          <p className="text-xs sm:text-sm leading-snug text-slate-700">
            <strong className="font-extrabold text-[#0f5c63]">
              Update Tersedia
            </strong>{' '}
            <span className="text-slate-400 font-bold" aria-hidden="true">
              ·
            </span>{' '}
            <span className="font-medium text-slate-700">
              Versi terbaru mY Branch. siap digunakan.
            </span>
          </p>
        </div>

        <div className="flex items-center justify-end gap-2 shrink-0">
          <button
            type="button"
            disabled={isUpdating}
            onClick={onUpdate}
            className="flex-1 sm:flex-none inline-flex items-center justify-center gap-1.5 min-h-[38px] px-3.5 py-2 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] active:scale-[0.98] disabled:opacity-80 disabled:cursor-wait text-white text-xs sm:text-sm font-extrabold shadow-xs transition-all cursor-pointer whitespace-nowrap"
          >
            <RefreshCw
              className={`w-3.5 h-3.5 shrink-0 ${
                isUpdating ? 'animate-spin' : ''
              }`}
            />
            <span>
              {isUpdating ? 'Memperbarui aplikasi...' : 'Update Sekarang'}
            </span>
          </button>

          <button
            type="button"
            disabled={isUpdating}
            onClick={onDismiss}
            aria-label="Tutup pemberitahuan pembaruan nanti"
            className="inline-flex items-center justify-center gap-1 min-h-[38px] px-2.5 sm:px-3 py-2 rounded-xl border border-slate-300/80 bg-white/85 hover:bg-white text-slate-600 hover:text-slate-900 disabled:opacity-50 text-xs font-bold transition-colors cursor-pointer whitespace-nowrap"
          >
            <X className="w-3.5 h-3.5 shrink-0" />
            <span>Nanti</span>
          </button>
        </div>
      </div>
    </div>
  );
}

export function OfflineStatusBadge() {
  const isOnline = useOnlineStatus();

  if (isOnline) {
    return null;
  }

  return (
    <div
      role="status"
      aria-live="polite"
      title="Aplikasi berjalan dari cache lokal perangkat. Perubahan akan tersinkron otomatis saat kembali online."
      className="inline-flex items-center gap-1.5 px-2 sm:px-2.5 py-1 rounded-lg bg-amber-400/20 border border-amber-300/45 text-amber-100 text-[10px] sm:text-[11px] font-bold whitespace-nowrap shrink-0"
    >
      <WifiOff className="w-3 h-3 shrink-0 text-amber-200" />
      <span>Offline · Data Lokal</span>
    </div>
  );
}

interface OfflineIndicatorProps {
  savedAtLabel?: string;
}

export function OfflineIndicator({ savedAtLabel }: OfflineIndicatorProps = {}) {
  const isOnline = useOnlineStatus();

  if (isOnline) {
    return null;
  }

  return (
    <div
      role="status"
      aria-live="polite"
      title={
        savedAtLabel
          ? `Aplikasi berjalan offline dari cache lokal perangkat (tersimpan ${savedAtLabel}).`
          : 'Aplikasi berjalan offline dari cache lokal perangkat.'
      }
      className="fixed top-3 right-3 z-50 inline-flex items-center gap-1.5 rounded-lg bg-amber-50/95 border border-amber-300/90 px-2.5 py-1 text-[11px] font-bold text-amber-900 shadow-sm backdrop-blur-xs"
    >
      <WifiOff className="w-3.5 h-3.5 shrink-0 text-amber-700" />
      <span>Offline · Data Lokal</span>
    </div>
  );
}

interface OfflineDataStatusBannerProps {
  isOnline: boolean;
  fileName?: string;
  totalRows?: number;
  savedAtLabel?: string;
  pendingDraftCount?: number;
  pendingSyncCount?: number;
  isHydratingLocal?: boolean;
}

export function OfflineDataStatusBanner({
  isOnline,
  fileName,
  totalRows = 0,
  savedAtLabel,
  pendingDraftCount = 0,
  pendingSyncCount = 0,
  isHydratingLocal = false,
}: OfflineDataStatusBannerProps) {
  const wasOfflineRef = useRef<boolean>(!isOnline);
  const [showReconnected, setShowReconnected] = useState<boolean>(false);

  useEffect(() => {
    if (!isOnline) {
      wasOfflineRef.current = true;
      setShowReconnected(false);
      return;
    }

    if (wasOfflineRef.current) {
      wasOfflineRef.current = false;
      setShowReconnected(true);
      const timer = window.setTimeout(() => {
        setShowReconnected(false);
      }, 4500);
      return () => window.clearTimeout(timer);
    }
  }, [isOnline]);

  if (isOnline) {
    if (!showReconnected) return null;
    return (
      <div
        role="status"
        aria-live="polite"
        className="flex items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 px-3.5 py-2.5 text-emerald-900 shadow-xs animate-view"
      >
        <div className="flex items-center gap-2.5 min-w-0">
          <span className="inline-flex items-center justify-center w-7 h-7 rounded-lg bg-emerald-100 text-emerald-700 shrink-0">
            <Wifi className="w-3.5 h-3.5" />
          </span>
          <div className="min-w-0">
            <div className="text-xs font-extrabold tracking-tight text-emerald-950">
              Koneksi Kembali Tersambung
            </div>
            <div className="text-[11px] text-emerald-800 truncate">
              Data lokal tetap aman dan siap diselaraskan otomatis dengan server.
            </div>
          </div>
        </div>
        <button
          type="button"
          onClick={() => setShowReconnected(false)}
          aria-label="Tutup pemberitahuan koneksi"
          className="inline-flex items-center justify-center w-7 h-7 rounded-lg text-emerald-700 hover:bg-emerald-100 shrink-0 cursor-pointer transition-colors"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>
    );
  }

  const totalPending = pendingDraftCount + pendingSyncCount;
  const hasCachedExcel = Boolean(fileName) || totalRows > 0;

  return (
    <div
      role="status"
      aria-live="polite"
      className="flex flex-wrap items-center justify-between gap-2.5 rounded-xl bg-amber-50/95 border border-amber-200/90 px-3.5 py-2.5 text-amber-950 shadow-xs"
    >
      <div className="flex items-start sm:items-center gap-2.5 min-w-0 flex-1">
        <span className="inline-flex items-center justify-center w-7 h-7 rounded-lg bg-amber-200/75 text-amber-900 shrink-0 mt-0.5 sm:mt-0">
          <WifiOff className="w-3.5 h-3.5" />
        </span>
        <div className="min-w-0 flex-1">
          <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5">
            <span className="text-xs font-extrabold tracking-tight text-amber-950">
              Mode Offline · Data Tersimpan Lokal
            </span>
            {savedAtLabel && (
              <span className="inline-flex items-center gap-1 text-[11px] font-medium text-amber-800">
                <HardDrive className="w-3 h-3 shrink-0 text-amber-700" />
                <span>Simpan lokal: {savedAtLabel}</span>
              </span>
            )}
          </div>
          <div className="text-[11px] text-amber-800/95 leading-snug mt-0.5 truncate">
            {isHydratingLocal
              ? 'Memuat data tersimpan dari penyimpanan lokal perangkat...'
              : hasCachedExcel
              ? `${fileName || 'Laporan Cabang'}${
                  totalRows > 0
                    ? ` · ${totalRows.toLocaleString('id-ID')} baris siap dilihat offline`
                    : ' · Siap dilihat offline'
                }`
              : 'Aplikasi berjalan dari penyimpanan lokal perangkat. Perubahan tetap tersimpan aman.'}
          </div>
        </div>
      </div>

      {totalPending > 0 && (
        <div className="inline-flex items-center gap-1.5 rounded-lg bg-amber-100 border border-amber-300/80 px-2.5 py-1 text-[11px] font-bold text-amber-900 shrink-0">
          <span>
            {totalPending} perubahan lokal tersimpan · tunggu sinyal
          </span>
        </div>
      )}
    </div>
  );
}

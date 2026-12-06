import { useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  CheckCircle2,
  Download,
  RefreshCw,
  Smartphone,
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
  const { isOnline, isOfflineReady, hasPendingUpdate, applyUpdate } =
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

      {hasPendingUpdate ? (
        <button
          type="button"
          onClick={() => void applyUpdate()}
          className="inline-flex items-center gap-1 text-[11px] font-bold px-2.5 py-1 rounded-lg bg-[#0891b2] text-white hover:bg-[#0e7490] cursor-pointer"
        >
          <RefreshCw className="w-3 h-3" />
          <span>Muat Ulang Versi Baru</span>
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

export function OfflineIndicator() {
  const isOnline = useOnlineStatus();
  const wasOfflineRef = useRef(false);
  const [justReconnected, setJustReconnected] = useState(false);

  useEffect(() => {
    if (!isOnline) {
      wasOfflineRef.current = true;
      setJustReconnected(false);
      return;
    }
    if (wasOfflineRef.current) {
      wasOfflineRef.current = false;
      setJustReconnected(true);
      const timer = setTimeout(() => setJustReconnected(false), 3500);
      return () => clearTimeout(timer);
    }
  }, [isOnline]);

  if (!isOnline) {
    return (
      <div className="fixed bottom-4 left-4 z-50 flex items-center gap-2 rounded-xl bg-amber-600 px-3.5 py-2 text-xs font-semibold text-white shadow-lg">
        <WifiOff className="w-4 h-4 shrink-0" />
        <span>
          Mode Offline · Data cabang &amp; kalkulator aktif dari perangkat
        </span>
      </div>
    );
  }

  if (justReconnected) {
    return (
      <div className="fixed bottom-4 left-4 z-50 flex items-center gap-2 rounded-xl bg-[#0f5c63] px-3.5 py-2 text-xs font-semibold text-white shadow-lg">
        <Wifi className="w-4 h-4 shrink-0" />
        <span>Kembali Online · Sinkronisasi otomatis aktif</span>
      </div>
    );
  }

  return null;
}

import { useState } from 'react';
import { createPortal } from 'react-dom';
import { ArrowLeft, LogOut, Settings } from 'lucide-react';
import type { ViewId } from '../types/branch';
import { OfflineStatusBadge } from './PWAInstallButton';

interface TopBarProps {
  currentView: ViewId;
  unreadNotifCount: number;
  isReadOnlyGuest?: boolean;
  canAccessSampling?: boolean;
  onNavigate: (view: ViewId) => void;
  onOpenSettings: () => void;
  onLogout?: () => void;
}

const NAV_ITEMS: { id: ViewId; label: string }[] = [
  { id: 'home', label: 'Beranda' },
  { id: 'progres', label: 'Progres' },
  { id: 'par', label: 'PAR' },
  { id: 'pencairan', label: 'Pencairan' },
  { id: 'adm', label: 'Administrasi' },
  { id: 'lainlain', label: 'Target' },
  { id: 'kalkulator', label: 'Kalkulator' },
  { id: 'analisa', label: 'Analisa' },
  { id: 'sampling', label: 'Sampling' },
];

export function TopBar({
  currentView,
  unreadNotifCount,
  isReadOnlyGuest = false,
  canAccessSampling = false,
  onNavigate,
  onOpenSettings,
  onLogout,
}: TopBarProps) {
  const [confirmLogoutOpen, setConfirmLogoutOpen] = useState(false);
  const visibleNavItems = NAV_ITEMS.filter((item) => {
    if (isReadOnlyGuest && item.id === 'lainlain') return false;
    if (!canAccessSampling && item.id === 'sampling') return false;
    return true;
  });

  return (
    <>
      <header className="sticky top-0 z-30 bg-[#0f5c63] text-white shadow-sm">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-4 sm:gap-8">
          {/* Zone 1: Brand mark + wordmark */}
          <div className="flex items-center gap-3 shrink-0">
            {currentView !== 'home' && (
              <button
                type="button"
                onClick={() => onNavigate('home')}
                className="md:hidden inline-flex items-center justify-center w-10 h-10 rounded-xl bg-white/10 hover:bg-white/20 text-white transition-colors shrink-0 cursor-pointer"
                aria-label="Kembali ke Beranda"
              >
                <ArrowLeft className="w-4 h-4" />
              </button>
            )}
            <img
              src="/assets/my-branch-logo-header.png"
              alt="Logo MY BRANCH"
              className={`${
                currentView !== 'home' ? 'hidden md:block ' : ''
              }w-[38px] h-[38px] object-contain shrink-0`}
            />
            <button
              type="button"
              onClick={() => onNavigate('home')}
              className="text-lg font-extrabold tracking-tight text-white hover:text-cyan-200 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              MY BRANCH
            </button>
          </div>

          {/* Zone 2: Concise single-line navigation links (Desktop) */}
          <nav
            aria-label="Navigasi Utama"
            className="hidden md:flex items-center gap-4 lg:gap-6 text-xs lg:text-sm font-medium text-cyan-100/90"
          >
            {visibleNavItems.map((item) => {
              const isActive = currentView === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => onNavigate(item.id)}
                  className={`py-1 transition-colors whitespace-nowrap shrink-0 cursor-pointer border-b-2 ${
                    isActive
                      ? 'text-white font-bold border-cyan-300'
                      : 'border-transparent hover:text-white hover:border-cyan-200/60'
                  }`}
                >
                  {item.label}
                </button>
              );
            })}
          </nav>

          {/* Zone 3: Offline badge + Settings or Read-Only Guest Keluar action */}
          <div className="flex items-center gap-2 shrink-0">
            <OfflineStatusBadge />
            {isReadOnlyGuest ? (
              <button
                type="button"
                onClick={() => setConfirmLogoutOpen(true)}
                aria-label="Keluar dari akun"
                className="relative inline-flex items-center justify-center gap-2 px-3 sm:px-4 h-10 min-w-[44px] text-xs sm:text-sm font-semibold text-white bg-rose-700 hover:bg-rose-800 rounded-xl transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <LogOut className="w-4 h-4" />
                <span>Keluar</span>
              </button>
            ) : (
              <button
                type="button"
                onClick={onOpenSettings}
                aria-label="Buka Pengaturan"
                className="relative inline-flex items-center justify-center gap-2 px-3 sm:px-4 h-10 min-w-[44px] text-xs sm:text-sm font-semibold text-white bg-[#17737b] hover:bg-[#125d64] rounded-xl transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Settings className="w-4 h-4" />
                <span className="hidden sm:inline">Pengaturan</span>
                {unreadNotifCount > 0 && (
                  <span className="px-1.5 py-0.5 text-[11px] font-mono font-bold bg-rose-600 text-white rounded-md leading-none">
                    {unreadNotifCount}
                  </span>
                )}
              </button>
            )}
          </div>
        </div>
      </header>

      {isReadOnlyGuest &&
        confirmLogoutOpen &&
        createPortal(
          <div
            className="fixed inset-0 z-50 flex items-center justify-center p-3"
            role="alertdialog"
            aria-modal="true"
            aria-labelledby="guest-logout-confirm-title"
          >
            <div className="w-full max-w-md max-h-[85vh] overflow-y-auto overflow-x-hidden bg-white border border-slate-200 shadow-2xl rounded-2xl p-5 space-y-4 animate-view">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-xl bg-rose-50 text-rose-700 flex items-center justify-center shrink-0">
                <LogOut className="w-5 h-5" />
              </div>
              <div className="space-y-1">
                <h3
                  id="guest-logout-confirm-title"
                  className="text-base font-extrabold text-slate-900"
                >
                  Konfirmasi Logout
                </h3>
                <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                  Apakah Anda yakin ingin keluar dari akun?
                </p>
              </div>
            </div>
            <div className="flex items-center justify-end gap-2 pt-1">
              <button
                type="button"
                onClick={() => setConfirmLogoutOpen(false)}
                className="px-4 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-bold cursor-pointer"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={() => {
                  setConfirmLogoutOpen(false);
                  onLogout?.();
                }}
                className="px-4 py-2 rounded-xl bg-rose-700 hover:bg-rose-800 text-white text-xs font-bold inline-flex items-center gap-1.5 cursor-pointer"
              >
                <LogOut className="w-3.5 h-3.5" />
                <span>Ya, Keluar</span>
              </button>
            </div>
          </div>
        </div>,
          document.body
        )}
    </>
  );
}

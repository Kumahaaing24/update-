import { ArrowLeft, Settings } from 'lucide-react';
import type { ViewId } from '../types/branch';

interface TopBarProps {
  currentView: ViewId;
  unreadNotifCount: number;
  onNavigate: (view: ViewId) => void;
  onOpenSettings: () => void;
}

const NAV_ITEMS: { id: ViewId; label: string }[] = [
  { id: 'home', label: 'Beranda' },
  { id: 'progres', label: 'Progres' },
  { id: 'pencairan', label: 'Pencairan' },
  { id: 'par', label: 'PAR' },
  { id: 'adm', label: 'Administrasi' },
  { id: 'kalkulator', label: 'Kalkulator' },
];

export function TopBar({
  currentView,
  unreadNotifCount,
  onNavigate,
  onOpenSettings,
}: TopBarProps) {
  return (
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
          className="hidden md:flex items-center gap-6 text-sm font-medium text-cyan-100/90"
        >
          {NAV_ITEMS.map((item) => {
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

        {/* Zone 3: Single primary action (Settings trigger matching design) */}
        <div className="flex items-center shrink-0">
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
        </div>
      </div>
    </header>
  );
}

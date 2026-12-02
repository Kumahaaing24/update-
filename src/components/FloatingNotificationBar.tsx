import { BellRing, RefreshCw, Sparkles, X } from 'lucide-react';
import type { FloatingNotificationItem } from '../types/branch';

interface FloatingNotificationBarProps {
  notification: FloatingNotificationItem | null;
  onDismiss: () => void;
  onAction: (item: FloatingNotificationItem) => void;
}

export function FloatingNotificationBar({
  notification,
  onDismiss,
  onAction,
}: FloatingNotificationBarProps) {
  if (!notification) return null;

  const accentMap: Record<FloatingNotificationItem['kind'], string> = {
    update: 'border-l-[#0f5c63] bg-white/95',
    reminder: 'border-l-amber-500 bg-white/95',
    staff: 'border-l-teal-600 bg-white/95',
    info: 'border-l-cyan-600 bg-white/95',
  };

  const badgeColorMap: Record<FloatingNotificationItem['kind'], string> = {
    update: 'bg-[#eaf6f7] text-[#0f5c63]',
    reminder: 'bg-amber-50 text-amber-800',
    staff: 'bg-teal-50 text-teal-800',
    info: 'bg-cyan-50 text-cyan-800',
  };

  const Icon =
    notification.kind === 'update'
      ? RefreshCw
      : notification.kind === 'reminder'
      ? BellRing
      : Sparkles;

  return (
    <div
      className="fixed top-2.5 sm:top-3 left-1/2 -translate-x-1/2 z-[70] w-[calc(100%-1rem)] max-w-md pointer-events-auto animate-view"
      role="status"
      aria-live="assertive"
    >
      <div
        className={`rounded-2xl border border-slate-200 border-l-4 shadow-2xl backdrop-blur-md p-3.5 ${
          accentMap[notification.kind]
        }`}
      >
        <div className="flex items-start gap-3">
          <div className="w-9 h-9 rounded-xl bg-[#0f5c63] text-white flex items-center justify-center shrink-0 mt-0.5">
            <Icon className="w-4 h-4" />
          </div>

          <div className="flex-1 min-w-0">
            <div className="flex items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-1.5 min-w-0">
                <span className="text-[10px] font-extrabold tracking-wide uppercase text-slate-500">
                  MY BRANCH
                </span>
                <span
                  className={`text-[10px] font-bold px-2 py-0.5 rounded-md ${
                    badgeColorMap[notification.kind]
                  }`}
                >
                  {notification.badge}
                </span>
              </div>

              <button
                type="button"
                onClick={onDismiss}
                className="p-1 rounded-full text-slate-400 hover:text-slate-700 hover:bg-slate-100 transition-colors cursor-pointer shrink-0"
                aria-label="Tutup notifikasi"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="font-extrabold text-xs sm:text-sm text-slate-900 mt-0.5 leading-snug">
              {notification.title}
            </div>
            <p className="text-xs text-slate-600 mt-0.5 leading-relaxed line-clamp-3">
              {notification.message}
            </p>

            {notification.actionLabel && (
              <div className="mt-2.5 flex items-center justify-end">
                <button
                  type="button"
                  onClick={() => onAction(notification)}
                  className="px-3 py-1.5 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] text-white text-[11px] font-bold transition-colors cursor-pointer"
                >
                  {notification.actionLabel}
                </button>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

import { useEffect, useState } from 'react';

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed'; platform: string }>;
}

export function usePWAInstall() {
  const [deferredPrompt, setDeferredPrompt] =
    useState<BeforeInstallPromptEvent | null>(null);
  const [isInstalled, setIsInstalled] = useState<boolean>(false);
  const [isIOS, setIsIOS] = useState<boolean>(false);

  useEffect(() => {
    const isStandalone =
      window.matchMedia('(display-mode: standalone)').matches ||
      (window.navigator as unknown as { standalone?: boolean }).standalone ===
        true;
    setIsInstalled(isStandalone);

    const userAgent = window.navigator.userAgent.toLowerCase();
    const isIOSDevice = /iphone|ipad|ipod/.test(userAgent);
    setIsIOS(isIOSDevice);

    const handleBeforeInstallPrompt = (e: Event) => {
      e.preventDefault();
      setDeferredPrompt(e as BeforeInstallPromptEvent);
    };

    const handleAppInstalled = () => {
      setIsInstalled(true);
      setDeferredPrompt(null);
    };

    window.addEventListener('beforeinstallprompt', handleBeforeInstallPrompt);
    window.addEventListener('appinstalled', handleAppInstalled);

    return () => {
      window.removeEventListener(
        'beforeinstallprompt',
        handleBeforeInstallPrompt
      );
      window.removeEventListener('appinstalled', handleAppInstalled);
    };
  }, []);

  const install = async (): Promise<boolean> => {
    if (!deferredPrompt) return false;
    await deferredPrompt.prompt();
    const { outcome } = await deferredPrompt.userChoice;
    if (outcome === 'accepted') {
      setIsInstalled(true);
      setDeferredPrompt(null);
      return true;
    }
    return false;
  };

  return {
    isInstallable: !!deferredPrompt,
    isInstalled,
    isIOS,
    install,
  };
}

export function useOnlineStatus(): boolean {
  const [isOnline, setIsOnline] = useState<boolean>(
    typeof navigator !== 'undefined' ? navigator.onLine : true
  );

  useEffect(() => {
    const handleOnline = () => setIsOnline(true);
    const handleOffline = () => setIsOnline(false);

    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);

    return () => {
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
    };
  }, []);

  return isOnline;
}

export function usePWAOfflineStatus() {
  const isOnline = useOnlineStatus();
  const [isOfflineReady, setIsOfflineReady] = useState<boolean>(() => {
    if (typeof window === 'undefined') return false;
    return Boolean(
      window.__PWA_OFFLINE_READY__ ||
        ('serviceWorker' in navigator && navigator.serviceWorker.controller)
    );
  });
  const [hasPendingUpdate, setHasPendingUpdate] = useState<boolean>(false);

  useEffect(() => {
    if (typeof window === 'undefined') return;

    let disposed = false;

    const checkRemoteBuildVersion = async () => {
      if (!navigator.onLine) return;
      try {
        const res = await fetch(`/version.json?t=${Date.now()}`, {
          cache: 'no-store',
        });
        if (!res.ok) return;
        const data = (await res.json()) as { buildId?: string };
        const currentBuildId =
          typeof __APP_BUILD_ID__ !== 'undefined' ? __APP_BUILD_ID__ : '';
        if (
          !disposed &&
          data?.buildId &&
          currentBuildId &&
          data.buildId !== currentBuildId
        ) {
          setHasPendingUpdate(true);
          window.dispatchEvent(new Event('pwa-need-refresh'));
        }
      } catch {
        // ignore offline or transient version.json fetch failures
      }
    };

    if ('serviceWorker' in navigator) {
      void navigator.serviceWorker.ready
        .then((reg) => {
          if (!disposed) {
            setIsOfflineReady(true);
            if (reg.waiting) {
              setHasPendingUpdate(true);
            }
          }
        })
        .catch(() => {
          // ignore SW ready check errors
        });
    }

    const handleReady = () => setIsOfflineReady(true);
    const handleNeedRefresh = () => setHasPendingUpdate(true);
    const handleRevalidate = () => {
      void checkRemoteBuildVersion();
      if ('serviceWorker' in navigator && navigator.onLine) {
        void navigator.serviceWorker
          .getRegistrations()
          .then((regs) => Promise.all(regs.map((r) => r.update())))
          .catch(() => {
            // ignore SW update check errors
          });
      }
    };

    window.addEventListener('pwa-offline-ready', handleReady);
    window.addEventListener('pwa-need-refresh', handleNeedRefresh);
    window.addEventListener('focus', handleRevalidate);
    window.addEventListener('online', handleRevalidate);

    void checkRemoteBuildVersion();
    const intervalId = window.setInterval(
      () => void checkRemoteBuildVersion(),
      5 * 60 * 1000
    );

    return () => {
      disposed = true;
      window.clearInterval(intervalId);
      window.removeEventListener('pwa-offline-ready', handleReady);
      window.removeEventListener('pwa-need-refresh', handleNeedRefresh);
      window.removeEventListener('focus', handleRevalidate);
      window.removeEventListener('online', handleRevalidate);
    };
  }, []);

  const applyUpdate = async () => {
    if (typeof window === 'undefined') return;
    window.__PWA_APPLY_UPDATE_REQUESTED__ = true;
    try {
      if ('serviceWorker' in navigator) {
        const regs = await navigator.serviceWorker.getRegistrations();
        await Promise.all(regs.map((r) => r.update()));
        const hasWaiting = regs.some((r) => Boolean(r.waiting));
        if (hasWaiting && window.__PWA_UPDATE_SW__) {
          await window.__PWA_UPDATE_SW__(true);
          window.setTimeout(() => {
            window.location.reload();
          }, 1200);
          return;
        }
      }
      if (window.__PWA_UPDATE_SW__) {
        await window.__PWA_UPDATE_SW__(true);
      }
    } catch {
      // fall through to reload
    }
    window.location.reload();
  };

  return {
    isOnline,
    isOfflineReady,
    hasPendingUpdate,
    applyUpdate,
  };
}

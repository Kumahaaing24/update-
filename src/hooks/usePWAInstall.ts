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

async function clearOutdatedAppAssetCachesOnly(): Promise<void> {
  if (typeof window === 'undefined' || !('caches' in window)) return;
  try {
    const currentBuildId =
      typeof __APP_BUILD_ID__ !== 'undefined' ? __APP_BUILD_ID__ : '';
    const keepShell = currentBuildId
      ? `mybranch-app-shell-${currentBuildId}`
      : '';
    const keepStatic = currentBuildId
      ? `mybranch-static-assets-${currentBuildId}`
      : '';
    const cacheNames = await window.caches.keys();
    await Promise.all(
      cacheNames.map((cacheName) => {
        const isAppAssetCache =
          cacheName.startsWith('mybranch-app-shell-') ||
          cacheName.startsWith('mybranch-static-assets-');
        if (
          isAppAssetCache &&
          cacheName !== keepShell &&
          cacheName !== keepStatic
        ) {
          return window.caches.delete(cacheName);
        }
        return Promise.resolve(false);
      })
    );
  } catch {
    // Abaikan jika Cache Storage tidak tersedia
  }
}

async function waitForInstallingWorkerToWait(
  worker: ServiceWorker,
  timeoutMs = 3000
): Promise<boolean> {
  if (worker.state === 'installed') return true;
  if (worker.state === 'activated' || worker.state === 'redundant') {
    return false;
  }
  return new Promise<boolean>((resolve) => {
    let settled = false;
    const finish = (result: boolean) => {
      if (settled) return;
      settled = true;
      window.clearTimeout(timer);
      worker.removeEventListener('statechange', onStateChange);
      resolve(result);
    };
    const onStateChange = () => {
      if (worker.state === 'installed') {
        finish(true);
      } else if (worker.state === 'activated' || worker.state === 'redundant') {
        finish(false);
      }
    };
    const timer = window.setTimeout(() => finish(false), timeoutMs);
    worker.addEventListener('statechange', onStateChange);
  });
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
  const [hasPendingUpdate, setHasPendingUpdate] = useState<boolean>(() => {
    if (typeof window === 'undefined') return false;
    return Boolean(window.__PWA_NEED_REFRESH__);
  });
  const [isUpdating, setIsUpdating] = useState<boolean>(false);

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
          window.__PWA_NEED_REFRESH__ = true;
          setHasPendingUpdate(true);
          window.dispatchEvent(new Event('pwa-need-refresh'));
        }
      } catch {
        // ignore offline or transient version.json fetch failures
      }
    };

    const checkServiceWorkerWaiting = async () => {
      if (!('serviceWorker' in navigator)) return;
      try {
        const reg = await navigator.serviceWorker.ready;
        if (disposed) return;
        setIsOfflineReady(true);
        if (reg.waiting && navigator.serviceWorker.controller) {
          window.__PWA_NEED_REFRESH__ = true;
          setHasPendingUpdate(true);
        }
      } catch {
        // ignore SW ready check errors
      }
    };

    void checkServiceWorkerWaiting();

    const handleReady = () => setIsOfflineReady(true);
    const handleNeedRefresh = () => setHasPendingUpdate(true);
    const handleRevalidate = () => {
      if (!navigator.onLine) return;
      void checkRemoteBuildVersion();
      if ('serviceWorker' in navigator) {
        void navigator.serviceWorker
          .getRegistrations()
          .then(async (regs) => {
            await Promise.all(regs.map((r) => r.update()));
            if (
              !disposed &&
              navigator.serviceWorker.controller &&
              regs.some((r) => Boolean(r.waiting))
            ) {
              window.__PWA_NEED_REFRESH__ = true;
              setHasPendingUpdate(true);
            }
          })
          .catch(() => {
            // ignore SW update check errors
          });
      }
    };
    const handleVisibilityChange = () => {
      if (document.visibilityState === 'visible') {
        handleRevalidate();
      }
    };

    window.addEventListener('pwa-offline-ready', handleReady);
    window.addEventListener('pwa-need-refresh', handleNeedRefresh);
    document.addEventListener('visibilitychange', handleVisibilityChange);
    window.addEventListener('focus', handleRevalidate);
    window.addEventListener('online', handleRevalidate);

    void checkRemoteBuildVersion();
    const intervalId = window.setInterval(handleRevalidate, 15 * 60 * 1000);

    return () => {
      disposed = true;
      window.clearInterval(intervalId);
      window.removeEventListener('pwa-offline-ready', handleReady);
      window.removeEventListener('pwa-need-refresh', handleNeedRefresh);
      document.removeEventListener('visibilitychange', handleVisibilityChange);
      window.removeEventListener('focus', handleRevalidate);
      window.removeEventListener('online', handleRevalidate);
    };
  }, []);

  const applyUpdate = async () => {
    if (typeof window === 'undefined' || isUpdating) return;
    if (!navigator.onLine) return;

    setIsUpdating(true);
    window.__PWA_APPLY_UPDATE_REQUESTED__ = true;

    // WAJIB AMAN: Jangan pernah menghapus localStorage, sessionStorage, maupun IndexedDB
    // agar sesi login dan draf lokal Monitoring/ADM tetap utuh 100%.
    try {
      if ('serviceWorker' in navigator) {
        const regs = await navigator.serviceWorker.getRegistrations();
        await Promise.all(
          regs.map((r) =>
            r.update().catch(() => {
              // ignore individual registration update failure
            })
          )
        );

        let waitingWorker =
          regs.find((r) => Boolean(r.waiting))?.waiting ||
          window.__PWA_SW_REGISTRATION__?.waiting ||
          null;

        if (!waitingWorker) {
          const installingWorker =
            regs.find((r) => Boolean(r.installing))?.installing ||
            window.__PWA_SW_REGISTRATION__?.installing ||
            null;
          if (installingWorker) {
            const becameWaiting = await waitForInstallingWorkerToWait(
              installingWorker,
              3000
            );
            if (becameWaiting) {
              waitingWorker =
                regs.find((r) => Boolean(r.waiting))?.waiting ||
                window.__PWA_SW_REGISTRATION__?.waiting ||
                installingWorker;
            }
          }
        }

        // Bersihkan hanya cache aset HTML/JS/CSS yang sudah usang
        await clearOutdatedAppAssetCachesOnly();

        if (waitingWorker) {
          // Kirim pesan SKIP_WAITING ke SW baru -> controllerchange di main.tsx akan reload otomatis
          waitingWorker.postMessage({ type: 'SKIP_WAITING' });
          window.setTimeout(() => {
            window.location.reload();
          }, 2200);
          return;
        }

        if (window.__PWA_UPDATE_SW__) {
          await window.__PWA_UPDATE_SW__(true);
          window.setTimeout(() => {
            window.location.reload();
          }, 1800);
          return;
        }
      }

      // Fallback bila update terdeteksi dari version.json tanpa SW waiting:
      // bersihkan hanya cache shell/static lama (bukan localStorage/IndexedDB) lalu muat ulang
      if ('caches' in window) {
        const cacheNames = await window.caches.keys();
        await Promise.all(
          cacheNames.map((cacheName) => {
            if (
              cacheName.startsWith('mybranch-app-shell-') ||
              cacheName.startsWith('mybranch-static-assets-')
            ) {
              return window.caches.delete(cacheName);
            }
            return Promise.resolve(false);
          })
        );
      }
    } catch {
      // Tetap lanjut muat ulang agar versi terbaru langsung aktif
    }

    window.location.reload();
  };

  return {
    isOnline,
    isOfflineReady,
    hasPendingUpdate,
    isUpdating,
    applyUpdate,
  };
}

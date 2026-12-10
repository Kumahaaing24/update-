import { createRoot } from 'react-dom/client';
import { registerSW } from 'virtual:pwa-register';
import App from './App.tsx';
import { ErrorBoundary } from './components/ErrorBoundary.tsx';
import './index.css';

declare global {
  interface Window {
    __PWA_OFFLINE_READY__?: boolean;
    __PWA_NEED_REFRESH__?: boolean;
    __PWA_SW_REGISTRATION__?: ServiceWorkerRegistration;
    __PWA_UPDATE_SW__?: (reloadPage?: boolean) => Promise<void>;
    __PWA_APPLY_UPDATE_REQUESTED__?: boolean;
  }
}

if (typeof window !== 'undefined' && 'serviceWorker' in navigator) {
  let reloading = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (window.__PWA_APPLY_UPDATE_REQUESTED__ && !reloading) {
      reloading = true;
      window.location.reload();
    }
  });
}

const notifyUpdateAvailable = () => {
  window.__PWA_NEED_REFRESH__ = true;
  window.dispatchEvent(new Event('pwa-need-refresh'));
};

const updateSW = registerSW({
  immediate: true,
  onOfflineReady() {
    window.__PWA_OFFLINE_READY__ = true;
    window.dispatchEvent(new Event('pwa-offline-ready'));
  },
  onNeedRefresh() {
    window.__PWA_UPDATE_SW__ = updateSW;
    notifyUpdateAvailable();
  },
  onRegisteredSW(_swUrl, registration) {
    if (!registration) return;
    window.__PWA_SW_REGISTRATION__ = registration;

    const watchInstallingWorker = (worker: ServiceWorker | null) => {
      if (!worker) return;
      worker.addEventListener('statechange', () => {
        if (
          worker.state === 'installed' &&
          navigator.serviceWorker.controller
        ) {
          window.__PWA_UPDATE_SW__ = updateSW;
          notifyUpdateAvailable();
        }
      });
    };

    // Jika sudah ada Service Worker baru berstatus waiting saat aplikasi dibuka
    if (registration.waiting && navigator.serviceWorker.controller) {
      window.__PWA_UPDATE_SW__ = updateSW;
      notifyUpdateAvailable();
    }

    // Pantau proses instalasi SW baru (updatefound -> waiting)
    if (registration.installing) {
      watchInstallingWorker(registration.installing);
    }
    registration.addEventListener('updatefound', () => {
      watchInstallingWorker(registration.installing);
    });

    const checkSwUpdate = () => {
      if (!navigator.onLine) return;
      void registration
        .update()
        .then(() => {
          if (registration.waiting && navigator.serviceWorker.controller) {
            window.__PWA_UPDATE_SW__ = updateSW;
            notifyUpdateAvailable();
          }
        })
        .catch(() => {
          // Abaikan kegagalan pengecekan update sementara
        });
    };

    // Cek pembaruan saat aplikasi dibuka online
    checkSwUpdate();

    // Cek berkala setiap 15 menit saat online
    window.setInterval(checkSwUpdate, 15 * 60 * 1000);

    // Cek ulang saat tab kembali aktif, fokus, atau perangkat kembali online
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        checkSwUpdate();
      }
    });
    window.addEventListener('focus', checkSwUpdate);
    window.addEventListener('online', checkSwUpdate);
  },
});

window.__PWA_UPDATE_SW__ = updateSW;

createRoot(document.getElementById('root')!).render(
  <ErrorBoundary>
    <App />
  </ErrorBoundary>
);

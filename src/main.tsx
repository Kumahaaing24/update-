import { createRoot } from 'react-dom/client';
import { registerSW } from 'virtual:pwa-register';
import App from './App.tsx';
import { ErrorBoundary } from './components/ErrorBoundary.tsx';
import './index.css';

declare global {
  interface Window {
    __PWA_OFFLINE_READY__?: boolean;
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

const updateSW = registerSW({
  immediate: true,
  onOfflineReady() {
    window.__PWA_OFFLINE_READY__ = true;
    window.dispatchEvent(new Event('pwa-offline-ready'));
  },
  onNeedRefresh() {
    window.__PWA_UPDATE_SW__ = updateSW;
    window.dispatchEvent(new Event('pwa-need-refresh'));
  },
  onRegisteredSW(_swUrl, registration) {
    if (!registration) return;
    const checkSwUpdate = () => {
      if (navigator.onLine) {
        void registration.update().catch(() => {
          // ignore periodic update check errors
        });
      }
    };
    window.setInterval(checkSwUpdate, 10 * 60 * 1000);
    window.addEventListener('focus', checkSwUpdate);
  },
});

window.__PWA_UPDATE_SW__ = updateSW;

createRoot(document.getElementById('root')!).render(
  <ErrorBoundary>
    <App />
  </ErrorBoundary>
);

import type { NotificationSoundId } from '../types/branch';

export interface NotificationSoundOption {
  id: NotificationSoundId;
  label: string;
  description: string;
}

export const NOTIFICATION_SOUND_OPTIONS: NotificationSoundOption[] = [
  {
    id: 'chime',
    label: 'Lonceng Halus (Default)',
    description: 'Dua nada jernih untuk notifikasi standar & update',
  },
  {
    id: 'bell',
    label: 'Nada Pengingat Klasik',
    description: 'Tiga nada hangat untuk pengingat PAR, ADM & update',
  },
  {
    id: 'alert',
    label: 'Nada Tegas Kantor',
    description: 'Nada cepat berirama tegas untuk peringatan penting',
  },
  {
    id: 'soft',
    label: 'Nada Lembut',
    description: 'Dentingan halus dan nyaman didengar',
  },
  {
    id: 'silent',
    label: 'Senyap (Getar Saja)',
    description: 'Tanpa suara, hanya getaran perangkat jika tersedia',
  },
];

const VALID_SOUND_IDS = new Set<NotificationSoundId>([
  'chime',
  'bell',
  'alert',
  'soft',
  'silent',
]);

export function normalizeNotificationSound(val: unknown): NotificationSoundId {
  if (typeof val === 'string' && VALID_SOUND_IDS.has(val as NotificationSoundId)) {
    return val as NotificationSoundId;
  }
  return 'chime';
}

export function getNotificationSoundLabel(soundId: NotificationSoundId): string {
  return (
    NOTIFICATION_SOUND_OPTIONS.find((opt) => opt.id === soundId)?.label ||
    'Lonceng Halus (Default)'
  );
}

let sharedAudioCtx: AudioContext | null = null;

function getAudioContext(): AudioContext | null {
  if (typeof window === 'undefined') return null;
  const Ctor =
    window.AudioContext ||
    (window as unknown as { webkitAudioContext?: typeof AudioContext })
      .webkitAudioContext;
  if (!Ctor) return null;
  if (!sharedAudioCtx) {
    sharedAudioCtx = new Ctor();
  }
  return sharedAudioCtx;
}

interface ToneStep {
  freq: number;
  startOffset: number;
  duration: number;
  type: OscillatorType;
  peakGain: number;
}

const SOUND_PATTERNS: Record<
  Exclude<NotificationSoundId, 'silent'>,
  ToneStep[]
> = {
  chime: [
    { freq: 1046.5, startOffset: 0, duration: 0.18, type: 'sine', peakGain: 0.22 },
    { freq: 1318.5, startOffset: 0.13, duration: 0.28, type: 'sine', peakGain: 0.24 },
  ],
  bell: [
    { freq: 880, startOffset: 0, duration: 0.14, type: 'triangle', peakGain: 0.2 },
    { freq: 1108.73, startOffset: 0.11, duration: 0.14, type: 'triangle', peakGain: 0.22 },
    { freq: 1318.51, startOffset: 0.22, duration: 0.34, type: 'sine', peakGain: 0.24 },
  ],
  alert: [
    { freq: 783.99, startOffset: 0, duration: 0.1, type: 'triangle', peakGain: 0.22 },
    { freq: 1174.66, startOffset: 0.1, duration: 0.12, type: 'triangle', peakGain: 0.24 },
    { freq: 1567.98, startOffset: 0.22, duration: 0.24, type: 'triangle', peakGain: 0.24 },
  ],
  soft: [
    { freq: 659.25, startOffset: 0, duration: 0.22, type: 'sine', peakGain: 0.15 },
    { freq: 783.99, startOffset: 0.16, duration: 0.3, type: 'sine', peakGain: 0.16 },
  ],
};

export async function playNotificationSound(
  soundId: NotificationSoundId
): Promise<void> {
  try {
    if (typeof navigator !== 'undefined' && typeof navigator.vibrate === 'function') {
      navigator.vibrate(soundId === 'alert' ? [160, 60, 160] : [110, 50, 110]);
    }
  } catch {
    // ignore vibration permission errors
  }

  if (soundId === 'silent') return;

  const ctx = getAudioContext();
  if (!ctx) return;

  try {
    if (ctx.state === 'suspended') {
      await ctx.resume();
    }
    const now = ctx.currentTime + 0.01;
    const steps = SOUND_PATTERNS[soundId] || SOUND_PATTERNS.chime;

    for (const step of steps) {
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = step.type;
      osc.frequency.setValueAtTime(step.freq, now + step.startOffset);

      gain.gain.setValueAtTime(0.0001, now + step.startOffset);
      gain.gain.exponentialRampToValueAtTime(
        step.peakGain,
        now + step.startOffset + 0.018
      );
      gain.gain.exponentialRampToValueAtTime(
        0.0001,
        now + step.startOffset + step.duration
      );

      osc.connect(gain);
      gain.connect(ctx.destination);
      osc.start(now + step.startOffset);
      osc.stop(now + step.startOffset + step.duration + 0.02);
    }
  } catch {
    // Autoplay policy before first user gesture; floating banner still displays
  }
}

export async function showSystemDeviceNotification(params: {
  title: string;
  body: string;
  tag: string;
  silent?: boolean;
}): Promise<void> {
  if (typeof window === 'undefined' || !('Notification' in window)) return;
  if (Notification.permission !== 'granted') return;

  const options: NotificationOptions & {
    renotify?: boolean;
    vibrate?: number[];
  } = {
    body: params.body,
    icon: '/pwa-192x192.png',
    badge: '/pwa-192x192.png',
    tag: params.tag,
    renotify: true,
    silent: Boolean(params.silent),
    vibrate: [140, 60, 140],
  };

  try {
    if ('serviceWorker' in navigator) {
      const reg = await navigator.serviceWorker.getRegistration();
      if (reg && typeof reg.showNotification === 'function') {
        await reg.showNotification(params.title, options);
        return;
      }
    }
  } catch {
    // fallback to window Notification constructor
  }

  try {
    new Notification(params.title, {
      body: params.body,
      icon: '/pwa-192x192.png',
      tag: params.tag,
      silent: Boolean(params.silent),
    });
  } catch {
    // ignore if browser blocks direct constructor in mobile standalone context
  }
}

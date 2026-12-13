export type KeySoundKind = 'key' | 'space' | 'enter' | 'delete' | 'modifier';

const KEYBOARD_SOUND_STORAGE_KEY = 'office_keyboard_sound_enabled_v1';

let sharedAudioCtx: AudioContext | null = null;

const getAudioContext = (): AudioContext | null => {
  if (typeof window === 'undefined') return null;
  const AudioCtx =
    window.AudioContext ||
    (window as unknown as { webkitAudioContext?: typeof AudioContext }).webkitAudioContext;
  if (!AudioCtx) return null;
  if (!sharedAudioCtx) {
    try {
      sharedAudioCtx = new AudioCtx();
    } catch {
      return null;
    }
  }
  if (sharedAudioCtx.state === 'suspended') {
    sharedAudioCtx.resume().catch(() => {});
  }
  return sharedAudioCtx;
};

export const getKeyboardSoundEnabled = (): boolean => {
  if (typeof window === 'undefined') return true;
  try {
    const raw = localStorage.getItem(KEYBOARD_SOUND_STORAGE_KEY);
    if (raw === null) return true;
    return raw !== 'false' && raw !== '0';
  } catch {
    return true;
  }
};

export const setKeyboardSoundEnabled = (enabled: boolean): void => {
  if (typeof window === 'undefined') return;
  try {
    localStorage.setItem(KEYBOARD_SOUND_STORAGE_KEY, enabled ? 'true' : 'false');
  } catch {
    // ignore storage failures
  }
};

export const playKeyClickSound = (kind: KeySoundKind = 'key', enabled = true): void => {
  if (!enabled) return;
  try {
    const ctx = getAudioContext();
    if (!ctx) return;

    const now = ctx.currentTime;
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    const filter = ctx.createBiquadFilter();

    filter.type = 'lowpass';

    let startFreq = 920;
    let endFreq = 310;
    let duration = 0.02;
    let peakGain = 0.085;
    let oscType: OscillatorType = 'triangle';

    switch (kind) {
      case 'space':
        startFreq = 520;
        endFreq = 175;
        duration = 0.024;
        peakGain = 0.095;
        filter.frequency.setValueAtTime(1200, now);
        break;
      case 'enter':
        startFreq = 760;
        endFreq = 410;
        duration = 0.028;
        peakGain = 0.1;
        filter.frequency.setValueAtTime(1600, now);
        break;
      case 'delete':
        startFreq = 640;
        endFreq = 220;
        duration = 0.022;
        peakGain = 0.09;
        filter.frequency.setValueAtTime(1400, now);
        break;
      case 'modifier':
        startFreq = 1120;
        endFreq = 580;
        duration = 0.016;
        peakGain = 0.065;
        oscType = 'sine';
        filter.frequency.setValueAtTime(2000, now);
        break;
      case 'key':
      default:
        startFreq = 920;
        endFreq = 300;
        duration = 0.019;
        peakGain = 0.085;
        filter.frequency.setValueAtTime(1750, now);
        break;
    }

    osc.type = oscType;
    osc.frequency.setValueAtTime(startFreq, now);
    osc.frequency.exponentialRampToValueAtTime(Math.max(60, endFreq), now + duration);

    gain.gain.setValueAtTime(0.001, now);
    gain.gain.linearRampToValueAtTime(peakGain, now + 0.002);
    gain.gain.exponentialRampToValueAtTime(0.0008, now + duration);

    osc.connect(filter);
    filter.connect(gain);
    gain.connect(ctx.destination);

    osc.start(now);
    osc.stop(now + duration + 0.005);
  } catch {
    // Web Audio API unavailable or blocked
  }
};

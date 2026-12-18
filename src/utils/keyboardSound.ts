export type KeySoundKind = 'key' | 'space' | 'enter' | 'delete' | 'modifier';

const KEYBOARD_SOUND_STORAGE_KEY = 'office_keyboard_sound_enabled_v1';

interface VoiceNodes {
  osc: OscillatorNode;
  filter: BiquadFilterNode;
  gain: GainNode;
}

const VOICE_POOL_SIZE = 4;
const IDLE_SUSPEND_DELAY_MS = 5000;

let sharedAudioCtx: AudioContext | null = null;
let sharedMasterBus: AudioNode | null = null;
let sharedVoicePool: VoiceNodes[] = [];
let nextVoiceIdx = 0;
let sharedChimeVoice: VoiceNodes | null = null;
let sharedNoiseSource: AudioBufferSourceNode | null = null;
let sharedNoiseFilter: BiquadFilterNode | null = null;
let sharedNoiseGain: GainNode | null = null;
let lastAudioStartTime = 0;
let lastResumeAttemptAt = 0;
let idleSuspendTimer: number | null = null;
let isPlaybackQueued = false;
let pendingKind: KeySoundKind = 'key';

const clearIdleSuspendTimer = (): void => {
  if (idleSuspendTimer !== null && typeof window !== 'undefined') {
    window.clearTimeout(idleSuspendTimer);
    idleSuspendTimer = null;
  }
};

const resetAudioGraph = (): void => {
  clearIdleSuspendTimer();
  sharedVoicePool = [];
  sharedChimeVoice = null;
  sharedNoiseSource = null;
  sharedNoiseFilter = null;
  sharedNoiseGain = null;
  sharedMasterBus = null;
  sharedAudioCtx = null;
  nextVoiceIdx = 0;
  lastAudioStartTime = 0;
  lastResumeAttemptAt = 0;
};

const scheduleIdleSuspend = (): void => {
  if (typeof window === 'undefined') return;
  clearIdleSuspendTimer();
  idleSuspendTimer = window.setTimeout(() => {
    idleSuspendTimer = null;
    if (sharedAudioCtx && sharedAudioCtx.state === 'running' && typeof sharedAudioCtx.suspend === 'function') {
      sharedAudioCtx.suspend().catch(() => {});
    }
  }, IDLE_SUSPEND_DELAY_MS);
};

const getAudioContext = (): AudioContext | null => {
  if (typeof window === 'undefined') return null;
  const AudioCtx =
    window.AudioContext ||
    (window as unknown as { webkitAudioContext?: typeof AudioContext }).webkitAudioContext;
  if (!AudioCtx) return null;

  if (sharedAudioCtx && sharedAudioCtx.state === 'closed') {
    resetAudioGraph();
  }

  if (!sharedAudioCtx) {
    try {
      try {
        sharedAudioCtx = new AudioCtx({ latencyHint: 'interactive' });
      } catch {
        sharedAudioCtx = new AudioCtx();
      }
    } catch {
      return null;
    }
  }

  if (sharedAudioCtx.state === 'suspended') {
    const nowMs = typeof performance !== 'undefined' ? performance.now() : Date.now();
    if (nowMs - lastResumeAttemptAt > 180) {
      lastResumeAttemptAt = nowMs;
      sharedAudioCtx.resume().catch(() => {});
    }
  }

  return sharedAudioCtx;
};

const getMasterBus = (ctx: AudioContext): AudioNode => {
  if (sharedMasterBus) return sharedMasterBus;
  try {
    const masterGain = ctx.createGain();
    masterGain.gain.setValueAtTime(0.92, ctx.currentTime);

    if (typeof ctx.createDynamicsCompressor === 'function') {
      const limiter = ctx.createDynamicsCompressor();
      limiter.threshold.setValueAtTime(-12, ctx.currentTime);
      limiter.knee.setValueAtTime(10, ctx.currentTime);
      limiter.ratio.setValueAtTime(6, ctx.currentTime);
      limiter.attack.setValueAtTime(0.002, ctx.currentTime);
      limiter.release.setValueAtTime(0.045, ctx.currentTime);
      masterGain.connect(limiter);
      limiter.connect(ctx.destination);
    } else {
      masterGain.connect(ctx.destination);
    }
    sharedMasterBus = masterGain;
    return sharedMasterBus;
  } catch {
    return ctx.destination;
  }
};

const createPersistentVoice = (ctx: AudioContext, bus: AudioNode, defaultType: OscillatorType): VoiceNodes | null => {
  try {
    const osc = ctx.createOscillator();
    const filter = ctx.createBiquadFilter();
    const gain = ctx.createGain();
    const t = ctx.currentTime;
    osc.type = defaultType;
    osc.frequency.setValueAtTime(440, t);
    filter.type = 'lowpass';
    filter.frequency.setValueAtTime(1600, t);
    gain.gain.setValueAtTime(0, t);
    osc.connect(filter);
    filter.connect(gain);
    gain.connect(bus);
    osc.start(t);
    return { osc, filter, gain };
  } catch {
    return null;
  }
};

const ensurePersistentPool = (ctx: AudioContext): boolean => {
  const bus = getMasterBus(ctx);
  if (sharedVoicePool.length === 0) {
    for (let i = 0; i < VOICE_POOL_SIZE; i++) {
      const voice = createPersistentVoice(ctx, bus, 'triangle');
      if (voice) sharedVoicePool.push(voice);
    }
  }
  if (!sharedChimeVoice) {
    sharedChimeVoice = createPersistentVoice(ctx, bus, 'sine');
  }
  if (!sharedNoiseSource || !sharedNoiseFilter || !sharedNoiseGain) {
    try {
      const length = Math.max(2048, Math.floor(ctx.sampleRate * 0.12));
      const buffer = ctx.createBuffer(1, length, ctx.sampleRate);
      const data = buffer.getChannelData(0);
      for (let i = 0; i < length; i++) {
        data[i] = Math.random() * 2 - 1;
      }
      const src = ctx.createBufferSource();
      const filter = ctx.createBiquadFilter();
      const gain = ctx.createGain();
      const t = ctx.currentTime;
      src.buffer = buffer;
      src.loop = true;
      filter.type = 'bandpass';
      filter.frequency.setValueAtTime(1800, t);
      filter.Q.setValueAtTime(1.1, t);
      gain.gain.setValueAtTime(0, t);
      src.connect(filter);
      filter.connect(gain);
      gain.connect(bus);
      src.start(t);
      sharedNoiseSource = src;
      sharedNoiseFilter = filter;
      sharedNoiseGain = gain;
    } catch {
      sharedNoiseSource = null;
      sharedNoiseFilter = null;
      sharedNoiseGain = null;
    }
  }
  return sharedVoicePool.length > 0;
};

const triggerNoiseBurst = (now: number, filterType: BiquadFilterType, freq: number, q: number, peak: number, duration: number): void => {
  if (!sharedNoiseFilter || !sharedNoiseGain) return;
  try {
    sharedNoiseFilter.type = filterType;
    sharedNoiseFilter.frequency.cancelScheduledValues(now);
    sharedNoiseFilter.frequency.setValueAtTime(freq, now);
    sharedNoiseFilter.Q.cancelScheduledValues(now);
    sharedNoiseFilter.Q.setValueAtTime(q, now);

    const g = sharedNoiseGain.gain;
    g.cancelScheduledValues(now);
    g.setValueAtTime(0.0001, now);
    g.linearRampToValueAtTime(peak, now + 0.0015);
    g.exponentialRampToValueAtTime(0.0001, now + duration);
    g.setValueAtTime(0, now + duration + 0.002);
  } catch {}
};

const triggerSoundOnPool = (kind: KeySoundKind): void => {
  try {
    const ctx = getAudioContext();
    if (!ctx || !ensurePersistentPool(ctx)) return;

    const rawNow = ctx.currentTime;
    const now = Math.max(rawNow, lastAudioStartTime + 0.004);
    if (now - rawNow > 0.06) {
      lastAudioStartTime = rawNow;
      return;
    }
    lastAudioStartTime = now;
    scheduleIdleSuspend();

    const voice = sharedVoicePool[nextVoiceIdx % sharedVoicePool.length];
    nextVoiceIdx = (nextVoiceIdx + 1) % sharedVoicePool.length;

    const { osc, filter, gain } = voice;

    if (kind === 'delete') {
      osc.type = 'triangle';
      osc.frequency.cancelScheduledValues(now);
      osc.frequency.setValueAtTime(285, now);
      osc.frequency.exponentialRampToValueAtTime(84, now + 0.044);

      filter.type = 'lowpass';
      filter.Q.cancelScheduledValues(now);
      filter.Q.setValueAtTime(1.1, now);
      filter.frequency.cancelScheduledValues(now);
      filter.frequency.setValueAtTime(540, now);
      filter.frequency.exponentialRampToValueAtTime(210, now + 0.044);

      gain.gain.cancelScheduledValues(now);
      gain.gain.setValueAtTime(0.0005, now);
      gain.gain.linearRampToValueAtTime(0.115, now + 0.0025);
      gain.gain.exponentialRampToValueAtTime(0.0005, now + 0.046);
      gain.gain.setValueAtTime(0, now + 0.049);

      triggerNoiseBurst(now, 'lowpass', 420, 0.9, 0.03, 0.015);
      return;
    }

    if (kind === 'enter') {
      osc.type = 'triangle';
      osc.frequency.cancelScheduledValues(now);
      osc.frequency.setValueAtTime(410, now);
      osc.frequency.exponentialRampToValueAtTime(540, now + 0.024);

      filter.type = 'lowpass';
      filter.Q.cancelScheduledValues(now);
      filter.Q.setValueAtTime(0.8, now);
      filter.frequency.cancelScheduledValues(now);
      filter.frequency.setValueAtTime(2400, now);

      gain.gain.cancelScheduledValues(now);
      gain.gain.setValueAtTime(0.0005, now);
      gain.gain.linearRampToValueAtTime(0.095, now + 0.002);
      gain.gain.exponentialRampToValueAtTime(0.0005, now + 0.032);
      gain.gain.setValueAtTime(0, now + 0.035);

      if (sharedChimeVoice) {
        const chime = sharedChimeVoice;
        chime.osc.type = 'sine';
        chime.osc.frequency.cancelScheduledValues(now);
        chime.osc.frequency.setValueAtTime(660, now + 0.008);
        chime.osc.frequency.exponentialRampToValueAtTime(920, now + 0.054);

        chime.filter.type = 'lowpass';
        chime.filter.frequency.cancelScheduledValues(now);
        chime.filter.frequency.setValueAtTime(3200, now);

        chime.gain.gain.cancelScheduledValues(now);
        chime.gain.gain.setValueAtTime(0.0005, now);
        chime.gain.gain.setValueAtTime(0.0008, now + 0.008);
        chime.gain.gain.linearRampToValueAtTime(0.088, now + 0.014);
        chime.gain.gain.exponentialRampToValueAtTime(0.0005, now + 0.056);
        chime.gain.gain.setValueAtTime(0, now + 0.06);
      }
      return;
    }

    let startFreq = 860;
    let endFreq = 290;
    let duration = 0.018;
    let peakGain = 0.078;
    let oscType: OscillatorType = 'triangle';
    let filterFreq = 1700;

    switch (kind) {
      case 'space':
        startFreq = 360;
        endFreq = 135;
        duration = 0.023;
        peakGain = 0.092;
        filterFreq = 980;
        break;
      case 'modifier':
        startFreq = 820;
        endFreq = 500;
        duration = 0.015;
        peakGain = 0.06;
        oscType = 'sine';
        filterFreq = 1850;
        break;
      case 'key':
      default:
        startFreq = 860;
        endFreq = 290;
        duration = 0.018;
        peakGain = 0.078;
        filterFreq = 1700;
        break;
    }

    osc.type = oscType;
    osc.frequency.cancelScheduledValues(now);
    osc.frequency.setValueAtTime(startFreq, now);
    osc.frequency.exponentialRampToValueAtTime(Math.max(60, endFreq), now + duration);

    filter.type = 'lowpass';
    filter.Q.cancelScheduledValues(now);
    filter.Q.setValueAtTime(0.8, now);
    filter.frequency.cancelScheduledValues(now);
    filter.frequency.setValueAtTime(filterFreq, now);

    gain.gain.cancelScheduledValues(now);
    gain.gain.setValueAtTime(0.0005, now);
    gain.gain.linearRampToValueAtTime(peakGain, now + 0.0018);
    gain.gain.exponentialRampToValueAtTime(0.0005, now + duration);
    gain.gain.setValueAtTime(0, now + duration + 0.003);

    if (kind === 'key') {
      triggerNoiseBurst(now, 'bandpass', 1900, 1.2, 0.02, 0.008);
    }
  } catch {
    // Web Audio API unavailable or blocked
  }
};

export const warmupKeyboardAudio = (): void => {
  const runWarmup = () => {
    try {
      const ctx = getAudioContext();
      if (!ctx) return;
      ensurePersistentPool(ctx);
      scheduleIdleSuspend();
    } catch {
      // Ignore autoplay restriction errors
    }
  };
  if (typeof queueMicrotask === 'function') {
    queueMicrotask(runWarmup);
  } else {
    setTimeout(runWarmup, 0);
  }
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
  pendingKind = kind;
  if (isPlaybackQueued) return;
  isPlaybackQueued = true;

  const dispatchNonBlocking = () => {
    isPlaybackQueued = false;
    triggerSoundOnPool(pendingKind);
  };

  if (typeof queueMicrotask === 'function') {
    queueMicrotask(dispatchNonBlocking);
  } else {
    Promise.resolve().then(dispatchNonBlocking).catch(() => {
      isPlaybackQueued = false;
    });
  }
};

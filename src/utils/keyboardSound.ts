export type KeySoundKind = 'key' | 'space' | 'enter' | 'delete' | 'modifier';

const KEYBOARD_SOUND_STORAGE_KEY = 'office_keyboard_sound_enabled_v1';

let sharedAudioCtx: AudioContext | null = null;
let sharedMasterBus: AudioNode | null = null;
let sharedNoiseBuffer: AudioBuffer | null = null;
let lastAudioStartTime = 0;

const resetAudioGraph = (): void => {
  sharedAudioCtx = null;
  sharedMasterBus = null;
  sharedNoiseBuffer = null;
  lastAudioStartTime = 0;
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
    sharedAudioCtx.resume().catch(() => {});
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

const getClickNoiseBuffer = (ctx: AudioContext): AudioBuffer | null => {
  if (sharedNoiseBuffer && sharedNoiseBuffer.sampleRate === ctx.sampleRate) {
    return sharedNoiseBuffer;
  }
  try {
    const length = Math.max(128, Math.floor(ctx.sampleRate * 0.016));
    const buffer = ctx.createBuffer(1, length, ctx.sampleRate);
    const data = buffer.getChannelData(0);
    for (let i = 0; i < length; i++) {
      const env = Math.pow(1 - i / length, 2.2);
      data[i] = (Math.random() * 2 - 1) * env;
    }
    sharedNoiseBuffer = buffer;
    return sharedNoiseBuffer;
  } catch {
    return null;
  }
};

export const warmupKeyboardAudio = (): void => {
  try {
    const ctx = getAudioContext();
    if (!ctx) return;
    getMasterBus(ctx);
    getClickNoiseBuffer(ctx);
  } catch {
    // Ignore autoplay restriction errors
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
  try {
    const ctx = getAudioContext();
    if (!ctx) return;

    const bus = getMasterBus(ctx);
    const rawNow = ctx.currentTime;
    const now = Math.max(rawNow, lastAudioStartTime + 0.004);
    if (now - rawNow > 0.06) {
      lastAudioStartTime = rawNow;
      return;
    }
    lastAudioStartTime = now;

    if (kind === 'delete') {
      // Muted descending mechanical thud — clearly distinct from normal keys & enter
      const osc = ctx.createOscillator();
      const filter = ctx.createBiquadFilter();
      const gain = ctx.createGain();

      osc.type = 'triangle';
      osc.frequency.setValueAtTime(285, now);
      osc.frequency.exponentialRampToValueAtTime(84, now + 0.044);

      filter.type = 'lowpass';
      filter.Q.setValueAtTime(1.1, now);
      filter.frequency.setValueAtTime(540, now);
      filter.frequency.exponentialRampToValueAtTime(210, now + 0.044);

      gain.gain.setValueAtTime(0.001, now);
      gain.gain.linearRampToValueAtTime(0.115, now + 0.0025);
      gain.gain.exponentialRampToValueAtTime(0.0008, now + 0.046);

      osc.connect(filter);
      filter.connect(gain);
      gain.connect(bus);

      osc.start(now);
      osc.stop(now + 0.05);

      const noiseBuf = getClickNoiseBuffer(ctx);
      if (noiseBuf) {
        const src = ctx.createBufferSource();
        const nf = ctx.createBiquadFilter();
        const ng = ctx.createGain();
        src.buffer = noiseBuf;
        nf.type = 'lowpass';
        nf.frequency.setValueAtTime(420, now);
        ng.gain.setValueAtTime(0.032, now);
        ng.gain.exponentialRampToValueAtTime(0.0008, now + 0.015);
        src.connect(nf);
        nf.connect(ng);
        ng.connect(bus);
        src.start(now);
        src.stop(now + 0.018);
      }
      return;
    }

    if (kind === 'enter') {
      // Clear dual-stage new-line / paragraph confirmation tone — distinct from delete & normal keys
      const baseOsc = ctx.createOscillator();
      const chimeOsc = ctx.createOscillator();
      const baseGain = ctx.createGain();
      const chimeGain = ctx.createGain();

      baseOsc.type = 'triangle';
      baseOsc.frequency.setValueAtTime(410, now);
      baseOsc.frequency.exponentialRampToValueAtTime(540, now + 0.024);

      baseGain.gain.setValueAtTime(0.001, now);
      baseGain.gain.linearRampToValueAtTime(0.095, now + 0.002);
      baseGain.gain.exponentialRampToValueAtTime(0.0008, now + 0.032);

      chimeOsc.type = 'sine';
      chimeOsc.frequency.setValueAtTime(660, now + 0.008);
      chimeOsc.frequency.exponentialRampToValueAtTime(920, now + 0.054);

      chimeGain.gain.setValueAtTime(0.0008, now);
      chimeGain.gain.setValueAtTime(0.001, now + 0.008);
      chimeGain.gain.linearRampToValueAtTime(0.088, now + 0.014);
      chimeGain.gain.exponentialRampToValueAtTime(0.0008, now + 0.056);

      baseOsc.connect(baseGain);
      baseGain.connect(bus);
      chimeOsc.connect(chimeGain);
      chimeGain.connect(bus);

      baseOsc.start(now);
      baseOsc.stop(now + 0.036);
      chimeOsc.start(now + 0.007);
      chimeOsc.stop(now + 0.06);
      return;
    }

    const osc = ctx.createOscillator();
    const filter = ctx.createBiquadFilter();
    const gain = ctx.createGain();
    filter.type = 'lowpass';

    let startFreq = 860;
    let endFreq = 290;
    let duration = 0.018;
    let peakGain = 0.078;
    let oscType: OscillatorType = 'triangle';

    switch (kind) {
      case 'space':
        startFreq = 360;
        endFreq = 135;
        duration = 0.023;
        peakGain = 0.092;
        filter.frequency.setValueAtTime(980, now);
        break;
      case 'modifier':
        startFreq = 820;
        endFreq = 500;
        duration = 0.015;
        peakGain = 0.06;
        oscType = 'sine';
        filter.frequency.setValueAtTime(1850, now);
        break;
      case 'key':
      default:
        startFreq = 860;
        endFreq = 290;
        duration = 0.018;
        peakGain = 0.078;
        filter.frequency.setValueAtTime(1700, now);
        break;
    }

    osc.type = oscType;
    osc.frequency.setValueAtTime(startFreq, now);
    osc.frequency.exponentialRampToValueAtTime(Math.max(60, endFreq), now + duration);

    gain.gain.setValueAtTime(0.001, now);
    gain.gain.linearRampToValueAtTime(peakGain, now + 0.0018);
    gain.gain.exponentialRampToValueAtTime(0.0008, now + duration);

    osc.connect(filter);
    filter.connect(gain);
    gain.connect(bus);

    osc.start(now);
    osc.stop(now + duration + 0.005);

    if (kind === 'key') {
      const noiseBuf = getClickNoiseBuffer(ctx);
      if (noiseBuf) {
        const src = ctx.createBufferSource();
        const nf = ctx.createBiquadFilter();
        const ng = ctx.createGain();
        src.buffer = noiseBuf;
        nf.type = 'bandpass';
        nf.frequency.setValueAtTime(1900, now);
        nf.Q.setValueAtTime(1.2, now);
        ng.gain.setValueAtTime(0.02, now);
        ng.gain.exponentialRampToValueAtTime(0.0008, now + 0.007);
        src.connect(nf);
        nf.connect(ng);
        ng.connect(bus);
        src.start(now);
        src.stop(now + 0.01);
      }
    }
  } catch {
    // Web Audio API unavailable or blocked
  }
};

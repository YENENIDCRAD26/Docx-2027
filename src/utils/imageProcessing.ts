/**
 * Advanced Canvas Image Processing, Smart Background Removal,
 * Shape Masking, Freehand/Rect Cropping, and Brush/Eraser Utilities.
 * Produces crisp PNG data URLs with full Alpha transparency for 100% Editor/Print/PDF parity.
 */

export type ImageShapeType =
  | 'none'
  | 'circle'
  | 'square'
  | 'triangle'
  | 'hexagon'
  | 'octagon'
  | 'diamond'
  | 'star'
  | 'heart';

export type ImageInteractiveToolMode =
  | 'none'
  | 'crop-rect'
  | 'crop-free'
  | 'cutout-lasso'
  | 'cutout-brush'
  | 'cutout-eraser';

export interface ActiveWordImageFormatState {
  isSelected: boolean;
  wrapMode: 'inline' | 'float-right' | 'float-left' | 'in-front' | 'behind';
  isFree: boolean;
  aspectLocked: boolean;
  shape: ImageShapeType;
  brightness: number;
  contrast: number;
  saturation: number;
  opacity: number;
  rotation: number;
  flipH: boolean;
  flipV: boolean;
  skewX: number;
  skewY: number;
  curvePreset: 'normal' | 'bw' | 'sepia' | 'vivid' | 'high-contrast';
  borderWidth: number;
  borderColor: string;
  borderStyle: 'none' | 'solid' | 'dashed' | 'double' | 'outline-only';
  bgFill: string;
  shadowType: 'none' | 'outer' | 'inner' | 'bottom' | 'frame';
  shadowSize: number;
  shadowBlur: number;
  toolMode: ImageInteractiveToolMode;
  brushSize: number;
  brushHardness: number;
  hideBackgroundPreview: boolean;
  canUndo: boolean;
  canRedo: boolean;
  pageCount: number;
  currentPageIdx: number;
  widthPercent?: number;
  zIndex?: number;
}

export const DEFAULT_IMAGE_FORMAT_STATE: ActiveWordImageFormatState = {
  isSelected: false,
  wrapMode: 'inline',
  isFree: false,
  aspectLocked: true,
  shape: 'none',
  brightness: 100,
  contrast: 100,
  saturation: 100,
  opacity: 100,
  rotation: 0,
  flipH: false,
  flipV: false,
  skewX: 0,
  skewY: 0,
  curvePreset: 'normal',
  borderWidth: 0,
  borderColor: '#1e3a8a',
  borderStyle: 'none',
  bgFill: 'transparent',
  shadowType: 'none',
  shadowSize: 10,
  shadowBlur: 18,
  toolMode: 'none',
  brushSize: 22,
  brushHardness: 80,
  hideBackgroundPreview: false,
  canUndo: false,
  canRedo: false,
  pageCount: 1,
  currentPageIdx: 0,
  zIndex: 10,
};

export const SHAPE_CLIP_PATHS: Record<ImageShapeType, string> = {
  none: 'none',
  circle: 'circle(50% at 50% 50%)',
  square: 'inset(0% round 14px)',
  triangle: 'polygon(50% 2%, 98% 98%, 2% 98%)',
  hexagon: 'polygon(25% 3%, 75% 3%, 98% 50%, 75% 97%, 25% 97%, 2% 50%)',
  octagon: 'polygon(30% 2%, 70% 2%, 98% 30%, 98% 70%, 70% 98%, 30% 98%, 2% 70%, 2% 30%)',
  diamond: 'polygon(50% 2%, 98% 50%, 50% 98%, 2% 50%)',
  star: 'polygon(50% 2%, 61% 35%, 97% 35%, 68% 57%, 79% 92%, 50% 71%, 21% 92%, 32% 57%, 3% 35%, 39% 35%)',
  heart: 'polygon(50% 92%, 14% 62%, 4% 40%, 10% 20%, 26% 10%, 42% 16%, 50% 28%, 58% 16%, 74% 10%, 90% 20%, 96% 40%, 86% 62%)',
};

export function loadImageElementAsync(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => resolve(img);
    img.onerror = (err) => reject(err);
    img.src = src;
  });
}

function createHiResCanvasFromImage(img: HTMLImageElement, maxDim = 1600): {
  canvas: HTMLCanvasElement;
  ctx: CanvasRenderingContext2D;
  width: number;
  height: number;
} {
  const natW = Math.max(1, img.naturalWidth || img.width || 400);
  const natH = Math.max(1, img.naturalHeight || img.height || 400);
  const scale = Math.min(1, maxDim / Math.max(natW, natH));
  const width = Math.max(1, Math.round(natW * scale));
  const height = Math.max(1, Math.round(natH * scale));
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) throw new Error('Canvas 2D context unavailable');
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(img, 0, 0, width, height);
  return { canvas, ctx, width, height };
}

/**
 * Smart Background Removal (Flood-fill + edge color distance with smooth feathering).
 * Removes uniform/gradient backdrops starting from image perimeter and outputs transparent PNG.
 */
export async function smartRemoveImageBackground(
  src: string,
  tolerance = 42
): Promise<string> {
  const img = await loadImageElementAsync(src);
  const { canvas, ctx, width, height } = createHiResCanvasFromImage(img, 1200);
  const imageData = ctx.getImageData(0, 0, width, height);
  const data = imageData.data;

  // Sample 8 border anchor colors (corners + mid-edges)
  const samplePoints: Array<[number, number]> = [
    [2, 2],
    [width - 3, 2],
    [2, height - 3],
    [width - 3, height - 3],
    [Math.floor(width / 2), 2],
    [Math.floor(width / 2), height - 3],
    [2, Math.floor(height / 2)],
    [width - 3, Math.floor(height / 2)],
  ];

  const anchors: Array<[number, number, number]> = [];
  for (const [sx, sy] of samplePoints) {
    const cx = Math.max(0, Math.min(width - 1, sx));
    const cy = Math.max(0, Math.min(height - 1, sy));
    const idx = (cy * width + cx) * 4;
    if (data[idx + 3] > 20) {
      anchors.push([data[idx], data[idx + 1], data[idx + 2]]);
    }
  }

  if (anchors.length === 0) {
    return canvas.toDataURL('image/png');
  }

  const minColorDist = (r: number, g: number, b: number): number => {
    let min = 999;
    for (let i = 0; i < anchors.length; i++) {
      const [ar, ag, ab] = anchors[i];
      const d = Math.sqrt(
        (r - ar) * (r - ar) * 0.3 +
        (g - ag) * (g - ag) * 0.59 +
        (b - ab) * (b - ab) * 0.11
      );
      if (d < min) min = d;
    }
    return min;
  };

  // BFS Flood-Fill from all image edges to avoid punching holes inside foreground subjects
  const totalPixels = width * height;
  const visited = new Uint8Array(totalPixels);
  const queue = new Int32Array(totalPixels);
  let head = 0;
  let tail = 0;

  const enqueueIfBg = (x: number, y: number) => {
    const p = y * width + x;
    if (visited[p]) return;
    const idx = p * 4;
    const alpha = data[idx + 3];
    if (alpha <= 10) {
      visited[p] = 1;
      queue[tail++] = p;
      return;
    }
    const dist = minColorDist(data[idx], data[idx + 1], data[idx + 2]);
    if (dist <= tolerance) {
      visited[p] = 1;
      queue[tail++] = p;
    }
  };

  for (let x = 0; x < width; x++) {
    enqueueIfBg(x, 0);
    enqueueIfBg(x, height - 1);
  }
  for (let y = 0; y < height; y++) {
    enqueueIfBg(0, y);
    enqueueIfBg(width - 1, y);
  }

  while (head < tail) {
    const p = queue[head++];
    const idx = p * 4;
    const dist = minColorDist(data[idx], data[idx + 1], data[idx + 2]);
    // Smooth edge feathering between tolerance*0.65 and tolerance
    if (dist <= tolerance * 0.68) {
      data[idx + 3] = 0;
    } else {
      const ratio = (dist - tolerance * 0.68) / (tolerance * 0.32);
      data[idx + 3] = Math.round(data[idx + 3] * Math.max(0, Math.min(1, ratio * 0.45)));
    }

    const x = p % width;
    const y = (p - x) / width;
    if (x > 0) enqueueIfBg(x - 1, y);
    if (x < width - 1) enqueueIfBg(x + 1, y);
    if (y > 0) enqueueIfBg(x, y - 1);
    if (y < height - 1) enqueueIfBg(x, y + 1);
  }

  ctx.putImageData(imageData, 0, 0);
  return canvas.toDataURL('image/png');
}

/**
 * Rectangular Crop by percentage bounds (0..100).
 */
export async function cropImageByRectPercent(
  src: string,
  bounds: { top: number; right: number; bottom: number; left: number }
): Promise<string> {
  const img = await loadImageElementAsync(src);
  const natW = Math.max(1, img.naturalWidth || img.width || 400);
  const natH = Math.max(1, img.naturalHeight || img.height || 400);

  const sx = Math.max(0, (bounds.left / 100) * natW);
  const sy = Math.max(0, (bounds.top / 100) * natH);
  const sw = Math.max(12, natW - sx - (bounds.right / 100) * natW);
  const sh = Math.max(12, natH - sy - (bounds.bottom / 100) * natH);

  const canvas = document.createElement('canvas');
  canvas.width = Math.round(sw);
  canvas.height = Math.round(sh);
  const ctx = canvas.getContext('2d');
  if (!ctx) return src;
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(img, sx, sy, sw, sh, 0, 0, canvas.width, canvas.height);
  return canvas.toDataURL('image/png');
}

/**
 * Freehand Polygon Crop / Cutout using normalized points (0..1 relative to image box).
 * mode = 'keep-inside' crops cleanly to polygon bounding box with transparent PNG outside.
 * mode = 'remove-inside' punches out the selected region as transparent PNG.
 */
export async function cropImageByPolygon(
  src: string,
  normalizedPoints: Array<{ x: number; y: number }>,
  mode: 'keep-inside' | 'remove-inside' = 'keep-inside'
): Promise<string> {
  if (normalizedPoints.length < 3) return src;
  const img = await loadImageElementAsync(src);
  const { canvas, ctx, width, height } = createHiResCanvasFromImage(img, 1400);

  if (mode === 'remove-inside') {
    ctx.save();
    ctx.globalCompositeOperation = 'destination-out';
    ctx.beginPath();
    normalizedPoints.forEach((pt, idx) => {
      const px = pt.x * width;
      const py = pt.y * height;
      if (idx === 0) ctx.moveTo(px, py);
      else ctx.lineTo(px, py);
    });
    ctx.closePath();
    ctx.fill();
    ctx.restore();
    return canvas.toDataURL('image/png');
  }

  // Keep inside & trim to polygon bounding box
  let minX = width;
  let minY = height;
  let maxX = 0;
  let maxY = 0;
  normalizedPoints.forEach((pt) => {
    const px = Math.max(0, Math.min(width, pt.x * width));
    const py = Math.max(0, Math.min(height, pt.y * height));
    if (px < minX) minX = px;
    if (py < minY) minY = py;
    if (px > maxX) maxX = px;
    if (py > maxY) maxY = py;
  });

  const outW = Math.max(16, Math.round(maxX - minX));
  const outH = Math.max(16, Math.round(maxY - minY));
  const outCanvas = document.createElement('canvas');
  outCanvas.width = outW;
  outCanvas.height = outH;
  const outCtx = outCanvas.getContext('2d');
  if (!outCtx) return src;

  outCtx.imageSmoothingEnabled = true;
  outCtx.imageSmoothingQuality = 'high';
  outCtx.beginPath();
  normalizedPoints.forEach((pt, idx) => {
    const px = pt.x * width - minX;
    const py = pt.y * height - minY;
    if (idx === 0) outCtx.moveTo(px, py);
    else outCtx.lineTo(px, py);
  });
  outCtx.closePath();
  outCtx.clip();
  outCtx.drawImage(canvas, -minX, -minY);
  return outCanvas.toDataURL('image/png');
}

/**
 * Applies a brush/eraser alpha stroke mask overlay onto an image and returns a PNG data URL.
 * erasedCanvas contains the painted strokes to subtract (or restore if originalSrc is passed).
 */
export async function applyEraserMaskToImage(
  currentSrc: string,
  maskCanvas: HTMLCanvasElement,
  maskMode: 'erase' | 'restore',
  originalSrc?: string
): Promise<string> {
  const img = await loadImageElementAsync(currentSrc);
  const { canvas, ctx, width, height } = createHiResCanvasFromImage(img, 1400);

  if (maskMode === 'erase') {
    ctx.save();
    ctx.globalCompositeOperation = 'destination-out';
    ctx.drawImage(maskCanvas, 0, 0, width, height);
    ctx.restore();
    return canvas.toDataURL('image/png');
  }

  // Restore brush: paint pixels from originalSrc where maskCanvas was painted
  if (!originalSrc) return canvas.toDataURL('image/png');
  const origImg = await loadImageElementAsync(originalSrc);
  const restoreLayer = document.createElement('canvas');
  restoreLayer.width = width;
  restoreLayer.height = height;
  const rCtx = restoreLayer.getContext('2d');
  if (!rCtx) return canvas.toDataURL('image/png');

  rCtx.drawImage(maskCanvas, 0, 0, width, height);
  rCtx.globalCompositeOperation = 'source-in';
  rCtx.drawImage(origImg, 0, 0, width, height);

  ctx.drawImage(restoreLayer, 0, 0, width, height);
  return canvas.toDataURL('image/png');
}

/**
 * Builds the exact CSS filter, transform, border, boxShadow, clipPath, and background string
 * so Editor, Print Preview, and PDF Export match 100%.
 */
export function applyImageFormatStylesToElement(
  img: HTMLImageElement,
  state: Partial<ActiveWordImageFormatState>
) {
  if (state.shape !== undefined) {
    const clip = SHAPE_CLIP_PATHS[state.shape] || 'none';
    img.style.clipPath = clip === 'none' ? '' : clip;
    (img.style as any).webkitClipPath = clip === 'none' ? '' : clip;
    img.setAttribute('data-image-shape', state.shape);
    if (state.shape === 'circle') {
      img.style.borderRadius = '50%';
    } else if (state.shape === 'square') {
      img.style.borderRadius = '14px';
    } else {
      img.style.borderRadius = '';
    }
  }

    if (
    state.brightness !== undefined ||
    state.contrast !== undefined ||
    state.saturation !== undefined ||
    state.curvePreset !== undefined ||
    state.shape !== undefined ||
    state.shadowType !== undefined ||
    state.shadowSize !== undefined ||
    state.shadowBlur !== undefined
  ) {
    const b = state.brightness ?? Number(img.getAttribute('data-brightness') || 100);
    const c = state.contrast ?? Number(img.getAttribute('data-contrast') || 100);
    const s = state.saturation ?? Number(img.getAttribute('data-saturation') || 100);
    const curve = state.curvePreset ?? ((img.getAttribute('data-curve') as ActiveWordImageFormatState['curvePreset']) || 'normal');
    const activeShape = state.shape ?? ((img.getAttribute('data-image-shape') as ImageShapeType) || 'none');
    const activeShadowType = state.shadowType ?? ((img.getAttribute('data-shadow-type') as ActiveWordImageFormatState['shadowType']) || 'none');
    const activeShadowSz = state.shadowSize ?? Number(img.getAttribute('data-shadow-size') || 10);
    const activeShadowBlur = state.shadowBlur ?? Number(img.getAttribute('data-shadow-blur') || 18);

    img.setAttribute('data-brightness', String(b));
    img.setAttribute('data-contrast', String(c));
    img.setAttribute('data-saturation', String(s));
    img.setAttribute('data-curve', curve);

    const parts: string[] = [];
    if (b !== 100) parts.push(`brightness(${b}%)`);
    if (c !== 100) parts.push(`contrast(${c}%)`);
    if (s !== 100) parts.push(`saturate(${s}%)`);
    if (curve === 'bw') parts.push('grayscale(100%)');
    else if (curve === 'sepia') parts.push('sepia(80%)');
    else if (curve === 'vivid') parts.push('saturate(135%) contrast(108%)');
    else if (curve === 'high-contrast') parts.push('contrast(135%) brightness(104%)');

    // When a clip-path shape mask is active, box-shadow gets clipped; add drop-shadow so shadow contours the shape!
    if (activeShape !== 'none' && activeShadowType !== 'none') {
      const dsY = activeShadowType === 'bottom' ? activeShadowSz : Math.round(activeShadowSz * 0.5);
      parts.push(`drop-shadow(0px ${dsY}px ${Math.max(2, Math.round(activeShadowBlur * 0.65))}px rgba(15, 23, 42, 0.38))`);
    }

    img.style.filter = parts.join(' ');
  }

  if (state.opacity !== undefined) {
    img.style.opacity = `${Math.max(0.05, Math.min(1, state.opacity / 100))}`;
    img.setAttribute('data-opacity', String(state.opacity));
  }

  if (
    state.rotation !== undefined ||
    state.flipH !== undefined ||
    state.flipV !== undefined ||
    state.skewX !== undefined ||
    state.skewY !== undefined
  ) {
    const rot = state.rotation ?? Number(img.getAttribute('data-rotation') || 0);
    const fh = state.flipH ?? (img.getAttribute('data-flip-h') === 'true');
    const fv = state.flipV ?? (img.getAttribute('data-flip-v') === 'true');
    const sx = state.skewX ?? Number(img.getAttribute('data-skew-x') || 0);
    const sy = state.skewY ?? Number(img.getAttribute('data-skew-y') || 0);

    img.setAttribute('data-rotation', String(rot));
    img.setAttribute('data-flip-h', fh ? 'true' : 'false');
    img.setAttribute('data-flip-v', fv ? 'true' : 'false');
    img.setAttribute('data-skew-x', String(sx));
    img.setAttribute('data-skew-y', String(sy));

    const tParts: string[] = [];
    if (rot !== 0) tParts.push(`rotate(${rot}deg)`);
    if (fh) tParts.push('scaleX(-1)');
    if (fv) tParts.push('scaleY(-1)');
    if (sx !== 0 || sy !== 0) tParts.push(`skew(${sx}deg, ${sy}deg)`);
    img.style.transform = tParts.join(' ');
  }

  if (
    state.borderStyle !== undefined ||
    state.borderWidth !== undefined ||
    state.borderColor !== undefined
  ) {
    const bs = state.borderStyle ?? ((img.getAttribute('data-border-style') as ActiveWordImageFormatState['borderStyle']) || 'none');
    const bw = state.borderWidth ?? Number(img.getAttribute('data-border-width') || 0);
    const bc = state.borderColor ?? (img.getAttribute('data-border-color') || '#1e3a8a');

    img.setAttribute('data-border-style', bs);
    img.setAttribute('data-border-width', String(bw));
    img.setAttribute('data-border-color', bc);

    if (bs === 'none' || bw <= 0) {
      img.style.border = '';
      img.style.outline = '';
      img.style.padding = '';
    } else if (bs === 'outline-only') {
      img.style.border = `${bw}px solid ${bc}`;
      img.style.padding = '3px';
      img.style.outline = `1px solid ${bc}`;
    } else {
      img.style.border = `${bw}px ${bs} ${bc}`;
      img.style.outline = '';
    }
  }

  if (state.bgFill !== undefined) {
    img.setAttribute('data-bg-fill', state.bgFill);
    img.style.background = state.bgFill === 'transparent' ? '' : state.bgFill;
  }

  if (
    state.shadowType !== undefined ||
    state.shadowSize !== undefined ||
    state.shadowBlur !== undefined
  ) {
    const st = state.shadowType ?? ((img.getAttribute('data-shadow-type') as ActiveWordImageFormatState['shadowType']) || 'none');
    const sz = state.shadowSize ?? Number(img.getAttribute('data-shadow-size') || 10);
    const sb = state.shadowBlur ?? Number(img.getAttribute('data-shadow-blur') || 18);

    img.setAttribute('data-shadow-type', st);
    img.setAttribute('data-shadow-size', String(sz));
    img.setAttribute('data-shadow-blur', String(sb));

    if (st === 'none') {
      img.style.boxShadow = '';
    } else if (st === 'outer') {
      img.style.boxShadow = `0 ${Math.round(sz * 0.6)}px ${sb}px rgba(15, 23, 42, 0.32), 0 0 0 1px rgba(15,23,42,0.08)`;
    } else if (st === 'inner') {
      img.style.boxShadow = `inset 0 0 ${sb}px ${Math.round(sz * 0.4)}px rgba(15, 23, 42, 0.35)`;
    } else if (st === 'bottom') {
      img.style.boxShadow = `0 ${sz}px ${sb}px -2px rgba(15, 23, 42, 0.42)`;
    } else if (st === 'frame') {
      img.style.boxShadow = `0 ${Math.round(sz * 0.5)}px ${sb}px rgba(15,23,42,0.28), 0 0 0 4px #ffffff, 0 0 0 6px #cbd5e1`;
    }
  }
}

export function readImageFormatStateFromElement(
  img: HTMLImageElement,
  extra: Partial<ActiveWordImageFormatState> = {}
): ActiveWordImageFormatState {
  const cs = typeof window !== 'undefined' ? window.getComputedStyle(img) : null;
  const isFree = cs?.position === 'absolute' || img.getAttribute('data-free-position') === 'true';
  const wrapAttr = (img.getAttribute('data-wrap-mode') as ActiveWordImageFormatState['wrapMode']) || (isFree ? 'in-front' : 'inline');

  return {
    ...DEFAULT_IMAGE_FORMAT_STATE,
    isSelected: true,
    wrapMode: wrapAttr,
    isFree,
    aspectLocked: img.getAttribute('data-aspect-locked') !== 'false',
    shape: (img.getAttribute('data-image-shape') as ImageShapeType) || 'none',
    brightness: Number(img.getAttribute('data-brightness') || 100),
    contrast: Number(img.getAttribute('data-contrast') || 100),
    saturation: Number(img.getAttribute('data-saturation') || 100),
    opacity: Number(img.getAttribute('data-opacity') || (img.style.opacity ? Math.round(parseFloat(img.style.opacity) * 100) : 100)),
    rotation: Number(img.getAttribute('data-rotation') || (img.style.transform?.match(/rotate\((-?\d+)deg\)/)?.[1] || 0)),
    flipH: img.getAttribute('data-flip-h') === 'true',
    flipV: img.getAttribute('data-flip-v') === 'true',
    skewX: Number(img.getAttribute('data-skew-x') || 0),
    skewY: Number(img.getAttribute('data-skew-y') || 0),
    curvePreset: (img.getAttribute('data-curve') as ActiveWordImageFormatState['curvePreset']) || 'normal',
    borderWidth: Number(img.getAttribute('data-border-width') || 0),
    borderColor: img.getAttribute('data-border-color') || '#1e3a8a',
    borderStyle: (img.getAttribute('data-border-style') as ActiveWordImageFormatState['borderStyle']) || 'none',
    bgFill: img.getAttribute('data-bg-fill') || 'transparent',
    shadowType: (img.getAttribute('data-shadow-type') as ActiveWordImageFormatState['shadowType']) || 'none',
    shadowSize: Number(img.getAttribute('data-shadow-size') || 10),
    shadowBlur: Number(img.getAttribute('data-shadow-blur') || 18),
    hideBackgroundPreview: img.getAttribute('data-hide-bg-preview') === 'true',
    zIndex: Number(img.style.zIndex || img.getAttribute('data-z-index') || (isFree ? 25 : 10)),
    ...extra,
  };
}

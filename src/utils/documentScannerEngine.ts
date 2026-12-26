export interface NormalizedPoint {
  x: number; // 0..1
  y: number; // 0..1
}

export type ScannerOutputMode = 'true_color' | 'crisp_bw' | 'archival_gray';

export interface ScannerEnhanceOptions {
  mode: ScannerOutputMode;
  shadowRemoval: number; // 0..100
  sharpness: number; // 0..100
  brightness: number; // -50..50
  contrast: number; // -50..50
}

export interface DetectedQuadResult {
  corners: [NormalizedPoint, NormalizedPoint, NormalizedPoint, NormalizedPoint]; // TL, TR, BR, BL
  confidence: number; // 0..1
}

export const DEFAULT_SCANNER_CORNERS: [
  NormalizedPoint,
  NormalizedPoint,
  NormalizedPoint,
  NormalizedPoint
] = [
  { x: 0.06, y: 0.06 },
  { x: 0.94, y: 0.06 },
  { x: 0.94, y: 0.94 },
  { x: 0.06, y: 0.94 },
];

export const DEFAULT_ENHANCE_OPTIONS: ScannerEnhanceOptions = {
  mode: 'true_color',
  shadowRemoval: 78,
  sharpness: 48,
  brightness: 4,
  contrast: 16,
};

function clampByte(v: number): number {
  return v < 0 ? 0 : v > 255 ? 255 : Math.round(v);
}

function clamp01(v: number): number {
  return v < 0 ? 0 : v > 1 ? 1 : v;
}

/**
 * Loads an HTMLImageElement from a File, Blob, or data/object URL.
 */
export function loadImageElement(src: string | Blob): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    let revokeUrl: string | null = null;
    img.crossOrigin = 'anonymous';
    img.onload = () => {
      if (revokeUrl) URL.revokeObjectURL(revokeUrl);
      resolve(img);
    };
    img.onerror = () => {
      if (revokeUrl) URL.revokeObjectURL(revokeUrl);
      reject(new Error('تعذر قراءة الصورة المحددة.'));
    };
    if (typeof src === 'string') {
      img.src = src;
    } else {
      revokeUrl = URL.createObjectURL(src);
      img.src = revokeUrl;
    }
  });
}

/**
 * Converts a source image into a reasonably sized working canvas to keep mobile CPU/RAM responsive
 * while retaining high print fidelity.
 */
export function imageToWorkingCanvas(
  source: HTMLImageElement | HTMLCanvasElement,
  maxDimension = 1800
): HTMLCanvasElement {
  const sw = source instanceof HTMLImageElement ? source.naturalWidth || source.width : source.width;
  const sh = source instanceof HTMLImageElement ? source.naturalHeight || source.height : source.height;
  const scale = Math.min(1, maxDimension / Math.max(sw, sh, 1));
  const dw = Math.max(1, Math.round(sw * scale));
  const dh = Math.max(1, Math.round(sh * scale));
  const canvas = document.createElement('canvas');
  canvas.width = dw;
  canvas.height = dh;
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (ctx) {
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(source, 0, 0, dw, dh);
  }
  return canvas;
}

/**
 * Rotates a canvas by 90 degrees clockwise (or counter-clockwise if steps < 0).
 */
export function rotateCanvas90(source: HTMLCanvasElement, clockwise = true): HTMLCanvasElement {
  const out = document.createElement('canvas');
  out.width = source.height;
  out.height = source.width;
  const ctx = out.getContext('2d');
  if (!ctx) return source;
  ctx.save();
  if (clockwise) {
    ctx.translate(out.width, 0);
    ctx.rotate(Math.PI / 2);
  } else {
    ctx.translate(0, out.height);
    ctx.rotate(-Math.PI / 2);
  }
  ctx.drawImage(source, 0, 0);
  ctx.restore();
  return out;
}

/**
 * Computes luminance grayscale + 3x3 Gaussian blur + Sobel edge magnitude on a downscaled canvas.
 */
function computeSobelMap(
  source: HTMLCanvasElement,
  maxDim = 360
): { width: number; height: number; gray: Float32Array; grad: Float32Array } {
  const scale = Math.min(1, maxDim / Math.max(source.width, source.height, 1));
  const width = Math.max(16, Math.round(source.width * scale));
  const height = Math.max(16, Math.round(source.height * scale));
  const tmp = document.createElement('canvas');
  tmp.width = width;
  tmp.height = height;
  const ctx = tmp.getContext('2d', { willReadFrequently: true });
  const gray = new Float32Array(width * height);
  const blur = new Float32Array(width * height);
  const grad = new Float32Array(width * height);
  if (!ctx) return { width, height, gray, grad };

  ctx.drawImage(source, 0, 0, width, height);
  const { data } = ctx.getImageData(0, 0, width, height);
  for (let i = 0; i < width * height; i++) {
    const p = i * 4;
    gray[i] = 0.299 * data[p] + 0.587 * data[p + 1] + 0.114 * data[p + 2];
  }

  // 3x3 Gaussian blur to suppress paper texture noise
  for (let y = 1; y < height - 1; y++) {
    const row = y * width;
    for (let x = 1; x < width - 1; x++) {
      const idx = row + x;
      blur[idx] =
        (gray[idx - width - 1] + 2 * gray[idx - width] + gray[idx - width + 1] +
          2 * gray[idx - 1] + 4 * gray[idx] + 2 * gray[idx + 1] +
          gray[idx + width - 1] + 2 * gray[idx + width] + gray[idx + width + 1]) /
        16;
    }
  }

  for (let y = 1; y < height - 1; y++) {
    const row = y * width;
    for (let x = 1; x < width - 1; x++) {
      const idx = row + x;
      const gx =
        -blur[idx - width - 1] + blur[idx - width + 1] +
        -2 * blur[idx - 1] + 2 * blur[idx + 1] +
        -blur[idx + width - 1] + blur[idx + width + 1];
      const gy =
        -blur[idx - width - 1] - 2 * blur[idx - width] - blur[idx - width + 1] +
        blur[idx + width - 1] + 2 * blur[idx + width] + blur[idx + width + 1];
      grad[idx] = Math.hypot(gx, gy);
    }
  }

  return { width, height, gray: blur, grad };
}

/**
 * Automatically detects the 4 corners of a bright rectangular paper sheet against a darker desk/background,
 * falling back gracefully to smart document margins if the sheet already fills the frame.
 */
export function detectDocumentCorners(source: HTMLCanvasElement): DetectedQuadResult {
  const { width, height, gray, grad } = computeSobelMap(source, 320);

  // Estimate adaptive edge threshold using mean + std
  let sumG = 0;
  let sumG2 = 0;
  const total = width * height;
  for (let i = 0; i < total; i++) {
    sumG += grad[i];
    sumG2 += grad[i] * grad[i];
  }
  const meanG = sumG / Math.max(1, total);
  const stdG = Math.sqrt(Math.max(0, sumG2 / Math.max(1, total) - meanG * meanG));
  const edgeThreshold = Math.max(28, meanG + 1.15 * stdG);

  // Estimate brightness threshold comparing central region vs outer border
  let centerSum = 0;
  let centerCount = 0;
  let borderSum = 0;
  let borderCount = 0;
  const bx = Math.round(width * 0.06);
  const by = Math.round(height * 0.06);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const val = gray[y * width + x];
      if (x < bx || x >= width - bx || y < by || y >= height - by) {
        borderSum += val;
        borderCount++;
      } else if (x > width * 0.3 && x < width * 0.7 && y > height * 0.3 && y < height * 0.7) {
        centerSum += val;
        centerCount++;
      }
    }
  }
  const centerMean = centerSum / Math.max(1, centerCount);
  const borderMean = borderSum / Math.max(1, borderCount);
  const brightSheetOnDarkBg = centerMean - borderMean > 18;
  const brightThreshold = borderMean + (centerMean - borderMean) * 0.42;

  // Candidate points: extreme corners in normalized space using (x+y), (x-y), etc.
  let bestTL = { x: width * 0.06, y: height * 0.06, score: Infinity };
  let bestTR = { x: width * 0.94, y: height * 0.06, score: -Infinity };
  let bestBR = { x: width * 0.94, y: height * 0.94, score: -Infinity };
  let bestBL = { x: width * 0.06, y: height * 0.94, score: Infinity };
  let matchedPoints = 0;

  const padX = Math.max(3, Math.round(width * 0.02));
  const padY = Math.max(3, Math.round(height * 0.02));

  for (let y = padY; y < height - padY; y += 2) {
    const row = y * width;
    for (let x = padX; x < width - padX; x += 2) {
      const idx = row + x;
      const isEdge = grad[idx] >= edgeThreshold;
      const isBrightBound = brightSheetOnDarkBg && gray[idx] >= brightThreshold && isEdge;
      if (!isBrightBound && !(grad[idx] >= edgeThreshold * 1.45)) continue;

      matchedPoints++;
      // Reject noisy points that fall deep inside the center quadrant
      const inCenter =
        x > width * 0.25 && x < width * 0.75 && y > height * 0.25 && y < height * 0.75;
      if (inCenter) continue;

      const sSum = x + y;
      const sDiff = x - y;
      if (x <= width * 0.5 && y <= height * 0.5 && sSum < bestTL.score) {
        bestTL = { x, y, score: sSum };
      }
      if (x >= width * 0.5 && y <= height * 0.5 && sDiff > bestTR.score) {
        bestTR = { x, y, score: sDiff };
      }
      if (x >= width * 0.5 && y >= height * 0.5 && sSum > bestBR.score) {
        bestBR = { x, y, score: sSum };
      }
      if (x <= width * 0.5 && y >= height * 0.5 && sDiff < bestBL.score) {
        bestBL = { x, y, score: sDiff };
      }
    }
  }

  const corners: [NormalizedPoint, NormalizedPoint, NormalizedPoint, NormalizedPoint] = [
    { x: clamp01(bestTL.x / width), y: clamp01(bestTL.y / height) },
    { x: clamp01(bestTR.x / width), y: clamp01(bestTR.y / height) },
    { x: clamp01(bestBR.x / width), y: clamp01(bestBR.y / height) },
    { x: clamp01(bestBL.x / width), y: clamp01(bestBL.y / height) },
  ];

  // Validate quad area (must cover at least 22% of the frame to avoid degenerate inner boxes)
  const area =
    0.5 *
    Math.abs(
      corners[0].x * corners[1].y - corners[1].x * corners[0].y +
        corners[1].x * corners[2].y - corners[2].x * corners[1].y +
        corners[2].x * corners[3].y - corners[3].x * corners[2].y +
        corners[3].x * corners[0].y - corners[0].x * corners[3].y
    );

  const hasValidQuad = area >= 0.22 && area <= 0.99 && matchedPoints >= 40;
  if (!hasValidQuad) {
    return {
      corners: [
        { ...DEFAULT_SCANNER_CORNERS[0] },
        { ...DEFAULT_SCANNER_CORNERS[1] },
        { ...DEFAULT_SCANNER_CORNERS[2] },
        { ...DEFAULT_SCANNER_CORNERS[3] },
      ],
      confidence: 0.25,
    };
  }

  const confidence = clamp01((brightSheetOnDarkBg ? 0.55 : 0.35) + Math.min(0.45, area * 0.55));
  return { corners, confidence };
}

/**
 * Magnetically snaps a user-dragged normalized corner to the strongest Sobel edge
 * within a small local search window.
 */
export function snapCornerToNearestEdge(
  source: HTMLCanvasElement,
  point: NormalizedPoint,
  searchRadiusNormalized = 0.035
): NormalizedPoint {
  const { width, height, grad } = computeSobelMap(source, 320);
  const cx = Math.round(clamp01(point.x) * (width - 1));
  const cy = Math.round(clamp01(point.y) * (height - 1));
  const rx = Math.max(3, Math.round(searchRadiusNormalized * width));
  const ry = Math.max(3, Math.round(searchRadiusNormalized * height));

  let bestX = cx;
  let bestY = cy;
  let bestScore = 0;

  for (let y = Math.max(1, cy - ry); y <= Math.min(height - 2, cy + ry); y++) {
    for (let x = Math.max(1, cx - rx); x <= Math.min(width - 2, cx + rx); x++) {
      const g = grad[y * width + x];
      if (g < 35) continue;
      const dist = Math.hypot((x - cx) / rx, (y - cy) / ry);
      const score = g * (1 - 0.35 * dist);
      if (score > bestScore) {
        bestScore = score;
        bestX = x;
        bestY = y;
      }
    }
  }

  if (bestScore < 40) return point;
  return {
    x: clamp01(bestX / (width - 1)),
    y: clamp01(bestY / (height - 1)),
  };
}

/**
 * Solves an 8x8 linear system (Gaussian elimination with partial pivoting)
 * to compute the exact 3x3 projective homography mapping `dst -> src`.
 */
function solveHomography(
  dst: [number, number][],
  src: [number, number][]
): number[] | null {
  const A: number[][] = [];
  const b: number[] = [];

  for (let i = 0; i < 4; i++) {
    const [x, y] = dst[i];
    const [u, v] = src[i];
    A.push([x, y, 1, 0, 0, 0, -u * x, -u * y]);
    b.push(u);
    A.push([0, 0, 0, x, y, 1, -v * x, -v * y]);
    b.push(v);
  }

  const n = 8;
  for (let col = 0; col < n; col++) {
    let pivotRow = col;
    let maxVal = Math.abs(A[col][col]);
    for (let row = col + 1; row < n; row++) {
      const val = Math.abs(A[row][col]);
      if (val > maxVal) {
        maxVal = val;
        pivotRow = row;
      }
    }
    if (maxVal < 1e-10) return null;
    if (pivotRow !== col) {
      [A[col], A[pivotRow]] = [A[pivotRow], A[col]];
      [b[col], b[pivotRow]] = [b[pivotRow], b[col]];
    }

    const pivot = A[col][col];
    for (let j = col; j < n; j++) A[col][j] /= pivot;
    b[col] /= pivot;

    for (let row = 0; row < n; row++) {
      if (row === col) continue;
      const factor = A[row][col];
      for (let j = col; j < n; j++) A[row][j] -= factor * A[col][j];
      b[row] -= factor * b[col];
    }
  }

  return [b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7], 1];
}

/**
 * Performs exact projective perspective warp (Homography) with bilinear interpolation.
 * - `matchRatio1to1 = true`: preserves the captured paper's natural aspect ratio 1:1.
 * - `matchRatio1to1 = false`: normalizes directly to true A4 (210mm x 297mm) proportions.
 */
export function warpDocumentPerspective(
  source: HTMLCanvasElement,
  corners: [NormalizedPoint, NormalizedPoint, NormalizedPoint, NormalizedPoint],
  options: {
    matchRatio1to1?: boolean;
    maxLongEdge?: number;
  } = {}
): HTMLCanvasElement {
  const sw = source.width;
  const sh = source.height;
  const maxLongEdge = options.maxLongEdge ?? 1654;

  const srcPts: [number, number][] = corners.map((pt) => [
    clamp01(pt.x) * (sw - 1),
    clamp01(pt.y) * (sh - 1),
  ]);

  const topW = Math.hypot(srcPts[1][0] - srcPts[0][0], srcPts[1][1] - srcPts[0][1]);
  const bottomW = Math.hypot(srcPts[2][0] - srcPts[3][0], srcPts[2][1] - srcPts[3][1]);
  const leftH = Math.hypot(srcPts[3][0] - srcPts[0][0], srcPts[3][1] - srcPts[0][1]);
  const rightH = Math.hypot(srcPts[2][0] - srcPts[1][0], srcPts[2][1] - srcPts[1][1]);

  let outW: number;
  let outH: number;
  if (options.matchRatio1to1) {
    const estW = Math.max(120, Math.round(Math.max(topW, bottomW)));
    const estH = Math.max(120, Math.round(Math.max(leftH, rightH)));
    const scale = Math.min(1, maxLongEdge / Math.max(estW, estH));
    outW = Math.max(120, Math.round(estW * scale));
    outH = Math.max(120, Math.round(estH * scale));
  } else {
    // True A4 210mm x 297mm aspect ratio (landscape if wider than tall)
    const isLandscape = Math.max(topW, bottomW) > Math.max(leftH, rightH) * 1.08;
    const a4Ratio = 210 / 297;
    if (isLandscape) {
      outW = maxLongEdge;
      outH = Math.round(maxLongEdge * a4Ratio);
    } else {
      outH = maxLongEdge;
      outW = Math.round(maxLongEdge * a4Ratio);
    }
  }

  const dstPts: [number, number][] = [
    [0, 0],
    [outW - 1, 0],
    [outW - 1, outH - 1],
    [0, outH - 1],
  ];

  const H = solveHomography(dstPts, srcPts);
  const out = document.createElement('canvas');
  out.width = outW;
  out.height = outH;
  const outCtx = out.getContext('2d', { willReadFrequently: true });
  const srcCtx = source.getContext('2d', { willReadFrequently: true });
  if (!outCtx || !srcCtx) return source;

  if (!H) {
    outCtx.drawImage(source, 0, 0, outW, outH);
    return out;
  }

  const srcData = srcCtx.getImageData(0, 0, sw, sh).data;
  const outImg = outCtx.createImageData(outW, outH);
  const dstData = outImg.data;
  const [h0, h1, h2, h3, h4, h5, h6, h7, h8] = H;

  const maxSX = sw - 1;
  const maxSY = sh - 1;

  for (let y = 0; y < outH; y++) {
    const h1y = h1 * y + h2;
    const h4y = h4 * y + h5;
    const h7y = h7 * y + h8;
    let dstOff = y * outW * 4;

    for (let x = 0; x < outW; x++) {
      const denom = h6 * x + h7y;
      const sx = (h0 * x + h1y) / denom;
      const sy = (h3 * x + h4y) / denom;

      const cx = sx < 0 ? 0 : sx > maxSX ? maxSX : sx;
      const cy = sy < 0 ? 0 : sy > maxSY ? maxSY : sy;
      const x0 = cx | 0;
      const y0 = cy | 0;
      const x1 = x0 < maxSX ? x0 + 1 : x0;
      const y1 = y0 < maxSY ? y0 + 1 : y0;
      const fx = cx - x0;
      const fy = cy - y0;
      const ifx = 1 - fx;
      const ify = 1 - fy;

      const w00 = ifx * ify;
      const w10 = fx * ify;
      const w01 = ifx * fy;
      const w11 = fx * fy;

      const i00 = (y0 * sw + x0) * 4;
      const i10 = (y0 * sw + x1) * 4;
      const i01 = (y1 * sw + x0) * 4;
      const i11 = (y1 * sw + x1) * 4;

      dstData[dstOff] = clampByte(
        srcData[i00] * w00 + srcData[i10] * w10 + srcData[i01] * w01 + srcData[i11] * w11
      );
      dstData[dstOff + 1] = clampByte(
        srcData[i00 + 1] * w00 + srcData[i10 + 1] * w10 + srcData[i01 + 1] * w01 + srcData[i11 + 1] * w11
      );
      dstData[dstOff + 2] = clampByte(
        srcData[i00 + 2] * w00 + srcData[i10 + 2] * w10 + srcData[i01 + 2] * w01 + srcData[i11 + 2] * w11
      );
      dstData[dstOff + 3] = 255;
      dstOff += 4;
    }
  }

  outCtx.putImageData(outImg, 0, 0);
  return out;
}

/**
 * Estimates smooth low-frequency paper background illumination (separable box filter)
 * so uneven shadows and phone-lamp gradients can be normalized while keeping red stamps,
 * blue signatures, and crisp black Arabic ink intact.
 */
function estimateBackgroundIllumination(
  data: Uint8ClampedArray,
  width: number,
  height: number
): { bgW: number; bgH: number; bgR: Float32Array; bgG: Float32Array; bgB: Float32Array } {
  const step = Math.max(4, Math.round(Math.max(width, height) / 96));
  const bgW = Math.max(8, Math.ceil(width / step));
  const bgH = Math.max(8, Math.ceil(height / step));
  const bgR = new Float32Array(bgW * bgH);
  const bgG = new Float32Array(bgW * bgH);
  const bgB = new Float32Array(bgW * bgH);

  // Sample upper-percentile (bright paper) pixels in each cell to ignore dark ink/tables
  for (let by = 0; by < bgH; by++) {
    const yStart = Math.min(height - 1, by * step);
    const yEnd = Math.min(height, yStart + step);
    for (let bx = 0; bx < bgW; bx++) {
      const xStart = Math.min(width - 1, bx * step);
      const xEnd = Math.min(width, xStart + step);

      let maxL = -1;
      let rBest = 220;
      let gBest = 220;
      let bBest = 220;
      // Use top-3 bright average to resist single-pixel specular glare
      const top: Array<{ l: number; r: number; g: number; b: number }> = [];
      for (let y = yStart; y < yEnd; y += 2) {
        const row = y * width;
        for (let x = xStart; x < xEnd; x += 2) {
          const p = (row + x) * 4;
          const r = data[p];
          const g = data[p + 1];
          const b = data[p + 2];
          const l = 0.299 * r + 0.587 * g + 0.114 * b;
          if (top.length < 4) {
            top.push({ l, r, g, b });
          } else {
            let minIdx = 0;
            for (let k = 1; k < top.length; k++) {
              if (top[k].l < top[minIdx].l) minIdx = k;
            }
            if (l > top[minIdx].l) {
              top[minIdx] = { l, r, g, b };
            }
          }
          if (l > maxL) {
            maxL = l;
            rBest = r;
            gBest = g;
            bBest = b;
          }
        }
      }

      const idx = by * bgW + bx;
      if (top.length > 0) {
        let sr = 0;
        let sg = 0;
        let sb = 0;
        for (const t of top) {
          sr += t.r;
          sg += t.g;
          sb += t.b;
        }
        bgR[idx] = sr / top.length;
        bgG[idx] = sg / top.length;
        bgB[idx] = sb / top.length;
      } else {
        bgR[idx] = rBest;
        bgG[idx] = gBest;
        bgB[idx] = bBest;
      }
    }
  }

  // Two passes of 3x3 box blur for smooth shadow envelope
  const smoothChannel = (ch: Float32Array) => {
    const tmp = new Float32Array(ch.length);
    for (let pass = 0; pass < 2; pass++) {
      const src = pass === 0 ? ch : tmp;
      const dst = pass === 0 ? tmp : ch;
      for (let y = 0; y < bgH; y++) {
        for (let x = 0; x < bgW; x++) {
          let sum = 0;
          let count = 0;
          for (let dy = -1; dy <= 1; dy++) {
            const ny = y + dy;
            if (ny < 0 || ny >= bgH) continue;
            for (let dx = -1; dx <= 1; dx++) {
              const nx = x + dx;
              if (nx < 0 || nx >= bgW) continue;
              sum += src[ny * bgW + nx];
              count++;
            }
          }
          dst[y * bgW + x] = sum / count;
        }
      }
    }
  };

  smoothChannel(bgR);
  smoothChannel(bgG);
  smoothChannel(bgB);

  return { bgW, bgH, bgR, bgG, bgB };
}

/**
 * Applies multi-stage flatbed document enhancement:
 * 1) Background shading normalization (preserves red stamps & blue signatures)
 * 2) Brightness/Contrast tone curve
 * 3) Output mode transform (true_color | crisp_bw | archival_gray)
 * 4) Edge-aware unsharp mask to sharpen Arabic letters without white halos
 */
export function enhanceScannedDocument(
  warpedCanvas: HTMLCanvasElement,
  options: ScannerEnhanceOptions = DEFAULT_ENHANCE_OPTIONS
): HTMLCanvasElement {
  const width = warpedCanvas.width;
  const height = warpedCanvas.height;
  const out = document.createElement('canvas');
  out.width = width;
  out.height = height;

  const srcCtx = warpedCanvas.getContext('2d', { willReadFrequently: true });
  const outCtx = out.getContext('2d', { willReadFrequently: true });
  if (!srcCtx || !outCtx) return warpedCanvas;

  const srcImg = srcCtx.getImageData(0, 0, width, height);
  const src = srcImg.data;
  const working = new Uint8ClampedArray(src.length);

  const shadowStrength = clamp01(options.shadowRemoval / 100);
  const sharpAmount = clamp01(options.sharpness / 100) * 1.15;
  const brightOffset = (options.brightness / 50) * 42;
  const contrastFactor = Math.pow(1 + options.contrast / 100, 1.35);

  const bg = shadowStrength > 0.01 ? estimateBackgroundIllumination(src, width, height) : null;

  // Stage 1: Shadow normalization + color-preserving tone curve
  for (let y = 0; y < height; y++) {
    const gy = bg ? (y / Math.max(1, height - 1)) * (bg.bgH - 1) : 0;
    const by0 = bg ? gy | 0 : 0;
    const by1 = bg ? Math.min(bg.bgH - 1, by0 + 1) : 0;
    const fy = gy - by0;

    for (let x = 0; x < width; x++) {
      const p = (y * width + x) * 4;
      let r = src[p];
      let g = src[p + 1];
      let b = src[p + 2];

      if (bg) {
        const gx = (x / Math.max(1, width - 1)) * (bg.bgW - 1);
        const bx0 = gx | 0;
        const bx1 = Math.min(bg.bgW - 1, bx0 + 1);
        const fx = gx - bx0;
        const w00 = (1 - fx) * (1 - fy);
        const w10 = fx * (1 - fy);
        const w01 = (1 - fx) * fy;
        const w11 = fx * fy;

        const i00 = by0 * bg.bgW + bx0;
        const i10 = by0 * bg.bgW + bx1;
        const i01 = by1 * bg.bgW + bx0;
        const i11 = by1 * bg.bgW + bx1;

        const lr = Math.max(48, bg.bgR[i00] * w00 + bg.bgR[i10] * w10 + bg.bgR[i01] * w01 + bg.bgR[i11] * w11);
        const lg = Math.max(48, bg.bgG[i00] * w00 + bg.bgG[i10] * w10 + bg.bgG[i01] * w01 + bg.bgG[i11] * w11);
        const lb = Math.max(48, bg.bgB[i00] * w00 + bg.bgB[i10] * w10 + bg.bgB[i01] * w01 + bg.bgB[i11] * w11);

        // Preserve chromaticity of red stamps and blue signatures while lifting paper to clean white
        const nr = Math.min(255, (r * 250) / lr);
        const ng = Math.min(255, (g * 250) / lg);
        const nb = Math.min(255, (b * 250) / lb);

        r = r * (1 - shadowStrength) + nr * shadowStrength;
        g = g * (1 - shadowStrength) + ng * shadowStrength;
        b = b * (1 - shadowStrength) + nb * shadowStrength;
      }

      // Brightness & Contrast
      r = (r - 128) * contrastFactor + 128 + brightOffset;
      g = (g - 128) * contrastFactor + 128 + brightOffset;
      b = (b - 128) * contrastFactor + 128 + brightOffset;

      // Soft paper-white clip so faint yellow grain becomes crisp white without harming colored inks
      const maxC = Math.max(r, g, b);
      const minC = Math.min(r, g, b);
      const sat = maxC > 1 ? (maxC - minC) / maxC : 0;
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;

      if (options.mode === 'true_color') {
        if (sat < 0.12 && lum > 224) {
          r = 255;
          g = 255;
          b = 255;
        }
        // Subtle saturation boost only for clearly colored ink (red stamps, blue signatures)
        if (sat > 0.18 && lum < 210) {
          const avg = (r + g + b) / 3;
          r = avg + (r - avg) * 1.18;
          g = avg + (g - avg) * 1.18;
          b = avg + (b - avg) * 1.18;
        }
      } else if (options.mode === 'archival_gray') {
        let gray = lum;
        if (gray > 228) gray = 255;
        else if (gray < 38) gray = Math.max(12, gray * 0.85);
        r = gray;
        g = gray;
        b = gray;
      }

      working[p] = clampByte(r);
      working[p + 1] = clampByte(g);
      working[p + 2] = clampByte(b);
      working[p + 3] = 255;
    }
  }

  // Stage 2: Crisp Document B&W via adaptive local-mean threshold (preserves thin Arabic diacritics)
  if (options.mode === 'crisp_bw') {
    const lumMap = new Float32Array(width * height);
    for (let i = 0; i < width * height; i++) {
      const p = i * 4;
      lumMap[i] = 0.299 * working[p] + 0.587 * working[p + 1] + 0.114 * working[p + 2];
    }

    // Integral image for O(1) adaptive window mean
    const iw = width + 1;
    const integral = new Float64Array(iw * (height + 1));
    for (let y = 1; y <= height; y++) {
      let rowSum = 0;
      const srcRow = (y - 1) * width;
      const dstRow = y * iw;
      const prevRow = (y - 1) * iw;
      for (let x = 1; x <= width; x++) {
        rowSum += lumMap[srcRow + x - 1];
        integral[dstRow + x] = integral[prevRow + x] + rowSum;
      }
    }

    const halfWin = Math.max(9, Math.round(Math.min(width, height) / 48));
    const outImg = outCtx.createImageData(width, height);
    const dst = outImg.data;
    const kOffset = 14 - Math.round((options.contrast / 50) * 6);

    for (let y = 0; y < height; y++) {
      const y0 = Math.max(0, y - halfWin);
      const y1 = Math.min(height, y + halfWin + 1);
      for (let x = 0; x < width; x++) {
        const x0 = Math.max(0, x - halfWin);
        const x1 = Math.min(width, x + halfWin + 1);
        const area = (x1 - x0) * (y1 - y0);
        const sum =
          integral[y1 * iw + x1] -
          integral[y0 * iw + x1] -
          integral[y1 * iw + x0] +
          integral[y0 * iw + x0];
        const localMean = sum / area;
        const val = lumMap[y * width + x];
        // Soft anti-aliased edge ramp prevents jagged Arabic curves
        const diff = val - (localMean - kOffset);
        let bw: number;
        if (diff > 10) bw = 255;
        else if (diff < -10) bw = 14;
        else bw = clampByte(((diff + 10) / 20) * 241 + 14);
        const p = (y * width + x) * 4;
        dst[p] = bw;
        dst[p + 1] = bw;
        dst[p + 2] = bw;
        dst[p + 3] = 255;
      }
    }
    outCtx.putImageData(outImg, 0, 0);
    return out;
  }

  // Stage 3: Edge-Aware Unsharp Mask (no white halos around connected Arabic script)
  if (sharpAmount > 0.04) {
    const outImg = outCtx.createImageData(width, height);
    const dst = outImg.data;
    const threshold = 9;
    const maxDelta = 34;

    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        const p = (y * width + x) * 4;
        if (x === 0 || y === 0 || x === width - 1 || y === height - 1) {
          dst[p] = working[p];
          dst[p + 1] = working[p + 1];
          dst[p + 2] = working[p + 2];
          dst[p + 3] = 255;
          continue;
        }
        const lUp = working[p - width * 4];
        const lDn = working[p + width * 4];
        const lLt = working[p - 4];
        const lRt = working[p + 4];
        for (let c = 0; c < 3; c++) {
          const center = working[p + c];
          const avg =
            (working[p + c - width * 4] +
              working[p + c + width * 4] +
              working[p + c - 4] +
              working[p + c + 4]) /
            4;
          const diff = center - avg;
          if (Math.abs(diff) > threshold) {
            // Suppress bright overshoot halos on white backgrounds
            const boost = diff > 0 ? Math.min(diff * sharpAmount * 0.45, maxDelta * 0.5) : Math.max(diff * sharpAmount, -maxDelta);
            dst[p + c] = clampByte(center + boost);
          } else {
            dst[p + c] = center;
          }
        }
        // Keep alpha opaque
        void lUp;
        void lDn;
        void lLt;
        void lRt;
        dst[p + 3] = 255;
      }
    }
    outCtx.putImageData(outImg, 0, 0);
    return out;
  }

  const finalImg = outCtx.createImageData(width, height);
  finalImg.data.set(working);
  outCtx.putImageData(finalImg, 0, 0);
  return out;
}

export interface NormalizedRect {
  x: number; // 0..1
  y: number; // 0..1
  width: number; // 0..1
  height: number; // 0..1
}

/**
 * Crops a canvas strictly by a normalized rectangle (0..1) without mutating the source canvas.
 */
export function cropCanvasByNormalizedRect(
  source: HTMLCanvasElement,
  rect: NormalizedRect
): HTMLCanvasElement {
  const sw = source.width;
  const sh = source.height;
  const x = clamp01(rect.x);
  const y = clamp01(rect.y);
  const w = Math.max(0.02, Math.min(1 - x, rect.width));
  const h = Math.max(0.02, Math.min(1 - y, rect.height));

  const sx = Math.round(x * sw);
  const sy = Math.round(y * sh);
  const cw = Math.max(12, Math.round(w * sw));
  const ch = Math.max(12, Math.round(h * sh));

  const out = document.createElement('canvas');
  out.width = cw;
  out.height = ch;
  const ctx = out.getContext('2d', { willReadFrequently: true });
  if (ctx) {
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(source, sx, sy, cw, ch, 0, 0, cw, ch);
  }
  return out;
}

/**
 * Builds a dedicated, non-destructive OCR-ready canvas copy (optional ROI crop + gentle grayscale
 * illumination normalization + crisp anti-aliased Arabic glyph contrast) while keeping the user's
 * True Color / reference canvas completely untouched (red stamps and blue signatures stay intact).
 */
export function prepareCanvasForOcr(
  source: HTMLCanvasElement,
  roi?: NormalizedRect | null
): HTMLCanvasElement {
  const cropped =
    roi && roi.width > 0.03 && roi.height > 0.03
      ? cropCanvasByNormalizedRect(source, roi)
      : (() => {
          const copy = document.createElement('canvas');
          copy.width = source.width;
          copy.height = source.height;
          const ctx = copy.getContext('2d', { willReadFrequently: true });
          if (ctx) ctx.drawImage(source, 0, 0);
          return copy;
        })();

  // Upscale very small ROIs (e.g. serial numbers, stamps, short headers) for higher Tesseract accuracy
  let prepared = cropped;
  const minEdge = Math.min(cropped.width, cropped.height);
  const maxEdge = Math.max(cropped.width, cropped.height);
  if (minEdge < 180 && maxEdge < 1400) {
    const scale = Math.min(2.5, 220 / Math.max(1, minEdge));
    const up = document.createElement('canvas');
    up.width = Math.round(cropped.width * scale);
    up.height = Math.round(cropped.height * scale);
    const uctx = up.getContext('2d', { willReadFrequently: true });
    if (uctx) {
      uctx.imageSmoothingEnabled = true;
      uctx.imageSmoothingQuality = 'high';
      uctx.drawImage(cropped, 0, 0, up.width, up.height);
      prepared = up;
    }
  }

  return enhanceScannedDocument(prepared, {
    mode: 'archival_gray',
    shadowRemoval: 88,
    sharpness: 52,
    brightness: 6,
    contrast: 22,
  });
}

/**
 * Loads a PDF file using the local offline-first pdfjs-dist worker (/pdf.worker.min.mjs).
 */
export async function loadPdfDocumentForScanner(
  file: File
): Promise<{ pdf: any; numPages: number }> {
  const pdfjsLib = await import('pdfjs-dist');
  if (typeof window !== 'undefined' && pdfjsLib.GlobalWorkerOptions) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';
  }
  const buffer = await file.arrayBuffer();
  const loadingTask = pdfjsLib.getDocument({ data: new Uint8Array(buffer) });
  const pdf = await loadingTask.promise;
  return {
    pdf,
    numPages: Math.max(1, Number(pdf?.numPages || 1)),
  };
}

/**
 * Renders a specific page of an opened PDF document into a high-fidelity HTMLCanvasElement.
 */
export async function renderPdfPageToCanvasForScanner(
  pdf: any,
  pageNumber: number,
  maxLongEdge = 1800
): Promise<HTMLCanvasElement> {
  const safePage = Math.max(1, Math.min(Number(pdf?.numPages || 1), Math.floor(pageNumber)));
  const page = await pdf.getPage(safePage);
  const baseViewport = page.getViewport({ scale: 1 });
  const targetScale = Math.max(
    1,
    Math.min(3, maxLongEdge / Math.max(baseViewport.width, baseViewport.height, 1))
  );
  const viewport = page.getViewport({ scale: targetScale });

  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(viewport.width));
  canvas.height = Math.max(1, Math.round(viewport.height));
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) return canvas;

  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  await page.render({
    canvasContext: ctx,
    viewport,
  }).promise;

  return canvas;
}

/* =========================================================================
 * 8-Point Smart Magnetic Boundary & Coons Patch Curved-Mesh Rectification
 * ========================================================================= */

export type ScannerQuadCorners = [
  NormalizedPoint,
  NormalizedPoint,
  NormalizedPoint,
  NormalizedPoint
]; // TL, TR, BR, BL

export type ScannerEdgeMidpoints = [
  NormalizedPoint,
  NormalizedPoint,
  NormalizedPoint,
  NormalizedPoint
]; // TopMid, RightMid, BottomMid, LeftMid

export interface ScannerBoundary8 {
  corners: ScannerQuadCorners;
  midpoints: ScannerEdgeMidpoints;
}

export interface SnapGuideLine {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  kind: 'angle90' | 'alignH' | 'alignV';
}

export type SnapKind = 'edge' | 'angle90' | 'alignH' | 'alignV';

export interface MagneticSnapResult {
  point: NormalizedPoint;
  locked: boolean;
  snapKinds: SnapKind[];
  guideLines: SnapGuideLine[];
}

export interface DimensionCalibrationMeta {
  aspectRatio: number;
  estimatedWidthMm: number;
  estimatedHeightMm: number;
  outputWidthPx: number;
  outputHeightPx: number;
  isLandscape: boolean;
  hasCurvedEdges: boolean;
  maxCurveOffsetPct: number;
  scaleMode: 'a4_fit_1to1' | 'paper_1to1';
  safetyMarginApplied: boolean;
}

export interface CoonsWarpResult {
  canvas: HTMLCanvasElement;
  calibration: DimensionCalibrationMeta;
}

const EDGE_CORNER_PAIRS: [number, number][] = [
  [0, 1], // Top: TL -> TR
  [1, 2], // Right: TR -> BR
  [2, 3], // Bottom: BR -> BL
  [3, 0], // Left: BL -> TL
];

export function computeDefaultMidpoints(corners: ScannerQuadCorners): ScannerEdgeMidpoints {
  return EDGE_CORNER_PAIRS.map(([a, b]) => ({
    x: (corners[a].x + corners[b].x) * 0.5,
    y: (corners[a].y + corners[b].y) * 0.5,
  })) as ScannerEdgeMidpoints;
}

export function createBoundary8FromCorners(corners: ScannerQuadCorners): ScannerBoundary8 {
  return {
    corners,
    midpoints: computeDefaultMidpoints(corners),
  };
}

/**
 * Computes the quadratic Bézier control point such that B(0.5) equals `midpoint` exactly.
 */
export function computeQuadBezierControlPoint(
  p0: NormalizedPoint,
  midpoint: NormalizedPoint,
  p1: NormalizedPoint
): NormalizedPoint {
  return {
    x: 2 * midpoint.x - 0.5 * (p0.x + p1.x),
    y: 2 * midpoint.y - 0.5 * (p0.y + p1.y),
  };
}

export function computeAllEdgeControlPoints(
  boundary: ScannerBoundary8
): [NormalizedPoint, NormalizedPoint, NormalizedPoint, NormalizedPoint] {
  return EDGE_CORNER_PAIRS.map(([a, b], idx) =>
    computeQuadBezierControlPoint(
      boundary.corners[a],
      boundary.midpoints[idx],
      boundary.corners[b]
    )
  ) as [NormalizedPoint, NormalizedPoint, NormalizedPoint, NormalizedPoint];
}

/**
 * Updates edge midpoints when a corner moves, keeping each midpoint centered at t=0.5 along its
 * new edge while preserving any intentional perpendicular page-curve offset.
 */
export function recomputeMidpointsOnCornerMove(
  prevCorners: ScannerQuadCorners,
  nextCorners: ScannerQuadCorners,
  prevMidpoints: ScannerEdgeMidpoints
): ScannerEdgeMidpoints {
  return EDGE_CORNER_PAIRS.map(([a, b], idx) => {
    const oldP0 = prevCorners[a];
    const oldP1 = prevCorners[b];
    const oldMid = prevMidpoints[idx];
    const oldChordX = oldP1.x - oldP0.x;
    const oldChordY = oldP1.y - oldP0.y;
    const oldLen = Math.hypot(oldChordX, oldChordY);
    const oldLinearMidX = (oldP0.x + oldP1.x) * 0.5;
    const oldLinearMidY = (oldP0.y + oldP1.y) * 0.5;

    const newP0 = nextCorners[a];
    const newP1 = nextCorners[b];
    const newLinearMidX = (newP0.x + newP1.x) * 0.5;
    const newLinearMidY = (newP0.y + newP1.y) * 0.5;

    if (oldLen < 1e-4) {
      return { x: clamp01(newLinearMidX), y: clamp01(newLinearMidY) };
    }

    // Signed perpendicular offset ratio relative to old edge length
    const nx = -oldChordY / oldLen;
    const ny = oldChordX / oldLen;
    const signedOffset = (oldMid.x - oldLinearMidX) * nx + (oldMid.y - oldLinearMidY) * ny;
    const bendRatio = signedOffset / oldLen;

    if (Math.abs(bendRatio) < 0.004) {
      return { x: clamp01(newLinearMidX), y: clamp01(newLinearMidY) };
    }

    const newChordX = newP1.x - newP0.x;
    const newChordY = newP1.y - newP0.y;
    const newLen = Math.hypot(newChordX, newChordY);
    if (newLen < 1e-4) {
      return { x: clamp01(newLinearMidX), y: clamp01(newLinearMidY) };
    }
    const nnx = -newChordY / newLen;
    const nny = newChordX / newLen;
    return {
      x: clamp01(newLinearMidX + nnx * bendRatio * newLen),
      y: clamp01(newLinearMidY + nny * bendRatio * newLen),
    };
  }) as ScannerEdgeMidpoints;
}

export function edgeBendDistance(
  p0: NormalizedPoint,
  mid: NormalizedPoint,
  p1: NormalizedPoint
): number {
  const lx = (p0.x + p1.x) * 0.5;
  const ly = (p0.y + p1.y) * 0.5;
  return Math.hypot(mid.x - lx, mid.y - ly);
}

function evalQuadBezier(
  p0: NormalizedPoint,
  ctrl: NormalizedPoint,
  p1: NormalizedPoint,
  t: number
): NormalizedPoint {
  const mt = 1 - t;
  return {
    x: mt * mt * p0.x + 2 * mt * t * ctrl.x + t * t * p1.x,
    y: mt * mt * p0.y + 2 * mt * t * ctrl.y + t * t * p1.y,
  };
}

function estimateCurveArcLengthPx(
  p0: NormalizedPoint,
  ctrl: NormalizedPoint,
  p1: NormalizedPoint,
  sw: number,
  sh: number,
  samples = 24
): number {
  let len = 0;
  let prev = p0;
  for (let i = 1; i <= samples; i++) {
    const cur = evalQuadBezier(p0, ctrl, p1, i / samples);
    len += Math.hypot((cur.x - prev.x) * sw, (cur.y - prev.y) * sh);
    prev = cur;
  }
  return len;
}

/**
 * Smart magnetic snap for all 8 boundary handles:
 * - Sobel edge lock on the captured image
 * - Horizontal / vertical alignment with opposite/adjacent points
 * - Near-90° right-angle assist for corners
 */
export function smartSnapBoundaryPoint(
  source: HTMLCanvasElement | null,
  boundary: ScannerBoundary8,
  handleType: 'corner' | 'midpoint',
  handleIdx: number,
  rawPoint: NormalizedPoint,
  options: {
    edgeSnap?: boolean;
    alignTolerance?: number;
    edgeSearchRadius?: number;
  } = {}
): MagneticSnapResult {
  const alignTol = options.alignTolerance ?? 0.014;
  const edgeRadius = options.edgeSearchRadius ?? 0.024;
  let px = clamp01(rawPoint.x);
  let py = clamp01(rawPoint.y);
  const snapKinds: SnapKind[] = [];
  const guideLines: SnapGuideLine[] = [];

  // 1) Sobel edge lock (subtle local search so handle feels magnetically anchored to paper border)
  if (options.edgeSnap !== false && source) {
    const snapped = snapCornerToNearestEdge(source, { x: px, y: py }, edgeRadius);
    const moveDist = Math.hypot(snapped.x - px, snapped.y - py);
    if (moveDist > 0.0015 && moveDist <= edgeRadius * 1.45) {
      px = snapped.x;
      py = snapped.y;
      snapKinds.push('edge');
    }
  }

  // 2) Horizontal / Vertical alignment against neighboring corners or midpoints
  if (handleType === 'corner') {
    const hNeighbor = handleIdx === 0 ? 1 : handleIdx === 1 ? 0 : handleIdx === 2 ? 3 : 2;
    const vNeighbor = handleIdx === 0 ? 3 : handleIdx === 3 ? 0 : handleIdx === 1 ? 2 : 1;
    const hn = boundary.corners[hNeighbor];
    const vn = boundary.corners[vNeighbor];

    if (Math.abs(py - hn.y) <= alignTol) {
      py = hn.y;
      snapKinds.push('alignH');
      guideLines.push({ x1: px, y1: py, x2: hn.x, y2: hn.y, kind: 'alignH' });
    }
    if (Math.abs(px - vn.x) <= alignTol) {
      px = vn.x;
      snapKinds.push('alignV');
      guideLines.push({ x1: px, y1: py, x2: vn.x, y2: vn.y, kind: 'alignV' });
    }

    // 3) Near-90° orthogonal corner lock using the two adjacent corners
    const oppIdx = (handleIdx + 2) % 4;
    const a = boundary.corners[hNeighbor];
    const b = boundary.corners[vNeighbor];
    const opp = boundary.corners[oppIdx];
    // For a parallelogram / right-angle rectangle, ideal 4th corner = a + b - opp
    const idealX = a.x + b.x - opp.x;
    const idealY = a.y + b.y - opp.y;
    const distIdeal = Math.hypot(px - idealX, py - idealY);
    if (distIdeal <= 0.022 && idealX >= 0 && idealX <= 1 && idealY >= 0 && idealY <= 1) {
      px = idealX;
      py = idealY;
      snapKinds.push('angle90');
      guideLines.push(
        { x1: px, y1: py, x2: a.x, y2: a.y, kind: 'angle90' },
        { x1: px, y1: py, x2: b.x, y2: b.y, kind: 'angle90' }
      );
    }
  } else {
    // Midpoint snaps smoothly to the straight-line edge center when brought close
    const [ci0, ci1] = EDGE_CORNER_PAIRS[handleIdx];
    const p0 = boundary.corners[ci0];
    const p1 = boundary.corners[ci1];
    const lx = (p0.x + p1.x) * 0.5;
    const ly = (p0.y + p1.y) * 0.5;
    if (Math.hypot(px - lx, py - ly) <= alignTol) {
      px = lx;
      py = ly;
      snapKinds.push(handleIdx === 0 || handleIdx === 2 ? 'alignH' : 'alignV');
      guideLines.push({
        x1: p0.x,
        y1: p0.y,
        x2: p1.x,
        y2: p1.y,
        kind: handleIdx === 0 || handleIdx === 2 ? 'alignH' : 'alignV',
      });
    }
  }

  return {
    point: { x: clamp01(px), y: clamp01(py) },
    locked: snapKinds.length > 0,
    snapKinds,
    guideLines,
  };
}

/**
 * Expands boundary corners and midpoints slightly outward to guarantee a protective safety margin
 * so outer Arabic glyphs, diacritics, stamps, and table borders are never clipped.
 */
function expandBoundaryWithSafetyMargin(
  boundary: ScannerBoundary8,
  marginRatio = 0.006
): ScannerBoundary8 {
  if (marginRatio <= 0) return boundary;
  const cx =
    (boundary.corners[0].x +
      boundary.corners[1].x +
      boundary.corners[2].x +
      boundary.corners[3].x) *
    0.25;
  const cy =
    (boundary.corners[0].y +
      boundary.corners[1].y +
      boundary.corners[2].y +
      boundary.corners[3].y) *
    0.25;

  const pushOut = (pt: NormalizedPoint): NormalizedPoint => {
    const dx = pt.x - cx;
    const dy = pt.y - cy;
    const len = Math.hypot(dx, dy);
    if (len < 1e-4) return pt;
    const factor = 1 + marginRatio * 2;
    return {
      x: clamp01(cx + dx * factor),
      y: clamp01(cy + dy * factor),
    };
  };

  return {
    corners: boundary.corners.map(pushOut) as ScannerQuadCorners,
    midpoints: boundary.midpoints.map(pushOut) as ScannerEdgeMidpoints,
  };
}

/**
 * Measures real arc-length dimensions and detects page curvature across all 4 edges.
 */
export function computeDimensionCalibration(
  boundary: ScannerBoundary8,
  sourceWidth: number,
  sourceHeight: number,
  matchRatio1to1: boolean,
  maxLongEdge = 1654,
  safetyMarginApplied = true
): DimensionCalibrationMeta {
  const ctrls = computeAllEdgeControlPoints(boundary);
  const topLen = estimateCurveArcLengthPx(boundary.corners[0], ctrls[0], boundary.corners[1], sourceWidth, sourceHeight);
  const rightLen = estimateCurveArcLengthPx(boundary.corners[1], ctrls[1], boundary.corners[2], sourceWidth, sourceHeight);
  const bottomLen = estimateCurveArcLengthPx(boundary.corners[2], ctrls[2], boundary.corners[3], sourceWidth, sourceHeight);
  const leftLen = estimateCurveArcLengthPx(boundary.corners[3], ctrls[3], boundary.corners[0], sourceWidth, sourceHeight);

  const avgW = Math.max(80, (topLen + bottomLen) * 0.5);
  const avgH = Math.max(80, (leftLen + rightLen) * 0.5);
  const aspectRatio = avgW / avgH;
  const isLandscape = aspectRatio > 1.08;

  const maxBend = Math.max(
    ...EDGE_CORNER_PAIRS.map(([a, b], idx) =>
      edgeBendDistance(boundary.corners[a], boundary.midpoints[idx], boundary.corners[b])
    )
  );
  const hasCurvedEdges = maxBend > 0.0045;

  // Estimate physical mm relative to standard A4 long edge (297mm)
  const longMm = 297;
  const estimatedWidthMm = isLandscape
    ? longMm
    : Math.max(40, Math.round(longMm * aspectRatio));
  const estimatedHeightMm = isLandscape
    ? Math.max(40, Math.round(longMm / aspectRatio))
    : longMm;

  let outputWidthPx: number;
  let outputHeightPx: number;
  if (matchRatio1to1) {
    const scale = Math.min(1.5, maxLongEdge / Math.max(avgW, avgH));
    outputWidthPx = Math.max(120, Math.round(avgW * scale));
    outputHeightPx = Math.max(120, Math.round(avgH * scale));
  } else {
    const a4Ratio = 210 / 297;
    if (isLandscape) {
      outputWidthPx = maxLongEdge;
      outputHeightPx = Math.round(maxLongEdge * a4Ratio);
    } else {
      outputHeightPx = maxLongEdge;
      outputWidthPx = Math.round(maxLongEdge * a4Ratio);
    }
  }

  return {
    aspectRatio,
    estimatedWidthMm,
    estimatedHeightMm,
    outputWidthPx,
    outputHeightPx,
    isLandscape,
    hasCurvedEdges,
    maxCurveOffsetPct: Math.round(maxBend * 1000) / 10,
    scaleMode: matchRatio1to1 ? 'paper_1to1' : 'a4_fit_1to1',
    safetyMarginApplied,
  };
}

/**
 * Performs high-fidelity rectification using:
 * 1) Exact Quadratic Bézier Coons Patch warping when any of the 4 edges is curved/bent.
 * 2) Exact 3x3 projective Homography when all 4 edges are flat.
 * 3) Non-distorted 1:1 aspect-ratio placement onto A4 (210mm x 297mm) so red stamps, blue
 *    signatures, photos, symbols, shapes, tables, and borders NEVER stretch or distort!
 */
export function warpDocumentCoonsPatch(
  source: HTMLCanvasElement,
  boundaryInput: ScannerBoundary8,
  options: {
    matchRatio1to1?: boolean;
    maxLongEdge?: number;
    safetyMargin?: number;
  } = {}
): CoonsWarpResult {
  const sw = source.width;
  const sh = source.height;
  const maxLongEdge = options.maxLongEdge ?? 1654;
  const safetyMargin = options.safetyMargin ?? 0.006;
  const matchRatio1to1 = Boolean(options.matchRatio1to1);

  const boundary = expandBoundaryWithSafetyMargin(boundaryInput, safetyMargin);
  const calibration = computeDimensionCalibration(
    boundary,
    sw,
    sh,
    matchRatio1to1,
    maxLongEdge,
    safetyMargin > 0
  );

  // First rectify at the sheet's TRUE physical arc-length aspect ratio (zero stretching!)
  const naturalScale = Math.min(1.5, maxLongEdge / Math.max(calibration.isLandscape ? calibration.aspectRatio : 1, 1));
  let rectW: number;
  let rectH: number;
  if (calibration.aspectRatio >= 1) {
    rectW = maxLongEdge;
    rectH = Math.max(120, Math.round(maxLongEdge / calibration.aspectRatio));
  } else {
    rectH = maxLongEdge;
    rectW = Math.max(120, Math.round(maxLongEdge * calibration.aspectRatio));
  }
  void naturalScale;

  let rectifiedCanvas: HTMLCanvasElement;

  if (!calibration.hasCurvedEdges) {
    // Exact flat projective homography preserves vanishing points & straight borders
    rectifiedCanvas = warpDocumentPerspective(source, boundary.corners, {
      matchRatio1to1: true,
      maxLongEdge,
    });
  } else {
    // Quadratic Bézier Coons Patch surface warp flattens curved/folded book pages accurately
    const ctrls = computeAllEdgeControlPoints(boundary);
    const [pTL, pTR, pBR, pBL] = boundary.corners;
    const [cTop, cRight, cBottom, cLeft] = ctrls;

    rectifiedCanvas = document.createElement('canvas');
    rectifiedCanvas.width = rectW;
    rectifiedCanvas.height = rectH;
    const srcCtx = source.getContext('2d', { willReadFrequently: true });
    const outCtx = rectifiedCanvas.getContext('2d', { willReadFrequently: true });
    if (!srcCtx || !outCtx) {
      return { canvas: source, calibration };
    }

    const srcData = srcCtx.getImageData(0, 0, sw, sh).data;
    const outImg = outCtx.createImageData(rectW, rectH);
    const dstData = outImg.data;
    const maxSX = sw - 1;
    const maxSY = sh - 1;

    // Precompute top/bottom curve arrays for fast inner loop
    const topX = new Float32Array(rectW);
    const topY = new Float32Array(rectW);
    const botX = new Float32Array(rectW);
    const botY = new Float32Array(rectW);
    const uArr = new Float32Array(rectW);

    for (let x = 0; x < rectW; x++) {
      const u = rectW > 1 ? x / (rectW - 1) : 0;
      uArr[x] = u;
      const topPt = evalQuadBezier(pTL, cTop, pTR, u);
      const botPt = evalQuadBezier(pBL, cBottom, pBR, u); // Notice reversed BL->BR for consistent u
      topX[x] = topPt.x * maxSX;
      topY[x] = topPt.y * maxSY;
      botX[x] = botPt.x * maxSX;
      botY[x] = botPt.y * maxSY;
    }

    const tlX = pTL.x * maxSX;
    const tlY = pTL.y * maxSY;
    const trX = pTR.x * maxSX;
    const trY = pTR.y * maxSY;
    const brX = pBR.x * maxSX;
    const brY = pBR.y * maxSY;
    const blX = pBL.x * maxSX;
    const blY = pBL.y * maxSY;

    for (let y = 0; y < rectH; y++) {
      const v = rectH > 1 ? y / (rectH - 1) : 0;
      const mv = 1 - v;
      const leftPt = evalQuadBezier(pTL, cLeft, pBL, v); // TL -> BL
      const rightPt = evalQuadBezier(pTR, cRight, pBR, v); // TR -> BR
      const lX = leftPt.x * maxSX;
      const lY = leftPt.y * maxSY;
      const rX = rightPt.x * maxSX;
      const rY = rightPt.y * maxSY;

      const cLeftX = mv * tlX + v * blX;
      const cLeftY = mv * tlY + v * blY;
      const cRightX = mv * trX + v * brX;
      const cRightY = mv * trY + v * brY;

      let dstOff = y * rectW * 4;
      for (let x = 0; x < rectW; x++) {
        const u = uArr[x];
        const mu = 1 - u;

        // Coons patch: Lc(u,v) + Lr(u,v) - B(u,v)
        const sx =
          mv * topX[x] +
          v * botX[x] +
          mu * lX +
          u * rX -
          (mu * cLeftX + u * cRightX);
        const sy =
          mv * topY[x] +
          v * botY[x] +
          mu * lY +
          u * rY -
          (mu * cLeftY + u * cRightY);

        if (sx < 0 || sy < 0 || sx >= maxSX || sy >= maxSY) {
          dstData[dstOff] = 255;
          dstData[dstOff + 1] = 255;
          dstData[dstOff + 2] = 255;
          dstData[dstOff + 3] = 255;
          dstOff += 4;
          continue;
        }

        const x0 = Math.floor(sx);
        const y0 = Math.floor(sy);
        const fx = sx - x0;
        const fy = sy - y0;
        const w00 = (1 - fx) * (1 - fy);
        const w10 = fx * (1 - fy);
        const w01 = (1 - fx) * fy;
        const w11 = fx * fy;

        const i00 = (y0 * sw + x0) * 4;
        const i10 = i00 + 4;
        const i01 = i00 + sw * 4;
        const i11 = i01 + 4;

        dstData[dstOff] = clampByte(
          srcData[i00] * w00 + srcData[i10] * w10 + srcData[i01] * w01 + srcData[i11] * w11
        );
        dstData[dstOff + 1] = clampByte(
          srcData[i00 + 1] * w00 + srcData[i10 + 1] * w10 + srcData[i01 + 1] * w01 + srcData[i11 + 1] * w11
        );
        dstData[dstOff + 2] = clampByte(
          srcData[i00 + 2] * w00 + srcData[i10 + 2] * w10 + srcData[i01 + 2] * w01 + srcData[i11 + 2] * w11
        );
        dstData[dstOff + 3] = 255;
        dstOff += 4;
      }
    }
    outCtx.putImageData(outImg, 0, 0);
  }

  // If Paper 1:1 mode, return the rectified canvas directly at exact natural dimensions
  if (matchRatio1to1) {
    return {
      canvas: rectifiedCanvas,
      calibration: {
        ...calibration,
        outputWidthPx: rectifiedCanvas.width,
        outputHeightPx: rectifiedCanvas.height,
      },
    };
  }

  // If A4 Standard (210x297mm): place rectified sheet CENTERED inside true A4 frame
  // WITHOUT stretching (aspect-ratio 1:1 preserved for stamps, signatures, tables, symbols!)
  const a4Canvas = document.createElement('canvas');
  a4Canvas.width = calibration.outputWidthPx;
  a4Canvas.height = calibration.outputHeightPx;
  const a4Ctx = a4Canvas.getContext('2d', { willReadFrequently: true });
  if (!a4Ctx) {
    return { canvas: rectifiedCanvas, calibration };
  }

  a4Ctx.fillStyle = '#ffffff';
  a4Ctx.fillRect(0, 0, a4Canvas.width, a4Canvas.height);

  // Use crisp proportional contain fit so circular stamps stay 100% circular
  const fitScale = Math.min(
    a4Canvas.width / Math.max(1, rectifiedCanvas.width),
    a4Canvas.height / Math.max(1, rectifiedCanvas.height)
  );
  const drawW = Math.round(rectifiedCanvas.width * fitScale);
  const drawH = Math.round(rectifiedCanvas.height * fitScale);
  const offsetX = Math.round((a4Canvas.width - drawW) * 0.5);
  const offsetY = Math.round((a4Canvas.height - drawH) * 0.5);

  a4Ctx.imageSmoothingEnabled = true;
  a4Ctx.imageSmoothingQuality = 'high';
  a4Ctx.drawImage(rectifiedCanvas, 0, 0, rectifiedCanvas.width, rectifiedCanvas.height, offsetX, offsetY, drawW, drawH);

  return {
    canvas: a4Canvas,
    calibration: {
      ...calibration,
      outputWidthPx: a4Canvas.width,
      outputHeightPx: a4Canvas.height,
    },
  };
}



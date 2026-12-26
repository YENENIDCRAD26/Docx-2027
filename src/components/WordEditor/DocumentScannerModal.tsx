import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  Camera,
  Check,
  ChevronLeft,
  ChevronRight,
  Copy,
  Crop,
  FilePlus2,
  FileUp,
  FlipHorizontal,
  Image as ImageIcon,
  Layers,
  Loader2,
  Magnet,
  Maximize2,
  RefreshCw,
  RotateCw,
  ScanLine,
  Search,
  Sparkles,
  Trash2,
  Type,
  Upload,
  Wand2,
  Wifi,
  WifiOff,
  X,
  ArrowRight,
  AlignJustify,
  Code2,
  Eye,
  FileText,
  Eraser,
  Replace,
  BoxSelect,
} from 'lucide-react';
import {
  DEFAULT_ENHANCE_OPTIONS,
  DEFAULT_SCANNER_CORNERS,
  DimensionCalibrationMeta,
  NormalizedPoint,
  NormalizedRect,
  ScannerEdgeMidpoints,
  ScannerEnhanceOptions,
  ScannerOutputMode,
  ScannerQuadCorners,
  SnapGuideLine,
  SnapKind,
  computeAllEdgeControlPoints,
  computeDefaultMidpoints,
  computeDimensionCalibration,
  detectDocumentCorners,
  enhanceScannedDocument,
  imageToWorkingCanvas,
  loadImageElement,
  loadPdfDocumentForScanner,
  prepareCanvasForOcr,
  recomputeMidpointsOnCornerMove,
  renderPdfPageToCanvasForScanner,
  rotateCanvas90,
  smartSnapBoundaryPoint,
  warpDocumentCoonsPatch,
} from '../../utils/documentScannerEngine';
import {
  ScannerOcrEngineMode,
  ScannerOcrProgress,
  extractPlainTextFromScanHtml,
  quickProofreadArabicScan,
  runSmartScannerOcr,
  unifyScannedFormattingHtml,
  wrapScanResultWithOptionalReferenceImage,
} from '../../utils/scannerOcrEngine';

export interface ScannerCaretAnchorInfo {
  pageIndex: number;
  pageId: string;
  paragraphId?: string | null;
  selectedText?: string;
  isCollapsed: boolean;
}

export type ScannerInsertMode = 'merge' | 'newPage' | 'replace';

export interface DocumentScannerModalProps {
  isOpen: boolean;
  onClose: () => void;
  isDarkMode?: boolean;
  caretAnchor?: ScannerCaretAnchorInfo | null;
  onCaptureAnchor?: () => void;
  onInsertScan: (html: string, mode: ScannerInsertMode) => void;
}

type ScannerStep = 'capture' | 'crop' | 'enhance';
type OcrScopeMode = 'full' | 'roi';

const CORNER_LABELS = ['أعلى يسار', 'أعلى يمين', 'أسفل يمين', 'أسفل يسار'];
const MIDPOINT_LABELS = ['أعلى الوسط', 'يمين الوسط', 'أسفل الوسط', 'يسار الوسط'];

type ActiveHandleRef = { type: 'corner' | 'midpoint'; idx: number } | null;

function sanitizeHtmlForClipboard(html: string): string {
  return html.replace(/<script[\s\S]*?<\/script>/gi, '');
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function replaceTextInHtml(
  html: string,
  findText: string,
  replaceWith: string
): { nextHtml: string; count: number } {
  if (!findText) return { nextHtml: html, count: 0 };
  const wrapper = document.createElement('div');
  wrapper.innerHTML = html;
  const rx = new RegExp(escapeRegExp(findText), 'g');
  let count = 0;

  const walk = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const value = node.nodeValue || '';
      if (!value) return;
      const matches = value.match(rx);
      if (matches && matches.length > 0) {
        count += matches.length;
        node.nodeValue = value.replace(rx, replaceWith);
      }
      return;
    }
    node.childNodes.forEach(walk);
  };

  walk(wrapper);
  return { nextHtml: wrapper.innerHTML, count };
}

function htmlHasVisibleText(html: string): boolean {
  if (!html) return false;
  return (
    html
      .replace(/<[^>]+>/g, ' ')
      .replace(/&nbsp;/gi, ' ')
      .trim().length > 0
  );
}

export const DocumentScannerModal: React.FC<DocumentScannerModalProps> = ({
  isOpen,
  onClose,
  isDarkMode = false,
  caretAnchor = null,
  onCaptureAnchor,
  onInsertScan,
}) => {
  const [step, setStep] = useState<ScannerStep>('capture');
  const [isOnline, setIsOnline] = useState<boolean>(
    typeof navigator !== 'undefined' ? navigator.onLine : true
  );

  // Camera & File Inputs
  const videoRef = useRef<HTMLVideoElement | null>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const [cameraActive, setCameraActive] = useState(false);
  const [cameraFacing, setCameraFacing] = useState<'environment' | 'user'>('environment');
  const [cameraError, setCameraError] = useState<string | null>(null);
  const galleryInputRef = useRef<HTMLInputElement | null>(null);
  const docPdfInputRef = useRef<HTMLInputElement | null>(null);
  const mobileCameraInputRef = useRef<HTMLInputElement | null>(null);

  // Multi-page PDF Source state
  const [pdfDoc, setPdfDoc] = useState<any | null>(null);
  const [pdfFileName, setPdfFileName] = useState<string>('');
  const [pdfPageCount, setPdfPageCount] = useState<number>(0);
  const [pdfCurrentPage, setPdfCurrentPage] = useState<number>(1);
  const [isLoadingSource, setIsLoadingSource] = useState<boolean>(false);

  // Source / 8-Point Smart Magnetic Boundary state
  const [sourceCanvas, setSourceCanvas] = useState<HTMLCanvasElement | null>(null);
  const [sourcePreviewUrl, setSourcePreviewUrl] = useState<string>('');
  const [corners, setCorners] = useState<ScannerQuadCorners>(DEFAULT_SCANNER_CORNERS);
  const [midpoints, setMidpoints] = useState<ScannerEdgeMidpoints>(() =>
    computeDefaultMidpoints(DEFAULT_SCANNER_CORNERS)
  );
  const [quadConfidence, setQuadConfidence] = useState<number>(0);
  const [magnetSnap, setMagnetSnap] = useState<boolean>(true);
  const [matchRatio1to1, setMatchRatio1to1] = useState<boolean>(false);
  const [activeHandle, setActiveHandle] = useState<ActiveHandleRef>(null);
  const [activeSnapKinds, setActiveSnapKinds] = useState<SnapKind[]>([]);
  const [snapGuides, setSnapGuides] = useState<SnapGuideLine[]>([]);
  const [lastCalibration, setLastCalibration] = useState<DimensionCalibrationMeta | null>(null);
  const [loupePos, setLoupePos] = useState<{ x: number; y: number } | null>(null);
  const cropStageRef = useRef<HTMLDivElement | null>(null);
  const loupeCanvasRef = useRef<HTMLCanvasElement | null>(null);
  const [isWarping, setIsWarping] = useState(false);

  // Enhanced output state (True Color reference stays separate from OCR preprocessing)
  const [warpedCanvas, setWarpedCanvas] = useState<HTMLCanvasElement | null>(null);
  const [enhancedCanvas, setEnhancedCanvas] = useState<HTMLCanvasElement | null>(null);
  const [enhancedDataUrl, setEnhancedDataUrl] = useState<string>('');
  const [trueColorReferenceUrl, setTrueColorReferenceUrl] = useState<string>('');
  const [enhanceOptions, setEnhanceOptions] = useState<ScannerEnhanceOptions>(DEFAULT_ENHANCE_OPTIONS);
  const [isEnhancing, setIsEnhancing] = useState(false);

  const [attachReferenceImage, setAttachReferenceImage] = useState(false);
  const [hideReferenceOnPrint, setHideReferenceOnPrint] = useState(true);

  // OCR ROI & Engine state
  const [ocrScope, setOcrScope] = useState<OcrScopeMode>('full');
  const [roiRect, setRoiRect] = useState<NormalizedRect | null>(null);
  const roiDragStartRef = useRef<NormalizedPoint | null>(null);
  const [isDrawingRoi, setIsDrawingRoi] = useState(false);
  const enhanceStageRef = useRef<HTMLDivElement | null>(null);

  const [ocrEngineMode, setOcrEngineMode] = useState<ScannerOcrEngineMode>('auto');
  const [ocrLang, setOcrLang] = useState<'ara' | 'ara+eng'>('ara');
  const [ocrProgress, setOcrProgress] = useState<ScannerOcrProgress>({
    phase: 'idle',
    progress: 0,
    message: '',
  });
  const [isRunningOcr, setIsRunningOcr] = useState(false);
  const [ocrEngineUsed, setOcrEngineUsed] = useState<'local' | 'cloud' | null>(null);
  const [ocrFallbackNote, setOcrFallbackNote] = useState<string | null>(null);

  // Editable result state
  const [scannedHtml, setScannedHtml] = useState<string>('');
  const [editorViewMode, setEditorViewMode] = useState<'rich' | 'raw'>('rich');
  const richEditableRef = useRef<HTMLDivElement | null>(null);
  const [showFindReplace, setShowFindReplace] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [statusNotice, setStatusNotice] = useState<string | null>(null);
  const [copiedState, setCopiedState] = useState<'none' | 'raw' | 'rich'>('none');

  const hasExtractedText = htmlHasVisibleText(scannedHtml);
  const canInsertDocContent = hasExtractedText || (attachReferenceImage && Boolean(enhancedDataUrl));
  const hasSelectedTargetText = Boolean(caretAnchor?.selectedText && caretAnchor.selectedText.trim().length > 0);

  // Keep online/offline status accurate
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

  const showNotice = useCallback((msg: string) => {
    setStatusNotice(msg);
    window.setTimeout(() => {
      setStatusNotice((prev) => (prev === msg ? null : prev));
    }, 2800);
  }, []);

  const stopCamera = useCallback(() => {
    if (streamRef.current) {
      streamRef.current.getTracks().forEach((track) => {
        try {
          track.stop();
        } catch {
          // ignore
        }
      });
      streamRef.current = null;
    }
    if (videoRef.current) {
      videoRef.current.srcObject = null;
    }
    setCameraActive(false);
  }, []);

  const startCamera = useCallback(
    async (facing: 'environment' | 'user' = cameraFacing) => {
      onCaptureAnchor?.();
      stopCamera();
      setStep('capture');
      setCameraError(null);
      if (typeof navigator === 'undefined' || !navigator.mediaDevices?.getUserMedia) {
        setCameraError(
          'الكاميرا المباشرة غير مدعومة هنا. جارٍ استخدام التبديل البديل للتصوير أو اختر صورة من المعرض.'
        );
        mobileCameraInputRef.current?.click();
        return;
      }
      try {
        const stream = await navigator.mediaDevices.getUserMedia({
          video: {
            facingMode: { ideal: facing },
            width: { ideal: 1920 },
            height: { ideal: 1080 },
          },
          audio: false,
        });
        streamRef.current = stream;
        if (videoRef.current) {
          videoRef.current.srcObject = stream;
          await videoRef.current.play().catch(() => {});
        }
        setCameraActive(true);
      } catch {
        setCameraError('تعذر الوصول إلى الكاميرا. تأكد من منح الإذن أو استخدم المعرض / تحميل PDF.');
        setCameraActive(false);
      }
    },
    [cameraFacing, onCaptureAnchor, stopCamera]
  );

  useEffect(() => {
    if (!isOpen) {
      stopCamera();
      return;
    }
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        stopCamera();
        onClose();
      }
    };
    window.addEventListener('keydown', handleEsc);
    return () => {
      window.removeEventListener('keydown', handleEsc);
      stopCamera();
    };
  }, [isOpen, onClose, stopCamera]);

  useEffect(() => {
    if (step !== 'capture') {
      stopCamera();
    }
  }, [step, stopCamera]);

  // Sync rich editor HTML when updated programmatically
  useEffect(() => {
    if (editorViewMode === 'rich' && richEditableRef.current) {
      if (richEditableRef.current.innerHTML !== scannedHtml) {
        richEditableRef.current.innerHTML = scannedHtml;
      }
    }
  }, [scannedHtml, editorViewMode, step]);

  // Generate a protected True Color reference copy whenever warpedCanvas changes
  useEffect(() => {
    if (!warpedCanvas) {
      setTrueColorReferenceUrl('');
      return;
    }
    try {
      const refCanvas = enhanceScannedDocument(warpedCanvas, {
        mode: 'true_color',
        shadowRemoval: 65,
        sharpness: 38,
        brightness: 2,
        contrast: 10,
      });
      setTrueColorReferenceUrl(refCanvas.toDataURL('image/jpeg', 0.92));
    } catch {
      setTrueColorReferenceUrl(warpedCanvas.toDataURL('image/jpeg', 0.92));
    }
  }, [warpedCanvas]);

  // Re-run user preview enhancement whenever warpedCanvas or enhanceOptions change
  useEffect(() => {
    if (!warpedCanvas || step !== 'enhance') return;
    let cancelled = false;
    setIsEnhancing(true);
    const timer = window.setTimeout(() => {
      try {
        const enhanced = enhanceScannedDocument(warpedCanvas, enhanceOptions);
        if (cancelled) return;
        setEnhancedCanvas(enhanced);
        setEnhancedDataUrl(enhanced.toDataURL('image/jpeg', 0.92));
      } finally {
        if (!cancelled) setIsEnhancing(false);
      }
    }, 35);
    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [warpedCanvas, enhanceOptions, step]);

  // Draw 3x magnifier loupe during dragging any of the 8 boundary handles
  useEffect(() => {
    if (!activeHandle || !sourceCanvas || !loupeCanvasRef.current) return;
    const loupe = loupeCanvasRef.current;
    const ctx = loupe.getContext('2d');
    if (!ctx) return;
    const pt =
      activeHandle.type === 'corner'
        ? corners[activeHandle.idx]
        : midpoints[activeHandle.idx];
    const size = 112;
    const zoom = 3;
    loupe.width = size;
    loupe.height = size;
    const sampleW = size / zoom;
    const sampleH = size / zoom;
    const sx = pt.x * sourceCanvas.width - sampleW / 2;
    const sy = pt.y * sourceCanvas.height - sampleH / 2;

    ctx.fillStyle = '#0f172a';
    ctx.fillRect(0, 0, size, size);
    ctx.imageSmoothingEnabled = false;
    ctx.drawImage(sourceCanvas, sx, sy, sampleW, sampleH, 0, 0, size, size);

    const lockedColor = activeSnapKinds.length > 0 ? '#10b981' : '#0ea5e9';
    ctx.strokeStyle = lockedColor;
    ctx.lineWidth = 1.6;
    ctx.beginPath();
    ctx.moveTo(size / 2 - 15, size / 2);
    ctx.lineTo(size / 2 + 15, size / 2);
    ctx.moveTo(size / 2, size / 2 - 15);
    ctx.lineTo(size / 2, size / 2 + 15);
    ctx.stroke();

    ctx.fillStyle = activeSnapKinds.length > 0 ? '#34d399' : '#38bdf8';
    ctx.beginPath();
    ctx.arc(size / 2, size / 2, 2.8, 0, Math.PI * 2);
    ctx.fill();
  }, [activeHandle, activeSnapKinds.length, corners, midpoints, sourceCanvas]);

  const loadSourceCanvasIntoCropper = useCallback(
    (canvas: HTMLCanvasElement, keepPdfMeta = false) => {
      if (!keepPdfMeta) {
        setPdfDoc(null);
        setPdfFileName('');
        setPdfPageCount(0);
        setPdfCurrentPage(1);
      }
      setSourceCanvas(canvas);
      setSourcePreviewUrl(canvas.toDataURL('image/jpeg', 0.92));
      const detected = detectDocumentCorners(canvas);
      setCorners(detected.corners);
      setMidpoints(computeDefaultMidpoints(detected.corners));
      setQuadConfidence(detected.confidence);
      setSnapGuides([]);
      setActiveSnapKinds([]);
      setLastCalibration(null);
      setWarpedCanvas(null);
      setEnhancedCanvas(null);
      setEnhancedDataUrl('');
      setTrueColorReferenceUrl('');
      setRoiRect(null);
      setOcrScope('full');
      setScannedHtml('');
      setOcrEngineUsed(null);
      setOcrFallbackNote(null);
      setOcrProgress({ phase: 'idle', progress: 0, message: '' });
      setStep('crop');
    },
    []
  );

  const handleLoadImageOrPdfFile = useCallback(
    async (file: File | null | undefined) => {
      if (!file) return;
      const isPdf =
        file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf');
      setIsLoadingSource(true);
      try {
        if (isPdf) {
          const { pdf, numPages } = await loadPdfDocumentForScanner(file);
          const firstPageCanvas = await renderPdfPageToCanvasForScanner(pdf, 1, 1800);
          setPdfDoc(pdf);
          setPdfFileName(file.name);
          setPdfPageCount(numPages);
          setPdfCurrentPage(1);
          loadSourceCanvasIntoCropper(firstPageCanvas, true);
          showNotice(
            numPages > 1
              ? `تم تحميل PDF (${numPages} صفحات) — يمكنك التنقل بين الصفحات من الأعلى.`
              : 'تم تحميل صفحة PDF بنجاح.'
          );
        } else {
          const img = await loadImageElement(file);
          const working = imageToWorkingCanvas(img, 1800);
          loadSourceCanvasIntoCropper(working, false);
          showNotice('تم تحميل الصورة وتحديد الحواف تلقائياً.');
        }
      } catch (err: any) {
        showNotice(err?.message || 'تعذر فتح الملف المحدد.');
      } finally {
        setIsLoadingSource(false);
      }
    },
    [loadSourceCanvasIntoCropper, showNotice]
  );

  const handleSwitchPdfPage = useCallback(
    async (targetPage: number) => {
      if (!pdfDoc || pdfPageCount <= 0) return;
      const clamped = Math.max(1, Math.min(pdfPageCount, Math.floor(targetPage)));
      if (clamped === pdfCurrentPage) return;
      setIsLoadingSource(true);
      try {
        const rendered = await renderPdfPageToCanvasForScanner(pdfDoc, clamped, 1800);
        setPdfCurrentPage(clamped);
        loadSourceCanvasIntoCropper(rendered, true);
        showNotice(`تم الانتقال إلى الصفحة ${clamped} من ${pdfPageCount} وتحديث الحواف.`);
      } catch (err: any) {
        showNotice(err?.message || 'تعذر عرض الصفحة المحددة.');
      } finally {
        setIsLoadingSource(false);
      }
    },
    [loadSourceCanvasIntoCropper, pdfCurrentPage, pdfDoc, pdfPageCount, showNotice]
  );

  const handleCaptureFromVideo = useCallback(() => {
    const video = videoRef.current;
    if (!video || video.videoWidth === 0 || video.videoHeight === 0) return;
    const raw = document.createElement('canvas');
    raw.width = video.videoWidth;
    raw.height = video.videoHeight;
    const ctx = raw.getContext('2d');
    if (!ctx) return;
    ctx.drawImage(video, 0, 0, raw.width, raw.height);
    const working = imageToWorkingCanvas(raw, 1800);
    stopCamera();
    loadSourceCanvasIntoCropper(working, false);
  }, [loadSourceCanvasIntoCropper, stopCamera]);

  const handleFlipCamera = useCallback(() => {
    const next = cameraFacing === 'environment' ? 'user' : 'environment';
    setCameraFacing(next);
    if (cameraActive) {
      void startCamera(next);
    }
  }, [cameraActive, cameraFacing, startCamera]);

  const handleRotateSource90 = useCallback(() => {
    if (!sourceCanvas) return;
    const rotated = rotateCanvas90(sourceCanvas, true);
    loadSourceCanvasIntoCropper(rotated, Boolean(pdfDoc));
    showNotice('تم تدوير الصورة 90° وإعادة تحديد الحواف.');
  }, [loadSourceCanvasIntoCropper, pdfDoc, showNotice, sourceCanvas]);

  const handleAutoDetectAgain = useCallback(() => {
    if (!sourceCanvas) return;
    const detected = detectDocumentCorners(sourceCanvas);
    setCorners(detected.corners);
    setMidpoints(computeDefaultMidpoints(detected.corners));
    setQuadConfidence(detected.confidence);
    setSnapGuides([]);
    showNotice('تم إعادة اكتشاف الحواف الثمانية تلقائياً.');
  }, [showNotice, sourceCanvas]);

  const handleSelectFullImage = useCallback(() => {
    const fullCorners: ScannerQuadCorners = [
      { x: 0.01, y: 0.01 },
      { x: 0.99, y: 0.01 },
      { x: 0.99, y: 0.99 },
      { x: 0.01, y: 0.99 },
    ];
    setCorners(fullCorners);
    setMidpoints(computeDefaultMidpoints(fullCorners));
    setQuadConfidence(1);
    setSnapGuides([]);
  }, []);

  const updateHandleFromPointer = useCallback(
    (
      clientX: number,
      clientY: number,
      handleType: 'corner' | 'midpoint',
      handleIdx: number,
      useMagnet: boolean
    ) => {
      const stage = cropStageRef.current;
      if (!stage) return;
      const rect = stage.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return;
      const rawX = Math.max(0, Math.min(1, (clientX - rect.left) / rect.width));
      const rawY = Math.max(0, Math.min(1, (clientY - rect.top) / rect.height));

      let nextPt: NormalizedPoint = { x: rawX, y: rawY };
      if (useMagnet) {
        const snap = smartSnapBoundaryPoint(
          sourceCanvas,
          { corners, midpoints },
          handleType,
          handleIdx,
          nextPt,
          { edgeSnap: true, alignTolerance: 0.014, edgeSearchRadius: 0.024 }
        );
        nextPt = snap.point;
        setActiveSnapKinds(snap.snapKinds);
        setSnapGuides(snap.guideLines);
      } else {
        setActiveSnapKinds([]);
        setSnapGuides([]);
      }

      if (handleType === 'corner') {
        setCorners((prevCorners) => {
          const nextCorners = [...prevCorners] as ScannerQuadCorners;
          nextCorners[handleIdx] = nextPt;
          // Automatically keep adjacent midpoints centered while preserving any intentional curve offset
          setMidpoints((prevMids) =>
            recomputeMidpointsOnCornerMove(prevCorners, nextCorners, prevMids)
          );
          return nextCorners;
        });
      } else {
        setMidpoints((prevMids) => {
          const nextMids = [...prevMids] as ScannerEdgeMidpoints;
          nextMids[handleIdx] = nextPt;
          return nextMids;
        });
      }
      setLoupePos(nextPt);
    },
    [corners, midpoints, sourceCanvas]
  );

  const handleBoundaryPointerDown = useCallback(
    (e: React.PointerEvent, handleType: 'corner' | 'midpoint', idx: number) => {
      e.preventDefault();
      e.stopPropagation();
      (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
      setActiveHandle({ type: handleType, idx });
      updateHandleFromPointer(e.clientX, e.clientY, handleType, idx, magnetSnap);
    },
    [magnetSnap, updateHandleFromPointer]
  );

  const handleBoundaryPointerMove = useCallback(
    (e: React.PointerEvent, handleType: 'corner' | 'midpoint', idx: number) => {
      if (!activeHandle || activeHandle.type !== handleType || activeHandle.idx !== idx) return;
      e.preventDefault();
      updateHandleFromPointer(e.clientX, e.clientY, handleType, idx, magnetSnap);
    },
    [activeHandle, magnetSnap, updateHandleFromPointer]
  );

  const handleBoundaryPointerUp = useCallback(
    (e: React.PointerEvent, handleType: 'corner' | 'midpoint', idx: number) => {
      if (!activeHandle || activeHandle.type !== handleType || activeHandle.idx !== idx) return;
      e.preventDefault();
      updateHandleFromPointer(e.clientX, e.clientY, handleType, idx, magnetSnap);
      setActiveHandle(null);
      setLoupePos(null);
      setActiveSnapKinds([]);
      setSnapGuides([]);
    },
    [activeHandle, magnetSnap, updateHandleFromPointer]
  );

  const handleApplyWarp = useCallback(() => {
    if (!sourceCanvas) return;
    setIsWarping(true);
    window.setTimeout(() => {
      try {
        const result = warpDocumentCoonsPatch(
          sourceCanvas,
          { corners, midpoints },
          {
            matchRatio1to1,
            maxLongEdge: 1654,
            safetyMargin: 0.006,
          }
        );
        setWarpedCanvas(result.canvas);
        setLastCalibration(result.calibration);
        setRoiRect(null);
        setOcrScope('full');
        setStep('enhance');
        if (result.calibration.hasCurvedEdges) {
          showNotice(
            `تمت تسوية انحناء الورقة بنجاح (${result.calibration.estimatedWidthMm}×${result.calibration.estimatedHeightMm}mm • نسبة 1:1).`
          );
        }
      } catch (err: any) {
        showNotice(err?.message || 'تعذر تسوية منظور الورقة.');
      } finally {
        setIsWarping(false);
      }
    }, 20);
  }, [corners, matchRatio1to1, midpoints, showNotice, sourceCanvas]);

  // Interactive ROI rectangle drawing over the preview canvas
  const handleRoiPointerDown = useCallback(
    (e: React.PointerEvent) => {
      if (ocrScope !== 'roi') return;
      const stage = enhanceStageRef.current;
      if (!stage) return;
      e.preventDefault();
      e.stopPropagation();
      const rect = stage.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return;
      const sx = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
      const sy = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
      roiDragStartRef.current = { x: sx, y: sy };
      setRoiRect({ x: sx, y: sy, width: 0.01, height: 0.01 });
      setIsDrawingRoi(true);
      (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    },
    [ocrScope]
  );

  const handleRoiPointerMove = useCallback(
    (e: React.PointerEvent) => {
      if (!isDrawingRoi || !roiDragStartRef.current) return;
      const stage = enhanceStageRef.current;
      if (!stage) return;
      e.preventDefault();
      const rect = stage.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return;
      const cx = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
      const cy = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
      const start = roiDragStartRef.current;
      setRoiRect({
        x: Math.min(start.x, cx),
        y: Math.min(start.y, cy),
        width: Math.max(0.02, Math.abs(cx - start.x)),
        height: Math.max(0.02, Math.abs(cy - start.y)),
      });
    },
    [isDrawingRoi]
  );

  const handleRoiPointerUp = useCallback(() => {
    if (!isDrawingRoi) return;
    setIsDrawingRoi(false);
    roiDragStartRef.current = null;
    setRoiRect((prev) => {
      if (!prev || prev.width < 0.04 || prev.height < 0.03) return null;
      return prev;
    });
  }, [isDrawingRoi]);

  // Separate OCR pipeline: sends ONLY a dedicated OCR-optimized copy (or ROI crop) to OCR
  const handleRunOcr = useCallback(async () => {
    const baseForOcr = warpedCanvas || enhancedCanvas;
    if (!baseForOcr) return;
    const activeRoi = ocrScope === 'roi' ? roiRect : null;
    if (ocrScope === 'roi' && !activeRoi) {
      showNotice('ارسم مربعاً على المنطقة المطلوبة في الصورة أو اختر «الصفحة كاملة».');
      return;
    }

    setIsRunningOcr(true);
    setOcrFallbackNote(null);
    setOcrProgress({
      phase: 'loading',
      progress: 4,
      message: activeRoi
        ? 'جاري تجهيز المنطقة المحددة (ROI) لمحرك القراءة مع إبقاء الألوان الحقيقية محفوظة...'
        : 'جاري تجهيز نسخة قراءة مستقلة مع حماية الأختام والتوقيعات الأصلية...',
    });

    try {
      // Dedicated non-destructive OCR canvas (never mutates True Color reference copy)
      const ocrCanvas = prepareCanvasForOcr(baseForOcr, activeRoi);
      const ocrDataUrl = ocrCanvas.toDataURL('image/jpeg', 0.94);

      const res = await runSmartScannerOcr(ocrDataUrl, {
        engineMode: ocrEngineMode,
        lang: ocrLang,
        onProgress: (p) => setOcrProgress(p),
      });
      setScannedHtml(res.html);
      setOcrEngineUsed(res.engineUsed);
      setOcrFallbackNote(res.fallbackReason || null);
      setEditorViewMode('rich');
      showNotice(
        res.engineUsed === 'cloud'
          ? 'تم استخراج النص والجداول بدقة سحابية عالية.'
          : 'تم استخراج النص محلياً (ara.traineddata - بدون إنترنت).'
      );
    } catch (err: any) {
      setOcrProgress({
        phase: 'error',
        progress: 0,
        message: err?.message || 'حدث خطأ أثناء استخراج النص.',
      });
      showNotice(err?.message || 'تعذر استخراج النص.');
    } finally {
      setIsRunningOcr(false);
    }
  }, [enhancedCanvas, ocrEngineMode, ocrLang, ocrScope, roiRect, showNotice, warpedCanvas]);

  const getCurrentHtml = useCallback(() => {
    if (editorViewMode === 'rich' && richEditableRef.current) {
      return richEditableRef.current.innerHTML;
    }
    return scannedHtml;
  }, [editorViewMode, scannedHtml]);

  const handleClearText = useCallback(() => {
    setScannedHtml('');
    if (richEditableRef.current) {
      richEditableRef.current.innerHTML = '';
    }
    setOcrProgress({ phase: 'idle', progress: 0, message: '' });
    setOcrEngineUsed(null);
    setOcrFallbackNote(null);
    showNotice('تم مسح النص المستخرج.');
  }, [showNotice]);

  const handleProofread = useCallback(() => {
    const cur = getCurrentHtml();
    if (!cur.trim()) return;
    const fixed = quickProofreadArabicScan(cur);
    setScannedHtml(fixed);
    showNotice('تم التصحيح اللغوي السريع وتنظيف علامات الترقيم.');
  }, [getCurrentHtml, showNotice]);

  const handleUnifyFormatting = useCallback(() => {
    const cur = getCurrentHtml();
    if (!cur.trim()) return;
    const unified = unifyScannedFormattingHtml(cur, 14);
    setScannedHtml(unified);
    showNotice('تم توحيد التنسيق والاتجاه RTL وتباعد الأحرف 0px.');
  }, [getCurrentHtml, showNotice]);

  const handleApplyReplace = useCallback(
    (deleteOnly = false) => {
      if (!findText) return;
      const cur = getCurrentHtml();
      const { nextHtml, count } = replaceTextInHtml(cur, findText, deleteOnly ? '' : replaceText);
      if (count > 0) {
        setScannedHtml(nextHtml);
        showNotice(
          deleteOnly
            ? `تم حذف (${count}) موضع من «${findText}».`
            : `تم استبدال (${count}) موضع بنجاح.`
        );
      } else {
        showNotice('لم يتم العثور على النص المطلوب.');
      }
    },
    [findText, getCurrentHtml, replaceText, showNotice]
  );

  const handleCopyPlain = useCallback(async () => {
    const plain = extractPlainTextFromScanHtml(getCurrentHtml());
    if (!plain.trim()) return;
    try {
      await navigator.clipboard.writeText(plain);
      setCopiedState('raw');
      showNotice('تم نسخ النص الخام إلى الحافظة.');
      window.setTimeout(() => setCopiedState('none'), 1800);
    } catch {
      showNotice('تعذر النسخ التلقائي.');
    }
  }, [getCurrentHtml, showNotice]);

  const handleCopyFormatted = useCallback(async () => {
    const html = sanitizeHtmlForClipboard(getCurrentHtml());
    const plain = extractPlainTextFromScanHtml(html);
    if (!plain.trim() && !html.trim()) return;
    try {
      if (typeof ClipboardItem !== 'undefined' && navigator.clipboard?.write) {
        const item = new ClipboardItem({
          'text/html': new Blob([html], { type: 'text/html' }),
          'text/plain': new Blob([plain], { type: 'text/plain' }),
        });
        await navigator.clipboard.write([item]);
      } else {
        await navigator.clipboard.writeText(plain);
      }
      setCopiedState('rich');
      showNotice('تم نسخ النص المنسّق (RTL) إلى الحافظة.');
      window.setTimeout(() => setCopiedState('none'), 1800);
    } catch {
      showNotice('تعذر نسخ التنسيق.');
    }
  }, [getCurrentHtml, showNotice]);

  const handleResetScan = useCallback(() => {
    stopCamera();
    setPdfDoc(null);
    setPdfFileName('');
    setPdfPageCount(0);
    setPdfCurrentPage(1);
    setSourceCanvas(null);
    setSourcePreviewUrl('');
    setWarpedCanvas(null);
    setEnhancedCanvas(null);
    setEnhancedDataUrl('');
    setTrueColorReferenceUrl('');
    setRoiRect(null);
    setOcrScope('full');
    setScannedHtml('');
    setOcrEngineUsed(null);
    setOcrFallbackNote(null);
    setOcrProgress({ phase: 'idle', progress: 0, message: '' });
    setShowFindReplace(false);
    setStep('capture');
  }, [stopCamera]);

  const handleInsertAction = useCallback(
    (insertMode: ScannerInsertMode) => {
      const currentHtml = getCurrentHtml().trim();
      // Always preserve True Color reference layer when mode is true_color or fallback to enhancedDataUrl
      const refImage =
        attachReferenceImage
          ? enhanceOptions.mode === 'true_color' && trueColorReferenceUrl
            ? trueColorReferenceUrl
            : enhancedDataUrl
          : undefined;
      const finalHtml = wrapScanResultWithOptionalReferenceImage(currentHtml, refImage, {
        attachReferenceImage,
        hideReferenceOnPrint,
      });
      if (!finalHtml.trim()) {
        showNotice('استخرج النص أولاً أو فعّل «إرفاق الصورة المحسّنة كطبقة مرجعية».');
        return;
      }
      stopCamera();
      onInsertScan(finalHtml, insertMode);
      onClose();
    },
    [
      attachReferenceImage,
      enhanceOptions.mode,
      enhancedDataUrl,
      getCurrentHtml,
      hideReferenceOnPrint,
      onClose,
      onInsertScan,
      showNotice,
      stopCamera,
      trueColorReferenceUrl,
    ]
  );

  const handleInsertImageOnly = useCallback(() => {
    const imgToInsert =
      enhanceOptions.mode === 'true_color' && trueColorReferenceUrl
        ? trueColorReferenceUrl
        : enhancedDataUrl;
    if (!imgToInsert) return;
    const imgHtml = `<div data-scanner-image="true" style="margin:6pt auto; text-align:center; page-break-inside:avoid;"><img src="${imgToInsert}" alt="مستند ممسوح ضوئياً" style="display:block; max-width:100%; max-height:260mm; width:auto; height:auto; margin:0 auto;" /></div>`;
    stopCamera();
    onInsertScan(imgHtml, 'newPage');
    onClose();
  }, [enhanceOptions.mode, enhancedDataUrl, onClose, onInsertScan, stopCamera, trueColorReferenceUrl]);

  if (!isOpen) return null;

  const surfaceCls = isDarkMode
    ? 'bg-slate-900 text-slate-100 border-slate-700'
    : 'bg-white text-slate-900 border-slate-200';
  const subSurfaceCls = isDarkMode
    ? 'bg-slate-800/80 border-slate-700 text-slate-200'
    : 'bg-slate-50 border-slate-200 text-slate-700';
  const btnGhostCls = isDarkMode
    ? 'bg-slate-800 hover:bg-slate-700 text-slate-200 border-slate-600'
    : 'bg-white hover:bg-slate-100 text-slate-800 border-slate-300';

  const edgeCtrls = computeAllEdgeControlPoints({ corners, midpoints });
  const curvedBoundaryPath = [
    `M ${corners[0].x * 100} ${corners[0].y * 100}`,
    `Q ${edgeCtrls[0].x * 100} ${edgeCtrls[0].y * 100} ${corners[1].x * 100} ${corners[1].y * 100}`,
    `Q ${edgeCtrls[1].x * 100} ${edgeCtrls[1].y * 100} ${corners[2].x * 100} ${corners[2].y * 100}`,
    `Q ${edgeCtrls[2].x * 100} ${edgeCtrls[2].y * 100} ${corners[3].x * 100} ${corners[3].y * 100}`,
    `Q ${edgeCtrls[3].x * 100} ${edgeCtrls[3].y * 100} ${corners[0].x * 100} ${corners[0].y * 100}`,
    'Z',
  ].join(' ');
  const liveCalibration = sourceCanvas
    ? computeDimensionCalibration(
        { corners, midpoints },
        sourceCanvas.width,
        sourceCanvas.height,
        matchRatio1to1,
        1654,
        true
      )
    : null;
  const activeModeLabel = !isOnline
    ? 'محلي (ara.traineddata - بدون إنترنت)'
    : ocrEngineMode === 'local'
    ? 'محلي (ara.traineddata - بدون إنترنت)'
    : ocrEngineMode === 'cloud'
    ? 'سحابي عالي الدقة'
    : 'تلقائي (سحابي عند الاتصال + احتياطي محلي)';

  return (
    <div
      dir="rtl"
      className="no-print fixed inset-0 z-[1200] flex items-center justify-center bg-slate-950/75 backdrop-blur-xs p-1.5 sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-label="الماسح الضوئي الذكي واستخراج النص"
    >
      <div
        className={`flex flex-col w-full max-w-5xl max-h-[96vh] h-[96vh] sm:h-auto sm:min-h-[660px] rounded-2xl border shadow-2xl overflow-hidden ${surfaceCls}`}
      >
        {/* Header */}
        <div
          className={`flex items-center justify-between gap-2 px-3 sm:px-4 py-2 border-b shrink-0 ${
            isDarkMode ? 'bg-slate-900 border-slate-700' : 'bg-slate-50 border-slate-200'
          }`}
        >
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-8 h-8 rounded-xl bg-sky-600 text-white flex items-center justify-center shrink-0 shadow-xs">
              <ScanLine className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm sm:text-base font-bold leading-tight truncate">
                الماسح الضوئي الذكي واستخراج النص (A4)
              </h2>
              <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-[11px] opacity-85">
                <span className="inline-flex items-center gap-1">
                  {isOnline ? (
                    <>
                      <Wifi className="w-3 h-3 text-emerald-500" />
                      <span>متصل</span>
                    </>
                  ) : (
                    <>
                      <WifiOff className="w-3 h-3 text-amber-500" />
                      <span>بدون إنترنت</span>
                    </>
                  )}
                </span>
                {caretAnchor && (
                  <span className="text-sky-600 dark:text-sky-400 font-semibold truncate max-w-[220px]">
                    •{' '}
                    {hasSelectedTargetText
                      ? `موضع محدد: «${caretAnchor.selectedText!.slice(0, 18)}${caretAnchor.selectedText!.length > 18 ? '…' : ''}»`
                      : `موضع الإدراج: صفحة ${caretAnchor.pageIndex + 1}`}
                  </span>
                )}
                {statusNotice && (
                  <span className="text-emerald-600 dark:text-emerald-400 font-semibold truncate">
                    • {statusNotice}
                  </span>
                )}
              </div>
            </div>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <div className="hidden md:flex items-center gap-1 text-[11px] font-semibold">
              {[
                { id: 'capture' as ScannerStep, label: '1. المصدر' },
                { id: 'crop' as ScannerStep, label: '2. الحواف والمنظور' },
                { id: 'enhance' as ScannerStep, label: '3. التحسين والنص' },
              ].map((s) => (
                <button
                  key={s.id}
                  type="button"
                  disabled={
                    (s.id === 'crop' && !sourceCanvas) ||
                    (s.id === 'enhance' && !warpedCanvas)
                  }
                  onClick={() => setStep(s.id)}
                  className={`px-2.5 py-1 rounded-lg border transition cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${
                    step === s.id
                      ? 'bg-sky-600 text-white border-sky-600'
                      : btnGhostCls
                  }`}
                >
                  {s.label}
                </button>
              ))}
            </div>

            <button
              type="button"
              onClick={() => {
                stopCamera();
                onClose();
              }}
              className={`w-8 h-8 rounded-lg border flex items-center justify-center cursor-pointer transition ${btnGhostCls}`}
              title="إغلاق الماسح الضوئي"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Persistent Top Source Switcher Bar + Multi-Page PDF Navigator */}
        <div
          className={`flex flex-col gap-1.5 px-3 sm:px-4 py-2 border-b shrink-0 ${
            isDarkMode ? 'bg-slate-800/70 border-slate-700' : 'bg-sky-50/60 border-sky-200/70'
          }`}
        >
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => void startCamera(cameraFacing)}
                className="px-2.5 py-1.5 rounded-lg bg-sky-600 hover:bg-sky-700 text-white text-xs font-bold flex items-center gap-1.5 shadow-2xs cursor-pointer"
                title="التقاط أو استبدال من الكاميرا مع حفظ موضع المؤشر"
              >
                <Camera className="w-3.5 h-3.5" />
                <span>الكاميرا</span>
              </button>

              <button
                type="button"
                onClick={() => {
                  onCaptureAnchor?.();
                  galleryInputRef.current?.click();
                }}
                className={`px-2.5 py-1.5 rounded-lg border text-xs font-bold flex items-center gap-1.5 cursor-pointer ${btnGhostCls}`}
                title="اختيار أو استبدال صورة من المعرض مع حفظ موضع المؤشر"
              >
                <ImageIcon className="w-3.5 h-3.5 text-emerald-600" />
                <span>المعرض / الصور</span>
              </button>

              <button
                type="button"
                onClick={() => {
                  onCaptureAnchor?.();
                  docPdfInputRef.current?.click();
                }}
                className={`px-2.5 py-1.5 rounded-lg border text-xs font-bold flex items-center gap-1.5 cursor-pointer ${btnGhostCls}`}
                title="تحميل مستند صوري أو ملف PDF متعدد الصفحات"
              >
                <FileUp className="w-3.5 h-3.5 text-indigo-600" />
                <span>تحميل مستند صوري / PDF</span>
              </button>

              {isLoadingSource && (
                <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-sky-600 dark:text-sky-400">
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  <span>جاري التحميل...</span>
                </span>
              )}
            </div>

            <div className="text-[11px] font-medium opacity-80 truncate max-w-[260px]">
              وضع القراءة: <span className="font-bold">{activeModeLabel}</span>
            </div>
          </div>

          {/* Multi-page PDF Navigation Bar */}
          {pdfDoc && pdfPageCount > 1 && (
            <div
              className={`flex flex-wrap items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg border text-xs ${
                isDarkMode
                  ? 'bg-slate-900 border-slate-600 text-slate-200'
                  : 'bg-white border-sky-200 text-slate-800'
              }`}
            >
              <span className="font-semibold truncate max-w-[200px]" title={pdfFileName}>
                ملف PDF: {pdfFileName}
              </span>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  disabled={pdfCurrentPage <= 1 || isLoadingSource}
                  onClick={() => void handleSwitchPdfPage(pdfCurrentPage - 1)}
                  className={`px-2 py-1 rounded-md border flex items-center gap-0.5 cursor-pointer disabled:opacity-40 ${btnGhostCls}`}
                >
                  <ChevronRight className="w-3.5 h-3.5" />
                  <span>السابقة</span>
                </button>
                <span className="font-bold px-2">
                  صفحة {pdfCurrentPage} / {pdfPageCount}
                </span>
                <button
                  type="button"
                  disabled={pdfCurrentPage >= pdfPageCount || isLoadingSource}
                  onClick={() => void handleSwitchPdfPage(pdfCurrentPage + 1)}
                  className={`px-2 py-1 rounded-md border flex items-center gap-0.5 cursor-pointer disabled:opacity-40 ${btnGhostCls}`}
                >
                  <span>التالية</span>
                  <ChevronLeft className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          )}

          {/* Hidden Inputs */}
          <input
            ref={galleryInputRef}
            type="file"
            accept="image/*"
            className="hidden"
            onChange={(e) => {
              const file = e.target.files?.[0];
              e.target.value = '';
              void handleLoadImageOrPdfFile(file);
            }}
          />
          <input
            ref={docPdfInputRef}
            type="file"
            accept="image/*,application/pdf,.pdf"
            className="hidden"
            onChange={(e) => {
              const file = e.target.files?.[0];
              e.target.value = '';
              void handleLoadImageOrPdfFile(file);
            }}
          />
          <input
            ref={mobileCameraInputRef}
            type="file"
            accept="image/*"
            capture="environment"
            className="hidden"
            onChange={(e) => {
              const file = e.target.files?.[0];
              e.target.value = '';
              void handleLoadImageOrPdfFile(file);
            }}
          />
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-3 sm:p-4">
          {/* STEP 1: CAPTURE / IMPORT */}
          {step === 'capture' && (
            <div className="flex flex-col gap-3 h-full">
              {cameraError && (
                <div className="p-3 rounded-xl border border-amber-300 bg-amber-50 dark:bg-amber-950/40 dark:border-amber-700 text-amber-900 dark:text-amber-200 text-xs font-medium">
                  {cameraError}
                </div>
              )}

              <div className="relative flex-1 min-h-[280px] rounded-2xl overflow-hidden bg-slate-950 border border-slate-700 flex items-center justify-center">
                <video
                  ref={videoRef}
                  playsInline
                  muted
                  className={`w-full h-full max-h-[430px] object-contain ${
                    cameraActive ? 'block' : 'hidden'
                  }`}
                />

                {cameraActive && (
                  <>
                    <div className="pointer-events-none absolute inset-0 flex items-center justify-center p-6">
                      <div className="w-[68%] max-w-[300px] aspect-[210/297] border-2 border-sky-400/90 rounded-lg shadow-[0_0_0_9999px_rgba(2,6,23,0.45)] relative">
                        <span className="absolute -top-0.5 -right-0.5 w-5 h-5 border-t-4 border-r-4 border-sky-300 rounded-tr-sm" />
                        <span className="absolute -top-0.5 -left-0.5 w-5 h-5 border-t-4 border-l-4 border-sky-300 rounded-tl-sm" />
                        <span className="absolute -bottom-0.5 -right-0.5 w-5 h-5 border-b-4 border-r-4 border-sky-300 rounded-br-sm" />
                        <span className="absolute -bottom-0.5 -left-0.5 w-5 h-5 border-b-4 border-l-4 border-sky-300 rounded-bl-sm" />
                      </div>
                    </div>

                    <div className="absolute bottom-3 inset-x-0 flex items-center justify-center gap-3 px-3">
                      <button
                        type="button"
                        onClick={handleFlipCamera}
                        className="px-3 py-2 rounded-xl bg-slate-900/80 hover:bg-slate-800 text-white border border-white/25 text-xs font-semibold flex items-center gap-1.5 cursor-pointer"
                      >
                        <FlipHorizontal className="w-4 h-4" />
                        <span>تبديل</span>
                      </button>

                      <button
                        type="button"
                        onClick={handleCaptureFromVideo}
                        className="w-14 h-14 rounded-full bg-white text-sky-700 border-4 border-sky-500 shadow-lg flex items-center justify-center active:scale-95 transition cursor-pointer"
                        title="التقاط الورقة"
                      >
                        <Camera className="w-6 h-6" />
                      </button>

                      <button
                        type="button"
                        onClick={stopCamera}
                        className="px-3 py-2 rounded-xl bg-rose-600/90 hover:bg-rose-700 text-white text-xs font-semibold cursor-pointer"
                      >
                        إيقاف
                      </button>
                    </div>
                  </>
                )}

                {!cameraActive && (
                  <div className="flex flex-col items-center justify-center text-slate-400 text-center p-6 gap-3">
                    <ScanLine className="w-12 h-12 opacity-40" />
                    <p className="text-sm font-semibold text-slate-200">
                      اختر مصدراً من الشريط العلوي للبدء (الكاميرا، المعرض، أو مستند PDF)
                    </p>
                    <p className="text-xs max-w-md leading-relaxed">
                      يتم حفظ موضع المؤشر والنص المحدد داخل المحرر تلقائياً قبل فتح الكاميرا أو المعرض أو ملف PDF لضمان دقة الإدراج أو الاستبدال.
                    </p>
                    <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
                      <button
                        type="button"
                        onClick={() => {
                          onCaptureAnchor?.();
                          mobileCameraInputRef.current?.click();
                        }}
                        className="px-3 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold flex items-center gap-1.5 cursor-pointer"
                      >
                        <Camera className="w-3.5 h-3.5" />
                        <span>تصوير مباشر بالهاتف</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          onCaptureAnchor?.();
                          docPdfInputRef.current?.click();
                        }}
                        className="px-3 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 border border-slate-600 text-white text-xs font-bold flex items-center gap-1.5 cursor-pointer"
                      >
                        <Upload className="w-3.5 h-3.5" />
                        <span>استيراد صورة أو PDF</span>
                      </button>
                    </div>
                  </div>
                )}
              </div>
            </div>
          )}

          {/* STEP 2: EDGE DETECTION & PERSPECTIVE CROP */}
          {step === 'crop' && sourceCanvas && (
            <div className="flex flex-col gap-3 h-full">
              <div className={`flex flex-wrap items-center justify-between gap-2 p-2.5 rounded-xl border ${subSurfaceCls}`}>
                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={handleAutoDetectAgain}
                    className={`px-2.5 py-1.5 rounded-lg border text-xs font-semibold flex items-center gap-1 cursor-pointer ${btnGhostCls}`}
                  >
                    <Sparkles className="w-3.5 h-3.5 text-sky-600" />
                    <span>كشف تلقائي</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleRotateSource90}
                    className={`px-2.5 py-1.5 rounded-lg border text-xs font-semibold flex items-center gap-1 cursor-pointer ${btnGhostCls}`}
                  >
                    <RotateCw className="w-3.5 h-3.5 text-indigo-600" />
                    <span>تدوير 90°</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleSelectFullImage}
                    className={`px-2.5 py-1.5 rounded-lg border text-xs font-semibold flex items-center gap-1 cursor-pointer ${btnGhostCls}`}
                  >
                    <Maximize2 className="w-3.5 h-3.5 text-slate-600" />
                    <span>كامل الصورة</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setMagnetSnap((v) => !v)}
                    className={`px-2.5 py-1.5 rounded-lg border text-xs font-semibold flex items-center gap-1 cursor-pointer transition ${
                      magnetSnap
                        ? 'bg-emerald-600 text-white border-emerald-600'
                        : btnGhostCls
                    }`}
                  >
                    <Magnet className="w-3.5 h-3.5" />
                    <span>مغناطيس الزوايا</span>
                  </button>
                </div>

                <div className="flex items-center gap-1 text-[11px] font-bold">
                  <button
                    type="button"
                    onClick={() => setMatchRatio1to1(false)}
                    className={`px-2.5 py-1.5 rounded-lg border cursor-pointer ${
                      !matchRatio1to1
                        ? 'bg-sky-600 text-white border-sky-600'
                        : btnGhostCls
                    }`}
                  >
                    A4 قياسي (210×297)
                  </button>
                  <button
                    type="button"
                    onClick={() => setMatchRatio1to1(true)}
                    className={`px-2.5 py-1.5 rounded-lg border cursor-pointer ${
                      matchRatio1to1
                        ? 'bg-sky-600 text-white border-sky-600'
                        : btnGhostCls
                    }`}
                  >
                    مطابقة 1:1 للورقة
                  </button>
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 px-1 text-[11px] opacity-90">
                <span>
                  8 نقاط مغناطيسية (4 زوايا دائرية + 4 أوساط بيضاوية لضبط انحناء الصفحات والدفاتر).
                </span>
                <div className="flex flex-wrap items-center gap-2 font-semibold">
                  {liveCalibration && (
                    <span className="text-emerald-700 dark:text-emerald-400">
                      الأبعاد المقدرة: {liveCalibration.estimatedWidthMm}×{liveCalibration.estimatedHeightMm}mm
                      {liveCalibration.hasCurvedEdges ? ' • تسوية منحنية' : ' • 1:1'}
                    </span>
                  )}
                  {quadConfidence > 0 && (
                    <span className="text-sky-600 dark:text-sky-400">
                      دقة الكشف: {Math.round(quadConfidence * 100)}%
                    </span>
                  )}
                </div>
              </div>

              <div className="flex-1 min-h-[300px] rounded-2xl bg-slate-950 border border-slate-700 p-3 flex items-center justify-center overflow-hidden">
                <div
                  ref={cropStageRef}
                  className="relative inline-block max-w-full max-h-[56vh] select-none touch-none"
                >
                  <img
                    src={sourcePreviewUrl}
                    alt="الورقة الملتقطة"
                    draggable={false}
                    className="block max-w-full max-h-[56vh] w-auto h-auto rounded-md pointer-events-none"
                  />

                  <svg
                    viewBox="0 0 100 100"
                    preserveAspectRatio="none"
                    className="absolute inset-0 w-full h-full pointer-events-none"
                  >
                    {/* Live magnetic alignment / 90° guide lines */}
                    {snapGuides.map((g, i) => (
                      <line
                        key={i}
                        x1={g.x1 * 100}
                        y1={g.y1 * 100}
                        x2={g.x2 * 100}
                        y2={g.y2 * 100}
                        stroke={g.kind === 'angle90' ? '#10b981' : '#f59e0b'}
                        strokeWidth="1.2"
                        strokeDasharray="2 2"
                        vectorEffect="non-scaling-stroke"
                      />
                    ))}

                    {/* Flexible curved boundary path through all 8 handles */}
                    <path
                      d={curvedBoundaryPath}
                      fill="rgba(14, 165, 233, 0.14)"
                      stroke={liveCalibration?.hasCurvedEdges ? '#10b981' : '#38bdf8'}
                      strokeWidth="0.7"
                      vectorEffect="non-scaling-stroke"
                    />
                  </svg>

                  {/* 4 Corner Handles (Larger circular sky-blue handles) */}
                  {corners.map((corner, idx) => {
                    const isActive =
                      activeHandle?.type === 'corner' && activeHandle.idx === idx;
                    const isLocked = isActive && activeSnapKinds.length > 0;
                    return (
                      <button
                        key={`corner-${idx}`}
                        type="button"
                        aria-label={`زاوية ${CORNER_LABELS[idx]}`}
                        onPointerDown={(e) => handleBoundaryPointerDown(e, 'corner', idx)}
                        onPointerMove={(e) => handleBoundaryPointerMove(e, 'corner', idx)}
                        onPointerUp={(e) => handleBoundaryPointerUp(e, 'corner', idx)}
                        onPointerCancel={(e) => handleBoundaryPointerUp(e, 'corner', idx)}
                        style={{
                          left: `${corner.x * 100}%`,
                          top: `${corner.y * 100}%`,
                          transform: 'translate(-50%, -50%)',
                          touchAction: 'none',
                        }}
                        className={`absolute w-9 h-9 rounded-full border-[3px] shadow-lg flex items-center justify-center cursor-grab active:cursor-grabbing transition-transform ${
                          isLocked
                            ? 'bg-emerald-500 border-white scale-115 ring-4 ring-emerald-400/50'
                            : isActive
                            ? 'bg-sky-500 border-white scale-110 ring-2 ring-sky-300/60'
                            : 'bg-sky-600/90 border-white'
                        }`}
                      >
                        <span className="w-2.5 h-2.5 rounded-full bg-white" />
                      </button>
                    );
                  })}

                  {/* 4 Edge Midpoint Handles (Distinct smaller oval pills with generous touch area) */}
                  {midpoints.map((mid, idx) => {
                    const isHorizontalEdge = idx === 0 || idx === 2;
                    const isActive =
                      activeHandle?.type === 'midpoint' && activeHandle.idx === idx;
                    const isLocked = isActive && activeSnapKinds.length > 0;
                    return (
                      <button
                        key={`mid-${idx}`}
                        type="button"
                        aria-label={`وسط ضلع ${MIDPOINT_LABELS[idx]}`}
                        onPointerDown={(e) => handleBoundaryPointerDown(e, 'midpoint', idx)}
                        onPointerMove={(e) => handleBoundaryPointerMove(e, 'midpoint', idx)}
                        onPointerUp={(e) => handleBoundaryPointerUp(e, 'midpoint', idx)}
                        onPointerCancel={(e) => handleBoundaryPointerUp(e, 'midpoint', idx)}
                        style={{
                          left: `${mid.x * 100}%`,
                          top: `${mid.y * 100}%`,
                          transform: 'translate(-50%, -50%)',
                          touchAction: 'none',
                        }}
                        className="absolute w-9 h-9 flex items-center justify-center cursor-grab active:cursor-grabbing bg-transparent"
                      >
                        <span
                          className={`block rounded-full border-2 shadow-md transition-transform ${
                            isHorizontalEdge ? 'w-6 h-3' : 'w-3 h-6'
                          } ${
                            isLocked
                              ? 'bg-emerald-400 border-white scale-115 ring-4 ring-emerald-400/50'
                              : isActive
                              ? 'bg-teal-400 border-white scale-110'
                              : 'bg-emerald-600/95 border-white'
                          }`}
                        />
                      </button>
                    );
                  })}

                  {/* 3x Magnifier Loupe with live magnetic lock status indicator */}
                  {activeHandle && loupePos && (
                    <div
                      className={`pointer-events-none absolute z-30 flex flex-col items-center gap-1`}
                      style={{
                        left: loupePos.x > 0.5 ? '14px' : 'calc(100% - 126px)',
                        top: '14px',
                      }}
                    >
                      <div
                        className={`rounded-full border-[3px] shadow-2xl overflow-hidden bg-slate-900 ${
                          activeSnapKinds.length > 0 ? 'border-emerald-400' : 'border-sky-400'
                        }`}
                        style={{ width: 112, height: 112 }}
                      >
                        <canvas ref={loupeCanvasRef} className="w-full h-full block" />
                      </div>
                      <span
                        className={`px-2 py-0.5 rounded-full text-[10px] font-bold shadow ${
                          activeSnapKinds.length > 0
                            ? 'bg-emerald-600 text-white'
                            : 'bg-slate-900/90 text-sky-200 border border-sky-400/40'
                        }`}
                      >
                        {activeSnapKinds.includes('angle90')
                          ? 'مثبّت 90° ✓'
                          : activeSnapKinds.includes('edge')
                          ? 'مثبّت على الحافة ✓'
                          : activeSnapKinds.length > 0
                          ? 'محاذاة مغناطيسية ✓'
                          : 'تكبير ×3'}
                      </span>
                    </div>
                  )}
                </div>
              </div>
            </div>
          )}

          {/* STEP 3: ENHANCE & SEPARATED OCR PIPELINE */}
          {step === 'enhance' && (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-3 h-full">
              {/* Preview & Enhancement (True Color preserved independently) */}
              <div className="lg:col-span-5 flex flex-col gap-2.5">
                <div className={`p-2.5 rounded-xl border flex flex-col gap-2 ${subSurfaceCls}`}>
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-xs font-bold flex items-center gap-1.5">
                      <Wand2 className="w-3.5 h-3.5 text-sky-600" />
                      وضع المعالجة (يحفظ الألوان الحقيقية مستقلة)
                    </span>
                    <div className="flex items-center gap-1.5">
                      {lastCalibration && (
                        <span className="text-[10px] font-bold text-emerald-700 dark:text-emerald-400">
                          {lastCalibration.scaleMode === 'paper_1to1'
                            ? `1:1 (${lastCalibration.estimatedWidthMm}×${lastCalibration.estimatedHeightMm}mm)`
                            : 'A4 (210×297mm • 1:1)'}
                        </span>
                      )}
                      {isEnhancing && <Loader2 className="w-3.5 h-3.5 animate-spin text-sky-600" />}
                    </div>
                  </div>

                  <div className="grid grid-cols-3 gap-1.5 text-[11px] font-bold">
                    {(
                      [
                        { id: 'true_color', label: 'ألوان حقيقية' },
                        { id: 'crisp_bw', label: 'أبيض وأسود نقي' },
                        { id: 'archival_gray', label: 'رمادي أرشيفي' },
                      ] as { id: ScannerOutputMode; label: string }[]
                    ).map((m) => (
                      <button
                        key={m.id}
                        type="button"
                        onClick={() => setEnhanceOptions((prev) => ({ ...prev, mode: m.id }))}
                        className={`py-1.5 px-1 rounded-lg border transition cursor-pointer ${
                          enhanceOptions.mode === m.id
                            ? 'bg-sky-600 text-white border-sky-600'
                            : btnGhostCls
                        }`}
                      >
                        {m.label}
                      </button>
                    ))}
                  </div>

                  <div className="grid grid-cols-2 gap-x-3 gap-y-1 text-[11px]">
                    <label className="flex flex-col gap-0.5">
                      <span className="flex justify-between">
                        <span>إزالة الظلال</span>
                        <span className="font-semibold">{enhanceOptions.shadowRemoval}%</span>
                      </span>
                      <input
                        type="range"
                        min={0}
                        max={100}
                        value={enhanceOptions.shadowRemoval}
                        onChange={(e) =>
                          setEnhanceOptions((prev) => ({
                            ...prev,
                            shadowRemoval: Number(e.target.value),
                          }))
                        }
                      />
                    </label>
                    <label className="flex flex-col gap-0.5">
                      <span className="flex justify-between">
                        <span>الحدّة</span>
                        <span className="font-semibold">{enhanceOptions.sharpness}%</span>
                      </span>
                      <input
                        type="range"
                        min={0}
                        max={100}
                        value={enhanceOptions.sharpness}
                        onChange={(e) =>
                          setEnhanceOptions((prev) => ({
                            ...prev,
                            sharpness: Number(e.target.value),
                          }))
                        }
                      />
                    </label>
                    <label className="flex flex-col gap-0.5">
                      <span className="flex justify-between">
                        <span>السطوع</span>
                        <span className="font-semibold">{enhanceOptions.brightness}</span>
                      </span>
                      <input
                        type="range"
                        min={-40}
                        max={40}
                        value={enhanceOptions.brightness}
                        onChange={(e) =>
                          setEnhanceOptions((prev) => ({
                            ...prev,
                            brightness: Number(e.target.value),
                          }))
                        }
                      />
                    </label>
                    <label className="flex flex-col gap-0.5">
                      <span className="flex justify-between">
                        <span>التباين</span>
                        <span className="font-semibold">{enhanceOptions.contrast}</span>
                      </span>
                      <input
                        type="range"
                        min={-30}
                        max={50}
                        value={enhanceOptions.contrast}
                        onChange={(e) =>
                          setEnhanceOptions((prev) => ({
                            ...prev,
                            contrast: Number(e.target.value),
                          }))
                        }
                      />
                    </label>
                  </div>

                  {/* Reference layer toggles */}
                  <div className="pt-1.5 border-t border-slate-200 dark:border-slate-700 flex flex-col gap-1 text-[11px]">
                    <label className="inline-flex items-center gap-2 cursor-pointer font-semibold">
                      <input
                        type="checkbox"
                        checked={attachReferenceImage}
                        onChange={(e) => setAttachReferenceImage(e.target.checked)}
                      />
                      <Layers className="w-3.5 h-3.5 text-sky-600" />
                      <span>إرفاق الصورة المحسّنة كطبقة مرجعية</span>
                    </label>
                    {attachReferenceImage && (
                      <label className="inline-flex items-center gap-2 cursor-pointer pr-5 opacity-85">
                        <input
                          type="checkbox"
                          checked={hideReferenceOnPrint}
                          onChange={(e) => setHideReferenceOnPrint(e.target.checked)}
                        />
                        <span>إخفاؤها عند الطباعة والتصدير PDF</span>
                      </label>
                    )}
                  </div>
                </div>

                {/* Preview frame with optional ROI drawing overlay */}
                <div className="flex flex-col gap-1.5">
                  <div className="flex flex-wrap items-center justify-between gap-1 text-[11px]">
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => {
                          setOcrScope('full');
                          setRoiRect(null);
                        }}
                        className={`px-2 py-1 rounded-md border font-bold cursor-pointer ${
                          ocrScope === 'full'
                            ? 'bg-sky-600 text-white border-sky-600'
                            : btnGhostCls
                        }`}
                      >
                        الصفحة كاملة
                      </button>
                      <button
                        type="button"
                        onClick={() => setOcrScope('roi')}
                        className={`px-2 py-1 rounded-md border font-bold flex items-center gap-1 cursor-pointer ${
                          ocrScope === 'roi'
                            ? 'bg-amber-600 text-white border-amber-600'
                            : btnGhostCls
                        }`}
                      >
                        <BoxSelect className="w-3 h-3" />
                        <span>تحديد منطقة (ROI)</span>
                      </button>
                    </div>
                    {ocrScope === 'roi' && (
                      <div className="flex items-center gap-1">
                        <button
                          type="button"
                          onClick={() => setRoiRect({ x: 0.03, y: 0.02, width: 0.94, height: 0.22 })}
                          className={`px-1.5 py-0.5 rounded border cursor-pointer ${btnGhostCls}`}
                        >
                          ترويسة
                        </button>
                        <button
                          type="button"
                          onClick={() => setRoiRect({ x: 0.04, y: 0.25, width: 0.92, height: 0.48 })}
                          className={`px-1.5 py-0.5 rounded border cursor-pointer ${btnGhostCls}`}
                        >
                          وسط/جدول
                        </button>
                        <button
                          type="button"
                          onClick={() => setRoiRect({ x: 0.05, y: 0.72, width: 0.9, height: 0.25 })}
                          className={`px-1.5 py-0.5 rounded border cursor-pointer ${btnGhostCls}`}
                        >
                          توقيع
                        </button>
                      </div>
                    )}
                  </div>

                  <div className="min-h-[240px] max-h-[380px] rounded-xl bg-slate-950 border border-slate-700 p-2 flex items-center justify-center overflow-hidden">
                    {enhancedDataUrl ? (
                      <div
                        ref={enhanceStageRef}
                        onPointerDown={handleRoiPointerDown}
                        onPointerMove={handleRoiPointerMove}
                        onPointerUp={handleRoiPointerUp}
                        onPointerCancel={handleRoiPointerUp}
                        style={{ touchAction: ocrScope === 'roi' ? 'none' : 'auto' }}
                        className={`relative inline-block max-w-full max-h-[356px] select-none ${
                          ocrScope === 'roi' ? 'cursor-crosshair' : ''
                        }`}
                      >
                        <img
                          src={enhancedDataUrl}
                          alt="النسخة المحسّنة"
                          draggable={false}
                          className="block max-w-full max-h-[356px] w-auto h-auto rounded-sm shadow-md pointer-events-none"
                        />
                        {ocrScope === 'roi' && roiRect && (
                          <div
                            className="pointer-events-none absolute border-2 border-amber-400 bg-amber-400/20 rounded-sm shadow-[0_0_0_9999px_rgba(2,6,23,0.4)]"
                            style={{
                              left: `${roiRect.x * 100}%`,
                              top: `${roiRect.y * 100}%`,
                              width: `${roiRect.width * 100}%`,
                              height: `${roiRect.height * 100}%`,
                            }}
                          />
                        )}
                      </div>
                    ) : (
                      <Loader2 className="w-6 h-6 animate-spin text-sky-400" />
                    )}
                  </div>
                  {ocrScope === 'roi' && (
                    <span className="text-[11px] opacity-80">
                      اسحب فوق الصورة لتحديد المنطقة المطلوب استخراج نصها فقط (دون المساس بالألوان الحقيقية للورقة).
                    </span>
                  )}
                </div>
              </div>

              {/* OCR Controls + Editable Result */}
              <div className="lg:col-span-7 flex flex-col gap-2.5">
                <div className={`p-2.5 rounded-xl border flex flex-col gap-2 ${subSurfaceCls}`}>
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex flex-wrap items-center gap-1.5 text-[11px] font-bold">
                      <select
                        value={ocrEngineMode}
                        onChange={(e) => setOcrEngineMode(e.target.value as ScannerOcrEngineMode)}
                        className={`px-2 py-1.5 rounded-lg border text-xs font-semibold ${btnGhostCls}`}
                      >
                        <option value="auto">تلقائي (سحابي عند الاتصال / محلي بدون نت)</option>
                        <option value="local">محلي بالكامل (ara.traineddata - بدون نت)</option>
                        <option value="cloud">سحابي عالي الدقة</option>
                      </select>
                      <select
                        value={ocrLang}
                        onChange={(e) => setOcrLang(e.target.value as 'ara' | 'ara+eng')}
                        className={`px-2 py-1.5 rounded-lg border text-xs font-semibold ${btnGhostCls}`}
                      >
                        <option value="ara">العربية</option>
                        <option value="ara+eng">عربي + إنجليزي</option>
                      </select>
                    </div>

                    <button
                      type="button"
                      disabled={isRunningOcr || (!warpedCanvas && !enhancedCanvas)}
                      onClick={() => void handleRunOcr()}
                      className="px-3.5 py-1.5 rounded-lg bg-sky-600 hover:bg-sky-700 disabled:opacity-50 text-white text-xs font-bold flex items-center gap-1.5 shadow-xs cursor-pointer"
                    >
                      {isRunningOcr ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      ) : (
                        <FileText className="w-3.5 h-3.5" />
                      )}
                      <span>
                        {ocrScope === 'roi' ? 'استخراج المنطقة المحددة (OCR)' : 'استخراج النص (OCR)'}
                      </span>
                    </button>
                  </div>

                  {/* Progress & Source Indicator */}
                  {(isRunningOcr || ocrProgress.phase === 'done' || ocrProgress.phase === 'error') && (
                    <div className="flex flex-col gap-1">
                      <div className="flex items-center justify-between text-[11px]">
                        <span
                          className={
                            ocrProgress.phase === 'error'
                              ? 'text-rose-600 font-semibold'
                              : ocrProgress.phase === 'done'
                              ? 'text-emerald-600 font-semibold'
                              : 'opacity-85'
                          }
                        >
                          {ocrProgress.message}
                        </span>
                        <span className="font-bold">{ocrProgress.progress}%</span>
                      </div>
                      <div className="h-1.5 w-full rounded-full bg-slate-200 dark:bg-slate-700 overflow-hidden">
                        <div
                          className={`h-full transition-all duration-200 ${
                            ocrProgress.phase === 'error'
                              ? 'bg-rose-500'
                              : ocrProgress.phase === 'done'
                              ? 'bg-emerald-500'
                              : 'bg-sky-600'
                          }`}
                          style={{ width: `${ocrProgress.progress}%` }}
                        />
                      </div>
                    </div>
                  )}

                  {ocrFallbackNote && (
                    <div className="text-[11px] text-amber-700 dark:text-amber-300">
                      ملاحظة: {ocrFallbackNote}
                    </div>
                  )}
                </div>

                {/* Required Copy / Re-extract / Clear & Editing Toolbar */}
                <div className={`flex flex-wrap items-center gap-1 p-1.5 rounded-xl border ${subSurfaceCls}`}>
                  <button
                    type="button"
                    disabled={!hasExtractedText}
                    onClick={() => void handleCopyPlain()}
                    className={`px-2 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1 cursor-pointer disabled:opacity-40 ${btnGhostCls}`}
                  >
                    {copiedState === 'raw' ? (
                      <Check className="w-3 h-3 text-emerald-600" />
                    ) : (
                      <Copy className="w-3 h-3" />
                    )}
                    <span>نسخ نص خام</span>
                  </button>

                  <button
                    type="button"
                    disabled={!hasExtractedText}
                    onClick={() => void handleCopyFormatted()}
                    className={`px-2 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1 cursor-pointer disabled:opacity-40 ${btnGhostCls}`}
                  >
                    {copiedState === 'rich' ? (
                      <Check className="w-3 h-3 text-emerald-600" />
                    ) : (
                      <Type className="w-3 h-3 text-sky-600" />
                    )}
                    <span>نسخ منسّق (RTL)</span>
                  </button>

                  <button
                    type="button"
                    disabled={isRunningOcr || (!warpedCanvas && !enhancedCanvas)}
                    onClick={() => void handleRunOcr()}
                    className={`px-2 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1 cursor-pointer disabled:opacity-40 ${btnGhostCls}`}
                  >
                    <RefreshCw className="w-3 h-3 text-indigo-600" />
                    <span>إعادة الاستخراج</span>
                  </button>

                  <button
                    type="button"
                    disabled={!scannedHtml.trim()}
                    onClick={handleClearText}
                    className={`px-2 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1 cursor-pointer disabled:opacity-40 ${btnGhostCls}`}
                  >
                    <Eraser className="w-3 h-3 text-rose-500" />
                    <span>مسح النص</span>
                  </button>

                  <div className="w-px h-4 bg-slate-300 dark:bg-slate-600 mx-0.5 hidden sm:block" />

                  <button
                    type="button"
                    disabled={!hasExtractedText}
                    onClick={handleProofread}
                    className={`px-2 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1 cursor-pointer disabled:opacity-40 ${btnGhostCls}`}
                  >
                    <Sparkles className="w-3 h-3 text-amber-500" />
                    <span>التصحيح اللغوي</span>
                  </button>

                  <button
                    type="button"
                    disabled={!hasExtractedText}
                    onClick={handleUnifyFormatting}
                    className={`px-2 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1 cursor-pointer disabled:opacity-40 ${btnGhostCls}`}
                  >
                    <AlignJustify className="w-3 h-3 text-emerald-600" />
                    <span>توحيد التنسيق</span>
                  </button>

                  <button
                    type="button"
                    disabled={!hasExtractedText}
                    onClick={() => setShowFindReplace((v) => !v)}
                    className={`px-2 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1 cursor-pointer disabled:opacity-40 ${
                      showFindReplace ? 'bg-sky-600 text-white border-sky-600' : btnGhostCls
                    }`}
                  >
                    <Search className="w-3 h-3" />
                    <span>استبدال/حذف</span>
                  </button>

                  <button
                    type="button"
                    onClick={() => setEditorViewMode((m) => (m === 'rich' ? 'raw' : 'rich'))}
                    className={`px-2 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1 cursor-pointer ${btnGhostCls}`}
                  >
                    {editorViewMode === 'rich' ? (
                      <>
                        <Code2 className="w-3 h-3 text-indigo-500" />
                        <span>HTML</span>
                      </>
                    ) : (
                      <>
                        <Eye className="w-3 h-3 text-sky-600" />
                        <span>منسّق</span>
                      </>
                    )}
                  </button>

                  <button
                    type="button"
                    onClick={handleResetScan}
                    className={`px-2 py-1 rounded-lg border text-[11px] font-semibold flex items-center gap-1 cursor-pointer mr-auto ${btnGhostCls}`}
                  >
                    <RefreshCw className="w-3 h-3 text-rose-500" />
                    <span>إعادة المسح</span>
                  </button>
                </div>

                {showFindReplace && (
                  <div className={`flex flex-wrap items-center gap-1.5 p-2 rounded-xl border ${subSurfaceCls}`}>
                    <input
                      type="text"
                      value={findText}
                      onChange={(e) => setFindText(e.target.value)}
                      placeholder="نص للبحث..."
                      className={`flex-1 min-w-[110px] px-2 py-1 rounded-lg border text-xs ${btnGhostCls}`}
                    />
                    <input
                      type="text"
                      value={replaceText}
                      onChange={(e) => setReplaceText(e.target.value)}
                      placeholder="البديل..."
                      className={`flex-1 min-w-[110px] px-2 py-1 rounded-lg border text-xs ${btnGhostCls}`}
                    />
                    <button
                      type="button"
                      onClick={() => handleApplyReplace(false)}
                      className="px-2.5 py-1 rounded-lg bg-sky-600 text-white text-xs font-bold cursor-pointer"
                    >
                      استبدال
                    </button>
                    <button
                      type="button"
                      onClick={() => handleApplyReplace(true)}
                      className="px-2.5 py-1 rounded-lg bg-rose-600 text-white text-xs font-bold flex items-center gap-1 cursor-pointer"
                    >
                      <Trash2 className="w-3 h-3" />
                      <span>حذف</span>
                    </button>
                  </div>
                )}

                {/* Direct Editable Preview Box (RTL, letter-spacing: 0px) */}
                <div className="flex-1 min-h-[220px] max-h-[340px] flex flex-col rounded-xl border border-slate-300 dark:border-slate-700 overflow-hidden bg-white dark:bg-slate-950">
                  <div className="px-3 py-1.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between text-[11px] opacity-80">
                    <span>معاينة وتحرير مباشر للنص المستخرج (RTL • تباعد أحرف 0px)</span>
                    {ocrEngineUsed && (
                      <span className="font-semibold text-sky-600 dark:text-sky-400">
                        {ocrEngineUsed === 'cloud'
                          ? 'المصدر: سحابي عالي الدقة'
                          : 'المصدر: محلي (ara.traineddata)'}
                      </span>
                    )}
                  </div>
                  {editorViewMode === 'rich' ? (
                    <div
                      ref={richEditableRef}
                      contentEditable
                      suppressContentEditableWarning
                      dir="rtl"
                      onInput={(e) => setScannedHtml(e.currentTarget.innerHTML)}
                      style={{
                        direction: 'rtl',
                        letterSpacing: '0px',
                        fontFamily: "'Amiri', 'Cairo', 'Traditional Arabic', serif",
                        lineHeight: 1.7,
                      }}
                      className="flex-1 overflow-y-auto p-3 text-sm text-slate-900 dark:text-slate-100 focus:outline-none"
                      data-placeholder="اضغط «استخراج النص (OCR)» لقراءة الصفحة أو المنطقة المحددة..."
                    />
                  ) : (
                    <textarea
                      dir="rtl"
                      value={scannedHtml}
                      onChange={(e) => setScannedHtml(e.target.value)}
                      placeholder="محتوى HTML القابل للتعديل..."
                      style={{ letterSpacing: '0px' }}
                      className="flex-1 w-full p-3 text-xs font-mono bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 focus:outline-none resize-none"
                    />
                  )}
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Footer Actions */}
        <div
          className={`flex flex-wrap items-center justify-between gap-2 px-3 sm:px-4 py-2.5 border-t shrink-0 ${
            isDarkMode ? 'bg-slate-900 border-slate-700' : 'bg-slate-50 border-slate-200'
          }`}
        >
          <div className="flex items-center gap-1.5">
            {step === 'crop' && (
              <button
                type="button"
                onClick={() => setStep('capture')}
                className={`px-3 py-2 rounded-xl border text-xs font-bold flex items-center gap-1 cursor-pointer ${btnGhostCls}`}
              >
                <ArrowRight className="w-3.5 h-3.5" />
                <span>العودة للمصدر</span>
              </button>
            )}
            {step === 'enhance' && (
              <button
                type="button"
                onClick={() => setStep('crop')}
                className={`px-3 py-2 rounded-xl border text-xs font-bold flex items-center gap-1 cursor-pointer ${btnGhostCls}`}
              >
                <Crop className="w-3.5 h-3.5" />
                <span>تعديل الحواف</span>
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            {step === 'crop' && (
              <button
                type="button"
                disabled={isWarping}
                onClick={handleApplyWarp}
                className="px-4 py-2 rounded-xl bg-sky-600 hover:bg-sky-700 disabled:opacity-50 text-white text-xs font-bold flex items-center gap-1.5 shadow-xs cursor-pointer"
              >
                {isWarping ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <Check className="w-4 h-4" />
                )}
                <span>تطبيق التسوية والمتابعة</span>
              </button>
            )}

            {step === 'enhance' && (
              <>
                <button
                  type="button"
                  disabled={!enhancedDataUrl}
                  onClick={handleInsertImageOnly}
                  className={`px-3 py-2 rounded-xl border text-xs font-bold flex items-center gap-1.5 cursor-pointer disabled:opacity-40 ${btnGhostCls}`}
                >
                  <ImageIcon className="w-3.5 h-3.5 text-indigo-600" />
                  <span>إدراج الصورة فقط</span>
                </button>
                {hasSelectedTargetText && (
                  <button
                    type="button"
                    disabled={!canInsertDocContent}
                    onClick={() => handleInsertAction('replace')}
                    className="px-3 py-2 rounded-xl bg-amber-600 hover:bg-amber-700 disabled:opacity-40 text-white text-xs font-bold flex items-center gap-1.5 shadow-xs cursor-pointer"
                  >
                    <Replace className="w-3.5 h-3.5" />
                    <span>استبدال المحدد</span>
                  </button>
                )}
                <button
                  type="button"
                  disabled={!canInsertDocContent}
                  onClick={() => handleInsertAction('merge')}
                  className="px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-40 text-white text-xs font-bold flex items-center gap-1.5 shadow-xs cursor-pointer"
                >
                  <FileText className="w-3.5 h-3.5" />
                  <span>دمج كفقرات</span>
                </button>
                <button
                  type="button"
                  disabled={!canInsertDocContent}
                  onClick={() => handleInsertAction('newPage')}
                  className="px-3.5 py-2 rounded-xl bg-sky-600 hover:bg-sky-700 disabled:opacity-40 text-white text-xs font-bold flex items-center gap-1.5 shadow-xs cursor-pointer"
                >
                  <FilePlus2 className="w-3.5 h-3.5" />
                  <span>إدراج صفحة A4 جديدة</span>
                </button>
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

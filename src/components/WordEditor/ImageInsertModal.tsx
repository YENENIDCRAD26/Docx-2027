import React, { useState, useRef, useEffect } from 'react';
import { 
  X, 
  Camera, 
  Upload, 
  Check, 
  Image as ImageIcon, 
  RotateCw, 
  Move, 
  Sliders, 
  Frame,
  Crop, 
  Maximize2, 
  Square, 
  Smartphone, 
  Monitor, 
  RefreshCw,
  ZoomIn,
  ZoomOut,
  Lock,
  Unlock,
  FlipHorizontal,
  FlipVertical,
  Sun,
  Contrast,
  Sparkles,
  Trash2
} from 'lucide-react';
import { memoryManager } from '../../utils/memoryManager';

export interface ExcelImageInsertPayload {
  url: string;
  widthPx: number;
  heightPx: number;
  rotation: number;
  frameStyle: string;
  imageEffect: string;
  flipH?: boolean;
  flipV?: boolean;
  brightness?: number;
  contrast?: number;
  saturation?: number;
}

interface ImageInsertModalProps {
  isOpen: boolean;
  onClose: () => void;
  onInsertImageHtml: (html: string) => void;
  mode?: 'word' | 'excel';
  onInsertExcelImage?: (payload: ExcelImageInsertPayload) => void;
}

export const ImageInsertModal: React.FC<ImageInsertModalProps> = ({
  isOpen,
  onClose,
  onInsertImageHtml,
  mode = 'word',
  onInsertExcelImage
}) => {
  const [imageSrc, setImageSrc] = useState<string>('');
  const [urlInput, setUrlInput] = useState<string>('');
  const [naturalAspect, setNaturalAspect] = useState<number>(4 / 3);
  const [imageWidthCm, setImageWidthCm] = useState<number>(6.0); // Default 6cm
  const [imageHeightCm, setImageHeightCm] = useState<number>(4.5);
  const [aspectRatioLocked, setAspectRatioLocked] = useState<boolean>(true);
  const [alignment, setAlignment] = useState<'right' | 'center' | 'left'>('center');
  const [wrapMode, setWrapMode] = useState<'inline' | 'float-right' | 'float-left' | 'in-front' | 'behind'>('inline');
  const [rotation, setRotation] = useState<number>(0);
  const [flipH, setFlipH] = useState<boolean>(false);
  const [flipV, setFlipV] = useState<boolean>(false);
  const [brightness, setBrightness] = useState<number>(100); // 50 to 150%
  const [contrast, setContrast] = useState<number>(100);     // 50 to 150%
  const [saturation, setSaturation] = useState<number>(100); // 0 to 200%
  const [frameStyle, setFrameStyle] = useState<string>('none');
  const [imageEffect, setImageEffect] = useState<string>('none');
  const [isCropOpen, setIsCropOpen] = useState<boolean>(false);
  const [wasCropped, setWasCropped] = useState<boolean>(false);
  const [isCompressing, setIsCompressing] = useState<boolean>(false);
  
  const fileInputRef = useRef<HTMLInputElement>(null);
  const cameraInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!isOpen) {
      setImageSrc('');
      setUrlInput('');
      setRotation(0);
      setFlipH(false);
      setFlipV(false);
      setBrightness(100);
      setContrast(100);
      setSaturation(100);
      setFrameStyle('none');
      setImageEffect('none');
      setWrapMode('inline');
      setAlignment('center');
      setIsCropOpen(false);
      setWasCropped(false);
      setImageWidthCm(mode === 'excel' ? 5.5 : 6.0);
      setImageHeightCm(4.5);
      setAspectRatioLocked(true);
    }
  }, [isOpen, mode]);

  if (!isOpen) return null;

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsCompressing(true);
    try {
      const reader = new FileReader();
      reader.onload = async (event) => {
        if (event.target?.result) {
          const optimized = await memoryManager.compressImageDataUrlIfOversized(
            event.target.result as string,
            1600,
            0.85
          );
          setImageSrc(optimized);
          setIsCompressing(false);
        }
      };
      reader.readAsDataURL(file);
    } catch {
      setIsCompressing(false);
    }
  };

  const handleAutoEnhance = () => {
    setBrightness(112);
    setContrast(118);
    setSaturation(110);
    setImageEffect('none');
  };

  const handleWidthChange = (newW: number) => {
    setImageWidthCm(newW);
    if (aspectRatioLocked && naturalAspect > 0) {
      const newH = Math.round((newW / naturalAspect) * 10) / 10;
      setImageHeightCm(Math.max(1.0, Math.min(25.0, newH)));
    }
  };

  const handleInsert = () => {
    if (!imageSrc || !imageSrc.trim()) return;

    if (mode === 'excel' && onInsertExcelImage) {
      const widthPx = Math.max(80, Math.min(640, Math.round(imageWidthCm * 37.8)));
      const heightPx = Math.max(60, Math.min(600, Math.round(imageHeightCm * 37.8)));
      onInsertExcelImage({
        url: imageSrc.trim(),
        widthPx,
        heightPx,
        rotation,
        frameStyle,
        imageEffect,
        flipH,
        flipV,
        brightness,
        contrast,
        saturation,
      });
      onClose();
      return;
    }

    let style = `width: ${imageWidthCm}cm; height: ${imageHeightCm}cm; max-width: 100%; object-fit: contain; cursor: grab; transition: box-shadow 0.2s, border-color 0.2s;`;
    
    const transforms: string[] = [];
    if (rotation !== 0) transforms.push(`rotate(${rotation}deg)`);
    if (flipH) transforms.push(`scaleX(-1)`);
    if (flipV) transforms.push(`scaleY(-1)`);
    if (transforms.length > 0) {
      style += ` transform: ${transforms.join(' ')};`;
    }

    const filters: string[] = [];
    if (brightness !== 100) filters.push(`brightness(${brightness}%)`);
    if (contrast !== 100) filters.push(`contrast(${contrast}%)`);
    if (saturation !== 100) filters.push(`saturate(${saturation}%)`);
    if (imageEffect === 'grayscale') filters.push(`grayscale(100%)`);
    if (imageEffect === 'sepia') filters.push(`sepia(80%)`);
    if (filters.length > 0) {
      style += ` filter: ${filters.join(' ')};`;
    }

    if (wrapMode === 'float-right') {
      style += ` float: right; margin: 0 0 12px 16px; display: inline-block;`;
    } else if (wrapMode === 'float-left') {
      style += ` float: left; margin: 0 16px 12px 0; display: inline-block;`;
    } else if (wrapMode === 'in-front') {
      style += ` position: absolute; top: 3cm; right: 2cm; z-index: 25; box-shadow: 0 12px 28px rgba(0,0,0,0.22);`;
    } else if (wrapMode === 'behind') {
      style += ` position: absolute; top: 3cm; right: 2cm; z-index: 5; opacity: 0.72;`;
    } else {
      style += ` display: block; margin: ${alignment === 'center' ? '8px auto' : alignment === 'right' ? '8px 0 8px auto' : '8px auto 8px 0'};`;
    }

    // Frame styling
    if (frameStyle === 'classic') {
      style += ` border: 3px solid #1e3a8a; padding: 4px; background: white; box-shadow: 0 4px 10px rgba(0,0,0,0.1);`;
    } else if (frameStyle === 'gold') {
      style += ` border: 4px solid #b45309; outline: 2px solid #fde047; padding: 4px; background: white; box-shadow: 0 6px 15px rgba(180,83,9,0.2);`;
    } else if (frameStyle === 'rounded') {
      style += ` border-radius: 12px; border: 2px solid #cbd5e1; box-shadow: 0 8px 20px rgba(0,0,0,0.15);`;
    } else if (frameStyle === 'shadow') {
      style += ` box-shadow: 0 12px 25px -5px rgba(0,0,0,0.3); border-radius: 4px;`;
    }

    let html = '';
    if (wrapMode === 'in-front' || wrapMode === 'behind') {
      html = `<p><br></p><img src="${imageSrc}" data-word-image="true" data-wrap-mode="${wrapMode}" data-free-position="true" loading="lazy" decoding="async" style="${style}" alt="صورة المستند" /><p><br></p>`;
    } else {
      html = `<p><br></p><div class="word-image-wrapper" data-word-image-wrapper="true" data-wrap-mode="${wrapMode}" contenteditable="false" style="text-align: ${alignment}; position: relative; margin: 10px 0;"><img src="${imageSrc}" data-word-image="true" data-wrap-mode="${wrapMode}" loading="lazy" decoding="async" style="${style}" alt="صورة المستند" /></div><p><br></p>`;
    }
    
    onInsertImageHtml(html);
    onClose();
  };

  return (
    <div className="fixed inset-0 bg-black/60 backdrop-blur-xs z-[200] flex items-center justify-center p-4 animate-in fade-in" dir="rtl">
      <div className="bg-white rounded-2xl shadow-2xl border border-slate-300 w-full max-w-2xl overflow-hidden flex flex-col max-h-[92vh]">
        
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-3.5 bg-slate-900 text-white">
          <div className="flex items-center gap-2">
            <ImageIcon className="w-5 h-5 text-emerald-400" />
            <h3 className="font-bold text-sm">
              {mode === 'excel' ? 'إدراج وتنسيق صورة في جدول إكسل' : 'إدراج وتنسيق صورة احترافية (Word Pro)'}
            </h3>
          </div>
          <button onClick={onClose} className="p-1 hover:bg-slate-800 rounded-lg text-slate-300 hover:text-white transition cursor-pointer">
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Content */}
        <div className="p-5 overflow-y-auto space-y-4 text-xs">

          {/* 1. Source Selection */}
          {!imageSrc ? (
            <div className="border-2 border-dashed border-slate-300 rounded-xl p-8 text-center space-y-4 bg-slate-50 relative">
              {isCompressing && (
                <div className="absolute inset-0 bg-white/80 backdrop-blur-2xs flex flex-col items-center justify-center gap-2 z-10">
                  <div className="w-8 h-8 border-3 border-blue-600 border-t-transparent rounded-full animate-spin"></div>
                  <span className="font-bold text-slate-700 text-xs">جاري معالجة وضغط الصورة بذكاء (Smart Compression)...</span>
                </div>
              )}

              <div className="w-16 h-16 bg-blue-100 text-blue-600 rounded-full flex items-center justify-center mx-auto shadow-xs">
                <ImageIcon className="w-8 h-8" />
              </div>
              <div className="space-y-1">
                <h4 className="font-bold text-slate-800 text-sm">اختر مصدر الصورة للإدراج الفوري في المستند:</h4>
                <p className="text-slate-500 text-[11px]">التقاط بالكاميرا مباشرة أو اختيارها من معرض الصور (Gallery) مع ضغط ذكي يحافظ على وضوح التفاصيل</p>
              </div>

              <div className="flex flex-wrap items-center justify-center gap-3 pt-2">
                <button
                  type="button"
                  onClick={() => cameraInputRef.current?.click()}
                  className="flex items-center gap-2 px-5 py-3 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl font-bold shadow-md transition cursor-pointer active:scale-95"
                >
                  <Camera className="w-4 h-4" />
                  <span>التقاط بالكاميرا 📷</span>
                </button>
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="flex items-center gap-2 px-5 py-3 bg-blue-600 hover:bg-blue-700 text-white rounded-xl font-bold shadow-md transition cursor-pointer active:scale-95"
                >
                  <Upload className="w-4 h-4" />
                  <span>معرض الصور / الجهاز 📁</span>
                </button>
              </div>

              <div className="pt-3 border-t border-slate-200 max-w-md mx-auto">
                <label className="block text-[11px] font-bold text-slate-600 mb-1.5 text-right">
                  أو الصق رابط صورة مباشر (URL):
                </label>
                <div className="flex items-center gap-1.5">
                  <input
                    type="url"
                    value={urlInput}
                    onChange={(e) => setUrlInput(e.target.value)}
                    placeholder="https://example.com/image.png"
                    className="flex-1 bg-white border border-slate-300 rounded-lg px-2.5 py-1.5 text-xs focus:outline-none focus:border-emerald-500"
                    dir="ltr"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      if (urlInput.trim()) setImageSrc(urlInput.trim());
                    }}
                    disabled={!urlInput.trim()}
                    className="px-3 py-1.5 bg-slate-800 hover:bg-slate-900 disabled:opacity-40 text-white rounded-lg text-xs font-bold transition cursor-pointer"
                  >
                    معاينة
                  </button>
                </div>
              </div>

              <input
                ref={cameraInputRef}
                type="file"
                accept="image/*"
                capture="environment"
                className="hidden"
                onChange={handleFileSelect}
              />
              <input
                ref={fileInputRef}
                type="file"
                accept="image/*"
                className="hidden"
                onChange={handleFileSelect}
              />
            </div>
          ) : (
            <div className="space-y-4">
              {/* Preview Box with Quick Crop, Rotate, Flip Actions */}
              <div className="border border-slate-300 rounded-xl p-3 bg-slate-100 flex flex-col items-center justify-center relative min-h-[220px] gap-2">
                <div className="w-full flex items-center justify-between gap-2 pb-1 flex-wrap">
                  <div className="flex items-center gap-1.5 flex-wrap">
                    <button
                      type="button"
                      onClick={() => setIsCropOpen(true)}
                      className="flex items-center gap-1 bg-emerald-600 hover:bg-emerald-700 text-white px-2.5 py-1 rounded-lg text-[11px] font-bold shadow-xs transition cursor-pointer"
                      title="قص وتحديد أبعاد الصورة بدقة"
                    >
                      <Crop className="w-3.5 h-3.5" />
                      <span>قص الصورة</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setRotation((prev) => (prev + 90) % 360)}
                      className="flex items-center gap-1 bg-white hover:bg-blue-50 text-slate-700 border border-slate-300 px-2.5 py-1 rounded-lg text-[11px] font-bold transition cursor-pointer"
                      title="تدوير الصورة 90 درجة"
                    >
                      <RotateCw className="w-3.5 h-3.5 text-blue-600" />
                      <span>تدوير ({rotation}°)</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setFlipH(!flipH)}
                      className={`flex items-center gap-1 px-2 py-1 rounded-lg text-[11px] font-bold border transition cursor-pointer ${
                        flipH ? 'bg-blue-600 text-white border-blue-600' : 'bg-white text-slate-700 border-slate-300 hover:bg-blue-50'
                      }`}
                      title="عكس أفقي"
                    >
                      <FlipHorizontal className="w-3.5 h-3.5" />
                      <span>أفقي</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setFlipV(!flipV)}
                      className={`flex items-center gap-1 px-2 py-1 rounded-lg text-[11px] font-bold border transition cursor-pointer ${
                        flipV ? 'bg-blue-600 text-white border-blue-600' : 'bg-white text-slate-700 border-slate-300 hover:bg-blue-50'
                      }`}
                      title="عكس رأسي"
                    >
                      <FlipVertical className="w-3.5 h-3.5" />
                      <span>رأسي</span>
                    </button>
                    <button
                      type="button"
                      onClick={handleAutoEnhance}
                      className="flex items-center gap-1 bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-300 px-2 py-1 rounded-lg text-[11px] font-bold transition cursor-pointer"
                      title="التحسين التلقائي للإضاءة والتباين"
                    >
                      <Sparkles className="w-3.5 h-3.5 text-amber-600" />
                      <span>تلقائي ✨</span>
                    </button>
                    {wasCropped && (
                      <span className="bg-emerald-100 text-emerald-800 border border-emerald-300 px-2 py-0.5 rounded-full text-[10px] font-bold flex items-center gap-1">
                        <Check className="w-3 h-3" />
                        تم القص
                      </span>
                    )}
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      setImageSrc('');
                      setWasCropped(false);
                    }}
                    className="flex items-center gap-1 bg-rose-600 text-white px-2.5 py-1 rounded-lg text-[10.5px] font-bold shadow-xs hover:bg-rose-700 transition cursor-pointer"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    <span>تغيير الصورة</span>
                  </button>
                </div>

                <div className="flex-1 flex items-center justify-center w-full py-2">
                  <img
                    src={imageSrc}
                    alt="Preview"
                    onLoad={(e) => {
                      const el = e.currentTarget;
                      if (el.naturalWidth > 0 && el.naturalHeight > 0) {
                        const asp = el.naturalWidth / el.naturalHeight;
                        setNaturalAspect(asp);
                        if (imageWidthCm === 6.0) {
                          setImageHeightCm(Math.round((6.0 / asp) * 10) / 10);
                        }
                      }
                    }}
                    style={{
                      width: `${imageWidthCm}cm`,
                      height: `${imageHeightCm}cm`,
                      maxHeight: '190px',
                      objectFit: 'contain',
                      transform: `rotate(${rotation}deg) ${flipH ? 'scaleX(-1)' : ''} ${flipV ? 'scaleY(-1)' : ''}`,
                      filter: `brightness(${brightness}%) contrast(${contrast}%) saturate(${saturation}%) ${
                        imageEffect === 'grayscale'
                          ? 'grayscale(100%)'
                          : imageEffect === 'sepia'
                          ? 'sepia(80%)'
                          : ''
                      }`,
                      transition: 'all 0.2s',
                    }}
                    className="rounded shadow-md bg-white p-1"
                  />
                </div>
              </div>

              {/* 2. Dimensions & Aspect Ratio Lock */}
              <div className="space-y-2.5 bg-slate-50 p-3.5 rounded-xl border border-slate-200">
                <div className="flex items-center justify-between">
                  <span className="font-bold text-slate-800">أبعاد الصورة بالسنتيمتر (Dimensions):</span>
                  <button
                    type="button"
                    onClick={() => setAspectRatioLocked(!aspectRatioLocked)}
                    className={`flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-bold border transition cursor-pointer ${
                      aspectRatioLocked ? 'bg-emerald-50 text-emerald-800 border-emerald-300' : 'bg-slate-200 text-slate-700 border-slate-300'
                    }`}
                    title="قفل أو إلغاء قفل نسبة الأبعاد لمنع التشوه الهندسي"
                  >
                    {aspectRatioLocked ? <Lock className="w-3 h-3 text-emerald-600" /> : <Unlock className="w-3 h-3 text-slate-500" />}
                    <span>{aspectRatioLocked ? 'نسبة الأبعاد مقفلة 🔒' : 'أبعاد حرة'}</span>
                  </button>
                </div>

                <div className="grid grid-cols-2 gap-3">
                  <div className="space-y-1">
                    <label className="text-[11px] font-semibold text-slate-600">العرض (Width): {imageWidthCm} سم</label>
                    <input
                      type="range"
                      min="1.0"
                      max="22.0"
                      step="0.5"
                      value={imageWidthCm}
                      onChange={(e) => handleWidthChange(parseFloat(e.target.value))}
                      className="w-full accent-blue-600 h-2 bg-slate-200 rounded-lg cursor-pointer"
                    />
                  </div>
                  <div className="space-y-1">
                    <label className="text-[11px] font-semibold text-slate-600">الارتفاع (Height): {imageHeightCm} سم</label>
                    <input
                      type="range"
                      min="1.0"
                      max="25.0"
                      step="0.5"
                      value={imageHeightCm}
                      disabled={aspectRatioLocked}
                      onChange={(e) => {
                        const h = parseFloat(e.target.value);
                        setImageHeightCm(h);
                        if (aspectRatioLocked && naturalAspect > 0) {
                          setImageWidthCm(Math.round((h * naturalAspect) * 10) / 10);
                        }
                      }}
                      className="w-full accent-blue-600 h-2 bg-slate-200 rounded-lg cursor-pointer disabled:opacity-50"
                    />
                  </div>
                </div>
              </div>

              {/* 3. Sliders for Lighting, Contrast & Saturation */}
              <div className="bg-slate-50 p-3.5 rounded-xl border border-slate-200 space-y-3">
                <div className="flex items-center justify-between">
                  <span className="font-bold text-slate-800 flex items-center gap-1.5">
                    <Sliders className="w-3.5 h-3.5 text-blue-600" />
                    <span>تحسين الإضاءة والتدرج اللوني (Enhancement Sliders):</span>
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      setBrightness(100);
                      setContrast(100);
                      setSaturation(100);
                    }}
                    className="text-[10px] text-slate-500 underline hover:text-slate-800 cursor-pointer"
                  >
                    إعادة ضبط
                  </button>
                </div>

                <div className="grid grid-cols-3 gap-3">
                  <div className="space-y-1">
                    <div className="flex justify-between text-[11px]">
                      <span className="text-slate-600">السطوع:</span>
                      <span className="font-mono font-bold text-blue-700">{brightness}%</span>
                    </div>
                    <input
                      type="range"
                      min="50"
                      max="150"
                      value={brightness}
                      onChange={(e) => setBrightness(Number(e.target.value))}
                      className="w-full h-1.5 bg-slate-200 rounded-lg accent-blue-600 cursor-pointer"
                    />
                  </div>
                  <div className="space-y-1">
                    <div className="flex justify-between text-[11px]">
                      <span className="text-slate-600">التباين:</span>
                      <span className="font-mono font-bold text-blue-700">{contrast}%</span>
                    </div>
                    <input
                      type="range"
                      min="50"
                      max="150"
                      value={contrast}
                      onChange={(e) => setContrast(Number(e.target.value))}
                      className="w-full h-1.5 bg-slate-200 rounded-lg accent-blue-600 cursor-pointer"
                    />
                  </div>
                  <div className="space-y-1">
                    <div className="flex justify-between text-[11px]">
                      <span className="text-slate-600">التشبع:</span>
                      <span className="font-mono font-bold text-blue-700">{saturation}%</span>
                    </div>
                    <input
                      type="range"
                      min="0"
                      max="200"
                      value={saturation}
                      onChange={(e) => setSaturation(Number(e.target.value))}
                      className="w-full h-1.5 bg-slate-200 rounded-lg accent-blue-600 cursor-pointer"
                    />
                  </div>
                </div>
              </div>

              {/* 4. Positioning & Wrap (Word mode only) */}
              {mode === 'word' && (
                <div className="grid grid-cols-2 gap-3">
                  <div className="space-y-1">
                    <label className="font-bold text-slate-700 block">وضع التفاف النص (Text Wrap):</label>
                    <select
                      value={wrapMode}
                      onChange={(e) => setWrapMode(e.target.value as any)}
                      className="w-full bg-white border border-slate-300 rounded-lg p-2 font-medium"
                    >
                      <option value="inline">مضمن مع السطر (Inline)</option>
                      <option value="float-right">التفاف يمين النص (Float Right)</option>
                      <option value="float-left">التفاف يسار النص (Float Left)</option>
                      <option value="in-front">حرة أمام النص — قابلة للسحب</option>
                      <option value="behind">حرة خلف النص — علامة مائية</option>
                    </select>
                  </div>

                  <div className="space-y-1">
                    <label className="font-bold text-slate-700 block">محاذاة الصورة (Alignment):</label>
                    <div className="flex bg-slate-100 p-0.5 rounded-lg">
                      {(['right', 'center', 'left'] as const).map((pos) => (
                        <button
                          key={pos}
                          onClick={() => setAlignment(pos)}
                          className={`flex-1 py-1 rounded font-bold transition text-center cursor-pointer ${
                            alignment === pos ? 'bg-white text-blue-700 shadow-xs' : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          {pos === 'right' ? 'يمين' : pos === 'center' ? 'وسط' : 'يسار'}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>
              )}

              {/* 5. Frames & Filters */}
              <div className="grid grid-cols-2 gap-3">
                <div className="space-y-1">
                  <label className="font-bold text-slate-700 block">إطار الصورة (Frame):</label>
                  <select
                    value={frameStyle}
                    onChange={(e) => setFrameStyle(e.target.value)}
                    className="w-full bg-white border border-slate-300 rounded-lg p-2 font-medium"
                  >
                    <option value="none">بدون إطار</option>
                    <option value="classic">إطار كلاسيكي أزرق</option>
                    <option value="gold">إطار ذهبي فاخر 👑</option>
                    <option value="rounded">حواف دائرية أنيقة</option>
                    <option value="shadow">إطار مع ظل بارز 3D</option>
                  </select>
                </div>

                <div className="space-y-1">
                  <label className="font-bold text-slate-700 block">تأثيرات لونية (Filters):</label>
                  <select
                    value={imageEffect}
                    onChange={(e) => setImageEffect(e.target.value)}
                    className="w-full bg-white border border-slate-300 rounded-lg p-2 font-medium"
                  >
                    <option value="none">طبيعي (Normal)</option>
                    <option value="grayscale">أسود وأبيض (Grayscale)</option>
                    <option value="sepia">بني دافئ (Sepia)</option>
                  </select>
                </div>
              </div>

            </div>
          )}

        </div>

        {/* Footer */}
        <div className="flex items-center justify-end gap-2 px-5 py-3 bg-slate-100 border-t border-slate-200">
          <button
            onClick={onClose}
            className="px-4 py-2 rounded-xl text-slate-700 hover:bg-slate-200 font-bold transition text-xs cursor-pointer"
          >
            إلغاء
          </button>
          {imageSrc && (
            <button
              onClick={handleInsert}
              className="px-5 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-xl font-bold shadow-md transition text-xs flex items-center gap-1.5 cursor-pointer"
            >
              <Check className="w-4 h-4" />
              <span>{mode === 'excel' ? 'إدراج الصورة في الجدول' : 'إدراج الصورة في المستند'}</span>
            </button>
          )}
        </div>

      </div>

      {/* Integrated Interactive Image Crop Modal */}
      {imageSrc && (
        <ImageCropModal
          isOpen={isCropOpen}
          onClose={() => setIsCropOpen(false)}
          imageSrc={imageSrc}
          onApplyCrop={(croppedUrl) => {
            setImageSrc(croppedUrl);
            setWasCropped(true);
            setRotation(0);
            setFlipH(false);
            setFlipV(false);
          }}
        />
      )}
    </div>
  );
};

interface ImageCropModalProps {
  isOpen: boolean;
  onClose: () => void;
  imageSrc: string;
  onApplyCrop: (croppedDataUrl: string) => void;
}

type AspectRatioPreset = 'free' | '1:1' | '16:9' | '4:3' | '3:4' | '3:1';

export const ImageCropModal: React.FC<ImageCropModalProps> = ({
  isOpen,
  onClose,
  imageSrc,
  onApplyCrop,
}) => {
  const [aspectPreset, setAspectPreset] = useState<AspectRatioPreset>('free');
  const [cropTop, setCropTop] = useState(0);       // percent 0-100
  const [cropBottom, setCropBottom] = useState(0); // percent 0-100
  const [cropLeft, setCropLeft] = useState(0);     // percent 0-100
  const [cropRight, setCropRight] = useState(0);   // percent 0-100
  const [naturalSize, setNaturalSize] = useState<{ width: number; height: number }>({ width: 0, height: 0 });
  const [isProcessing, setIsProcessing] = useState(false);

  const imgRef = useRef<HTMLImageElement>(null);
  const previewCanvasRef = useRef<HTMLCanvasElement>(null);
  const containerRef = useRef<HTMLDivElement>(null);
  const cropDragRef = useRef<{
    handle: 'move' | 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'w' | 'e';
    startX: number;
    startY: number;
    startTop: number;
    startBottom: number;
    startLeft: number;
    startRight: number;
    rect: DOMRect;
  } | null>(null);

  const startCropDrag = (
    handle: 'move' | 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'w' | 'e',
    e: React.PointerEvent
  ) => {
    e.preventDefault();
    e.stopPropagation();
    const boxEl = imgRef.current;
    if (!boxEl) return;
    const rect = boxEl.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    cropDragRef.current = {
      handle,
      startX: e.clientX,
      startY: e.clientY,
      startTop: cropTop,
      startBottom: cropBottom,
      startLeft: cropLeft,
      startRight: cropRight,
      rect,
    };
    setAspectPreset('free');
  };

  useEffect(() => {
    const onPointerMove = (e: PointerEvent) => {
      const drag = cropDragRef.current;
      if (!drag) return;
      const dxPct = ((e.clientX - drag.startX) / drag.rect.width) * 100;
      const dyPct = ((e.clientY - drag.startY) / drag.rect.height) * 100;
      const minGap = 8;

      if (drag.handle === 'move') {
        const curW = 100 - drag.startLeft - drag.startRight;
        const curH = 100 - drag.startTop - drag.startBottom;
        const nextLeft = Math.max(0, Math.min(100 - curW, drag.startLeft + dxPct));
        const nextRight = Math.max(0, 100 - curW - nextLeft);
        const nextTop = Math.max(0, Math.min(100 - curH, drag.startTop + dyPct));
        const nextBottom = Math.max(0, 100 - curH - nextTop);
        setCropLeft(Math.round(nextLeft * 10) / 10);
        setCropRight(Math.round(nextRight * 10) / 10);
        setCropTop(Math.round(nextTop * 10) / 10);
        setCropBottom(Math.round(nextBottom * 10) / 10);
        return;
      }

      if (drag.handle.includes('n')) {
        const nextTop = Math.max(0, Math.min(100 - drag.startBottom - minGap, drag.startTop + dyPct));
        setCropTop(Math.round(nextTop * 10) / 10);
      }
      if (drag.handle.includes('s')) {
        const nextBottom = Math.max(0, Math.min(100 - drag.startTop - minGap, drag.startBottom - dyPct));
        setCropBottom(Math.round(nextBottom * 10) / 10);
      }
      if (drag.handle.includes('w')) {
        const nextLeft = Math.max(0, Math.min(100 - drag.startRight - minGap, drag.startLeft + dxPct));
        setCropLeft(Math.round(nextLeft * 10) / 10);
      }
      if (drag.handle.includes('e')) {
        const nextRight = Math.max(0, Math.min(100 - drag.startLeft - minGap, drag.startRight - dxPct));
        setCropRight(Math.round(nextRight * 10) / 10);
      }
    };

    const onPointerUp = () => {
      cropDragRef.current = null;
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
    };
  }, []);

  // Load natural dimensions
  useEffect(() => {
    if (!imageSrc) return;
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.src = imageSrc;
    img.onload = () => {
      setNaturalSize({ width: img.naturalWidth, height: img.naturalHeight });
      setCropTop(0);
      setCropBottom(0);
      setCropLeft(0);
      setCropRight(0);
      setAspectPreset('free');
    };
  }, [imageSrc, isOpen]);

  // Apply preset ratios
  const applyPresetRatio = (preset: AspectRatioPreset) => {
    setAspectPreset(preset);
    if (!naturalSize.width || !naturalSize.height) return;

    if (preset === 'free') {
      setCropTop(0);
      setCropBottom(0);
      setCropLeft(0);
      setCropRight(0);
      return;
    }

    let targetRatio = 1;
    switch (preset) {
      case '1:1': targetRatio = 1; break;
      case '16:9': targetRatio = 16 / 9; break;
      case '4:3': targetRatio = 4 / 3; break;
      case '3:4': targetRatio = 3 / 4; break;
      case '3:1': targetRatio = 3 / 1; break;
    }

    const currentRatio = naturalSize.width / naturalSize.height;

    if (currentRatio > targetRatio) {
      const idealWidth = naturalSize.height * targetRatio;
      const cropWidthPercent = ((naturalSize.width - idealWidth) / naturalSize.width) * 100;
      const halfCrop = Math.max(0, Math.round((cropWidthPercent / 2) * 10) / 10);
      setCropLeft(halfCrop);
      setCropRight(halfCrop);
      setCropTop(0);
      setCropBottom(0);
    } else {
      const idealHeight = naturalSize.width / targetRatio;
      const cropHeightPercent = ((naturalSize.height - idealHeight) / naturalSize.height) * 100;
      const halfCrop = Math.max(0, Math.round((cropHeightPercent / 2) * 10) / 10);
      setCropTop(halfCrop);
      setCropBottom(halfCrop);
      setCropLeft(0);
      setCropRight(0);
    }
  };

  const handleExecuteCrop = () => {
    if (!naturalSize.width || !naturalSize.height) return;
    setIsProcessing(true);

    try {
      const img = new Image();
      img.crossOrigin = 'anonymous';
      img.src = imageSrc;
      img.onload = () => {
        const srcW = naturalSize.width;
        const srcH = naturalSize.height;

        const sx = (cropLeft / 100) * srcW;
        const sy = (cropTop / 100) * srcH;
        const sw = Math.max(1, srcW - sx - ((cropRight / 100) * srcW));
        const sh = Math.max(1, srcH - sy - ((cropBottom / 100) * srcH));

        const canvas = document.createElement('canvas');
        canvas.width = Math.round(sw);
        canvas.height = Math.round(sh);

        const ctx = canvas.getContext('2d');
        if (!ctx) return;

        ctx.imageSmoothingEnabled = true;
        ctx.imageSmoothingQuality = 'high';

        ctx.drawImage(img, sx, sy, sw, sh, 0, 0, canvas.width, canvas.height);

        const croppedDataUrl = canvas.toDataURL('image/png', 0.95);
        onApplyCrop(croppedDataUrl);
        setIsProcessing(false);
        onClose();
      };
    } catch (err) {
      console.error('Error cropping image:', err);
      setIsProcessing(false);
    }
  };

  const handleReset = () => {
    setCropTop(0);
    setCropBottom(0);
    setCropLeft(0);
    setCropRight(0);
    setAspectPreset('free');
  };

  if (!isOpen) return null;

  const croppedPixelW = Math.max(1, Math.round(naturalSize.width * (1 - (cropLeft + cropRight) / 100)));
  const croppedPixelH = Math.max(1, Math.round(naturalSize.height * (1 - (cropTop + cropBottom) / 100)));

  return (
    <div className="fixed inset-0 z-[250] bg-slate-900/85 backdrop-blur-xs flex items-center justify-center p-3 md:p-6 no-print animate-in fade-in duration-150">
      <div 
        className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-4xl flex flex-col max-h-[92vh] overflow-hidden text-right select-none"
        dir="rtl"
      >
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 bg-slate-50/80">
          <div className="flex items-center gap-2">
            <div className="w-8 h-8 rounded-lg bg-emerald-100 text-emerald-700 flex items-center justify-center font-bold">
              <Crop className="w-4 h-4" />
            </div>
            <div>
              <h3 className="font-bold text-slate-800 text-sm">أداة قص وتحديد الصورة (Image Crop Tool)</h3>
              <p className="text-[11px] text-slate-500">
                حدد الجزء المطلوب قصه بدقة عبر سحب الحدود أو اختيار النسبة
              </p>
            </div>
          </div>

          <button
            onClick={onClose}
            className="w-8 h-8 rounded-lg hover:bg-slate-200 text-slate-500 flex items-center justify-center transition cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body Workspace */}
        <div className="flex-1 overflow-y-auto p-4 md:p-6 grid grid-cols-1 lg:grid-cols-12 gap-5">
          {/* Left / Center: Interactive Preview Canvas with Crop Overlay */}
          <div className="lg:col-span-8 flex flex-col items-center justify-center bg-slate-900 rounded-xl p-4 relative min-h-[320px] overflow-hidden border border-slate-800">
            <div className="relative flex items-center justify-center max-w-full max-h-[420px]" ref={containerRef}>
              <div className="relative inline-block overflow-hidden shadow-2xl rounded-sm touch-none">
                <img
                  ref={imgRef}
                  src={imageSrc}
                  alt="Original"
                  className="max-h-[380px] max-w-full block object-contain opacity-35 select-none pointer-events-none"
                />

                <div 
                  onPointerDown={(e) => startCropDrag('move', e)}
                  className="absolute border-2 border-emerald-400 cursor-move touch-none"
                  style={{
                    top: `${cropTop}%`,
                    bottom: `${cropBottom}%`,
                    left: `${cropLeft}%`,
                    right: `${cropRight}%`,
                    boxShadow: '0 0 0 9999px rgba(0, 0, 0, 0.65)',
                  }}
                >
                  <div className="w-full h-full relative">
                    <div className="absolute left-1/3 top-0 bottom-0 w-px bg-white/45 pointer-events-none" />
                    <div className="absolute right-1/3 top-0 bottom-0 w-px bg-white/45 pointer-events-none" />
                    <div className="absolute top-1/3 left-0 right-0 h-px bg-white/45 pointer-events-none" />
                    <div className="absolute bottom-1/3 left-0 right-0 h-px bg-white/45 pointer-events-none" />

                    <div
                      onPointerDown={(e) => startCropDrag('nw', e)}
                      className="absolute -top-2 -left-2 w-4 h-4 bg-emerald-500 border-2 border-white rounded-full shadow cursor-nwse-resize z-20"
                    />
                    <div
                      onPointerDown={(e) => startCropDrag('ne', e)}
                      className="absolute -top-2 -right-2 w-4 h-4 bg-emerald-500 border-2 border-white rounded-full shadow cursor-nesw-resize z-20"
                    />
                    <div
                      onPointerDown={(e) => startCropDrag('sw', e)}
                      className="absolute -bottom-2 -left-2 w-4 h-4 bg-emerald-500 border-2 border-white rounded-full shadow cursor-nesw-resize z-20"
                    />
                    <div
                      onPointerDown={(e) => startCropDrag('se', e)}
                      className="absolute -bottom-2 -right-2 w-4 h-4 bg-emerald-500 border-2 border-white rounded-full shadow cursor-nwse-resize z-20"
                    />
                  </div>
                </div>
              </div>
            </div>

            <div className="mt-3 flex items-center gap-3 text-xs text-slate-300 font-mono bg-slate-800/90 px-3 py-1.5 rounded-full border border-slate-700">
              <span>الأبعاد المقصوصة:</span>
              <span className="font-bold text-emerald-400">{croppedPixelW} × {croppedPixelH} px</span>
              <span className="text-slate-500">|</span>
              <span>الأصل: {naturalSize.width} × {naturalSize.height} px</span>
            </div>
          </div>

          {/* Right Controls Panel */}
          <div className="lg:col-span-4 flex flex-col justify-between space-y-4">
            <div className="space-y-2">
              <label className="font-bold text-xs text-slate-800 flex items-center gap-1.5">
                <Maximize2 className="w-3.5 h-3.5 text-emerald-600" />
                <span>نسب الأبعاد الجاهزة (Aspect Ratios):</span>
              </label>
              <div className="grid grid-cols-3 gap-1.5">
                {[
                  { id: 'free', label: 'حر (Custom)', icon: <Crop className="w-3 h-3" /> },
                  { id: '1:1', label: 'مربع 1:1', icon: <Square className="w-3 h-3" /> },
                  { id: '16:9', label: 'عريض 16:9', icon: <Monitor className="w-3 h-3" /> },
                  { id: '4:3', label: 'شائع 4:3', icon: <Maximize2 className="w-3 h-3" /> },
                  { id: '3:4', label: 'طولي 3:4', icon: <Smartphone className="w-3 h-3" /> },
                  { id: '3:1', label: 'بانوراما 3:1', icon: <Maximize2 className="w-3 h-3" /> },
                ].map((item) => (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => applyPresetRatio(item.id as AspectRatioPreset)}
                    className={`flex items-center justify-center gap-1 py-1.5 px-2 rounded-lg text-xs font-bold border transition cursor-pointer ${
                      aspectPreset === item.id
                        ? 'bg-emerald-600 text-white border-emerald-600 shadow-2xs'
                        : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                    }`}
                  >
                    {item.icon}
                    <span>{item.label}</span>
                  </button>
                ))}
              </div>
            </div>

            <div className="bg-slate-50 p-3 rounded-xl border border-slate-200 space-y-2.5">
              <div className="flex items-center justify-between">
                <label className="font-bold text-xs text-slate-800 flex items-center gap-1">
                  <Sliders className="w-3.5 h-3.5 text-emerald-600" />
                  <span>ضبط حواف القص بالنسبة المئوية (%):</span>
                </label>
                <button
                  type="button"
                  onClick={handleReset}
                  className="text-[10px] text-slate-500 hover:text-slate-800 flex items-center gap-0.5 underline font-medium cursor-pointer"
                >
                  <RefreshCw className="w-2.5 h-2.5" />
                  <span>إعادة ضبط</span>
                </button>
              </div>

              <div className="space-y-1">
                <div className="flex justify-between text-[11px]">
                  <span className="text-slate-600">قص من الأعلى (Top):</span>
                  <span className="font-mono font-bold text-emerald-700">{cropTop}%</span>
                </div>
                <input
                  type="range"
                  min="0"
                  max="45"
                  value={cropTop}
                  onChange={(e) => {
                    setCropTop(Number(e.target.value));
                    setAspectPreset('free');
                  }}
                  className="w-full h-1.5 bg-slate-200 rounded-lg appearance-none cursor-pointer accent-emerald-600"
                />
              </div>

              <div className="space-y-1">
                <div className="flex justify-between text-[11px]">
                  <span className="text-slate-600">قص من الأسفل (Bottom):</span>
                  <span className="font-mono font-bold text-emerald-700">{cropBottom}%</span>
                </div>
                <input
                  type="range"
                  min="0"
                  max="45"
                  value={cropBottom}
                  onChange={(e) => {
                    setCropBottom(Number(e.target.value));
                    setAspectPreset('free');
                  }}
                  className="w-full h-1.5 bg-slate-200 rounded-lg appearance-none cursor-pointer accent-emerald-600"
                />
              </div>

              <div className="space-y-1">
                <div className="flex justify-between text-[11px]">
                  <span className="text-slate-600">قص من اليمين (Right):</span>
                  <span className="font-mono font-bold text-emerald-700">{cropRight}%</span>
                </div>
                <input
                  type="range"
                  min="0"
                  max="45"
                  value={cropRight}
                  onChange={(e) => {
                    setCropRight(Number(e.target.value));
                    setAspectPreset('free');
                  }}
                  className="w-full h-1.5 bg-slate-200 rounded-lg appearance-none cursor-pointer accent-emerald-600"
                />
              </div>

              <div className="space-y-1">
                <div className="flex justify-between text-[11px]">
                  <span className="text-slate-600">قص من اليسار (Left):</span>
                  <span className="font-mono font-bold text-emerald-700">{cropLeft}%</span>
                </div>
                <input
                  type="range"
                  min="0"
                  max="45"
                  value={cropLeft}
                  onChange={(e) => {
                    setCropLeft(Number(e.target.value));
                    setAspectPreset('free');
                  }}
                  className="w-full h-1.5 bg-slate-200 rounded-lg appearance-none cursor-pointer accent-emerald-600"
                />
              </div>
            </div>

            <canvas ref={previewCanvasRef} className="hidden" />

            <div className="pt-2 flex items-center gap-2">
              <button
                type="button"
                onClick={handleExecuteCrop}
                disabled={isProcessing}
                className="flex-1 flex items-center justify-center gap-1.5 py-2 px-4 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl font-bold text-xs shadow-md transition disabled:opacity-50 cursor-pointer"
              >
                <Check className="w-4 h-4" />
                <span>{isProcessing ? 'جاري القص...' : 'تطبيق القص وحفظ النتيجة'}</span>
              </button>

              <button
                type="button"
                onClick={onClose}
                className="py-2 px-4 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl font-bold text-xs transition cursor-pointer"
              >
                إلغاء
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default ImageInsertModal;

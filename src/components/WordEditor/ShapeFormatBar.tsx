import React, { useState } from 'react';
import {
  PaintBucket,
  PenTool,
  WrapText,
  Layers,
  Trash2,
  RotateCw,
  Type,
  AlignRight,
  AlignCenter,
  AlignLeft,
  Move,
  ArrowUp,
  ArrowDown,
  X,
  ImagePlus,
  Upload,
  RotateCcw,
} from 'lucide-react';
import {
  ActiveShapeFormatState,
  ShapeImageFit,
  ShapeImageLayerOrder,
  ShapeImageMaskMode,
  ShapeStrokeDash,
  ShapeWrapMode,
  readImageFileForShape,
} from '../../utils/shapeCatalog';

interface ShapeFormatBarProps {
  shapeState: ActiveShapeFormatState;
  topPx: number;
  leftPx: number;
  workspaceWidthPx: number;
  onUpdateShape: (patch: Partial<ActiveShapeFormatState>) => void;
  onEditText: () => void;
  onDeleteShape: () => void;
  onCloseSelection: () => void;
  onStartMoveDrag: (e: React.PointerEvent) => void;
}

const FILL_SWATCHES = [
  { color: 'transparent', label: 'بدون تعبئة' },
  { color: '#ffffff', label: 'أبيض' },
  { color: '#eff6ff', label: 'أزرق فاتح' },
  { color: '#f0fdf4', label: 'أخضر فاتح' },
  { color: '#fef3c7', label: 'ذهبي فاتح' },
  { color: '#fef2f2', label: 'وردي فاتح' },
  { color: '#f5f3ff', label: 'بنفسجي فاتح' },
  { color: '#f1f5f9', label: 'رمادي ناعم' },
  { color: '#1e3a8a', label: 'أزرق رسمي' },
  { color: '#047857', label: 'أخضر زمردي' },
  { color: '#b45309', label: 'ذهبي تراثي' },
  { color: '#0f172a', label: 'داكن' },
];

const STROKE_SWATCHES = [
  '#2563eb',
  '#0f766e',
  '#b45309',
  '#dc2626',
  '#7c3aed',
  '#334155',
  '#0f172a',
  '#64748b',
];

export const ShapeFormatBar: React.FC<ShapeFormatBarProps> = ({
  shapeState,
  topPx,
  leftPx,
  workspaceWidthPx,
  onUpdateShape,
  onEditText,
  onDeleteShape,
  onCloseSelection,
  onStartMoveDrag,
}) => {
  const [openSection, setOpenSection] = useState<'fill' | 'outline' | 'image' | 'wrap' | 'layers' | null>(null);
  const [imageLoadError, setImageLoadError] = useState<string | null>(null);

  const handleAttachShapeImage = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setImageLoadError(null);
    try {
      const dataUrl = await readImageFileForShape(file, 1200);
      if (dataUrl) {
        onUpdateShape({ imageSrc: dataUrl });
      }
    } catch {
      setImageLoadError('تعذر تحميل الصورة المختارة، جرّب صورة أخرى');
    }
  };

  const clampedLeft = Math.max(8, Math.min(Math.max(8, workspaceWidthPx - 440), leftPx));
  const preferredTop = topPx > 58 ? topPx - 46 : topPx + shapeState.heightPx + 12;

  return (
    <div
      data-shape-toolbar="true"
      dir="rtl"
      onMouseDown={(e) => {
        const target = e.target as HTMLElement;
        if (!target.closest('input, select')) {
          e.preventDefault();
        }
        e.stopPropagation();
      }}
      onPointerDown={(e) => e.stopPropagation()}
      style={{
        top: `${Math.max(8, preferredTop)}px`,
        left: `${clampedLeft}px`,
      }}
      className="no-print pointer-events-auto absolute z-50 flex flex-col gap-1.5 items-start max-w-[95vw]"
    >
      {/* Compact Primary Shape Format Bar */}
      <div className="flex flex-wrap items-center gap-1 px-2 py-1 bg-white/96 backdrop-blur-md border border-indigo-200 rounded-xl shadow-[0_10px_28px_-4px_rgba(15,23,42,0.2)] text-[11px] font-semibold text-slate-800">
        {/* Move Grip */}
        <button
          type="button"
          onPointerDown={onStartMoveDrag}
          className="flex items-center gap-1 px-2 h-7 rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-800 border border-indigo-200 cursor-grab active:cursor-grabbing touch-none"
          title="اسحب لتحريك الشكل"
        >
          <Move className="w-3.5 h-3.5" />
          <span className="hidden sm:inline">تحريك</span>
        </button>

        {/* Fill */}
        <button
          type="button"
          onClick={() => setOpenSection((prev) => (prev === 'fill' ? null : 'fill'))}
          className={`flex items-center gap-1 px-2 h-7 rounded-lg border cursor-pointer transition ${
            openSection === 'fill'
              ? 'bg-amber-50 border-amber-400 text-amber-950 font-bold'
              : 'bg-slate-50 hover:bg-sky-50 border-slate-200'
          }`}
          title="لون التعبئة والشفافية"
        >
          <PaintBucket className="w-3.5 h-3.5 text-sky-700" />
          <span
            className="w-3 h-3 rounded-xs border border-slate-400 shrink-0"
            style={{
              backgroundColor: shapeState.fill === 'transparent' ? '#ffffff' : shapeState.fill,
              backgroundImage:
                shapeState.fill === 'transparent'
                  ? 'linear-gradient(135deg, transparent 42%, #ef4444 45%, #ef4444 55%, transparent 58%)'
                  : undefined,
            }}
          />
          <span>تعبئة</span>
        </button>

        {/* Outline */}
        <button
          type="button"
          onClick={() => setOpenSection((prev) => (prev === 'outline' ? null : 'outline'))}
          className={`flex items-center gap-1 px-2 h-7 rounded-lg border cursor-pointer transition ${
            openSection === 'outline'
              ? 'bg-amber-50 border-amber-400 text-amber-950 font-bold'
              : 'bg-slate-50 hover:bg-sky-50 border-slate-200'
          }`}
          title="لون الحدود وسمكها ونمطها"
        >
          <PenTool className="w-3.5 h-3.5 text-indigo-700" />
          <span
            className="w-3 h-3 rounded-xs border-2 shrink-0"
            style={{ borderColor: shapeState.strokeDash === 'none' ? '#cbd5e1' : shapeState.stroke }}
          />
          <span>الحدود</span>
        </button>

        {/* Attach / Composite Image inside Shape */}
        <button
          type="button"
          onClick={() => {
            setImageLoadError(null);
            setOpenSection((prev) => (prev === 'image' ? null : 'image'));
          }}
          className={`flex items-center gap-1 px-2 h-7 rounded-lg border cursor-pointer transition ${
            openSection === 'image'
              ? 'bg-amber-50 border-amber-400 text-amber-950 font-bold'
              : shapeState.imageSrc
              ? 'bg-emerald-50 hover:bg-emerald-100 border-emerald-300 text-emerald-900 font-bold'
              : 'bg-slate-50 hover:bg-sky-50 border-slate-200'
          }`}
          title="إدراج صورة داخل الشكل / تركيب صورة على خلفية أو إطار"
        >
          <ImagePlus className="w-3.5 h-3.5 text-emerald-700" />
          <span>{shapeState.imageSrc ? 'صورة مرفقة' : 'تركيب صورة'}</span>
        </button>

        {/* Wrap Text */}
        <button
          type="button"
          onClick={() => setOpenSection((prev) => (prev === 'wrap' ? null : 'wrap'))}
          className={`flex items-center gap-1 px-2 h-7 rounded-lg border cursor-pointer transition ${
            openSection === 'wrap'
              ? 'bg-amber-50 border-amber-400 text-amber-950 font-bold'
              : 'bg-slate-50 hover:bg-sky-50 border-slate-200'
          }`}
          title="التفاف النص والموضع"
        >
          <WrapText className="w-3.5 h-3.5 text-emerald-700" />
          <span>التفاف</span>
        </button>

        {/* Layers */}
        <button
          type="button"
          onClick={() => setOpenSection((prev) => (prev === 'layers' ? null : 'layers'))}
          className={`flex items-center gap-1 px-2 h-7 rounded-lg border cursor-pointer transition ${
            openSection === 'layers'
              ? 'bg-amber-50 border-amber-400 text-amber-950 font-bold'
              : 'bg-slate-50 hover:bg-sky-50 border-slate-200'
          }`}
          title="ترتيب الطبقات (إحضار للأمام / نقل للخلف)"
        >
          <Layers className="w-3.5 h-3.5 text-purple-700" />
          <span>الترتيب</span>
        </button>

        {/* RTL Text Controls */}
        {shapeState.supportsText && (
          <>
            <button
              type="button"
              onClick={onEditText}
              className="flex items-center gap-1 px-2 h-7 rounded-lg bg-slate-50 hover:bg-sky-50 border border-slate-200 cursor-pointer"
              title="الكتابة داخل الشكل (RTL)"
            >
              <Type className="w-3.5 h-3.5 text-slate-700" />
              <span>نص</span>
            </button>
            <label
              className="flex items-center justify-center w-7 h-7 rounded-lg bg-slate-50 hover:bg-sky-50 border border-slate-200 cursor-pointer"
              title="لون النص داخل الشكل"
            >
              <span
                className="text-[11px] font-black underline decoration-2"
                style={{ color: shapeState.textColor, textDecorationColor: shapeState.textColor }}
              >
                أ
              </span>
              <input
                type="color"
                value={shapeState.textColor.startsWith('#') ? shapeState.textColor : '#0f172a'}
                onChange={(e) => onUpdateShape({ textColor: e.target.value })}
                className="sr-only"
              />
            </label>
            <div className="flex items-center border border-slate-200 rounded-lg overflow-hidden bg-slate-50">
              <button
                type="button"
                onClick={() => onUpdateShape({ textAlign: 'right' })}
                className={`p-1.5 cursor-pointer ${shapeState.textAlign === 'right' ? 'bg-indigo-600 text-white' : 'hover:bg-sky-50 text-slate-700'}`}
                title="محاذاة لليمين (RTL)"
              >
                <AlignRight className="w-3 h-3" />
              </button>
              <button
                type="button"
                onClick={() => onUpdateShape({ textAlign: 'center' })}
                className={`p-1.5 cursor-pointer ${shapeState.textAlign === 'center' ? 'bg-indigo-600 text-white' : 'hover:bg-sky-50 text-slate-700'}`}
                title="توسيط"
              >
                <AlignCenter className="w-3 h-3" />
              </button>
              <button
                type="button"
                onClick={() => onUpdateShape({ textAlign: 'left' })}
                className={`p-1.5 cursor-pointer ${shapeState.textAlign === 'left' ? 'bg-indigo-600 text-white' : 'hover:bg-sky-50 text-slate-700'}`}
                title="محاذاة لليسار"
              >
                <AlignLeft className="w-3 h-3" />
              </button>
            </div>
          </>
        )}

        {/* Quick Rotate */}
        <button
          type="button"
          onClick={() => onUpdateShape({ rotationDeg: (shapeState.rotationDeg + 45) % 360 })}
          className="flex items-center gap-0.5 px-1.5 h-7 rounded-lg bg-slate-50 hover:bg-sky-50 border border-slate-200 cursor-pointer"
          title={`تدوير 45° (الحالي: ${shapeState.rotationDeg}°)`}
        >
          <RotateCw className="w-3.5 h-3.5 text-slate-700" />
          <span className="text-[10px] font-mono tabular-nums">{shapeState.rotationDeg}°</span>
        </button>

        {/* Delete */}
        <button
          type="button"
          onClick={onDeleteShape}
          className="flex items-center gap-1 px-2 h-7 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 cursor-pointer"
          title="حذف الشكل"
        >
          <Trash2 className="w-3.5 h-3.5" />
          <span>حذف</span>
        </button>

        <button
          type="button"
          onClick={onCloseSelection}
          className="p-1 rounded-md text-slate-400 hover:text-slate-700 hover:bg-slate-100 cursor-pointer"
          title="إلغاء تحديد الشكل"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      {/* Expandable Detail Sub-Panels */}
      {openSection === 'fill' && (
        <div className="bg-white/98 backdrop-blur-md border border-sky-200 rounded-xl shadow-xl p-2.5 w-72 space-y-2.5 text-xs">
          <div className="font-bold text-slate-800 flex items-center justify-between">
            <span>تعبئة الشكل والشفافية</span>
            <span className="text-[10.5px] font-mono text-indigo-700">{shapeState.opacity}%</span>
          </div>
          <div className="grid grid-cols-6 gap-1.5">
            {FILL_SWATCHES.map((sw) => (
              <button
                key={sw.color}
                type="button"
                onClick={() => onUpdateShape({ fill: sw.color })}
                title={sw.label}
                className={`h-7 rounded-md border cursor-pointer transition ${
                  shapeState.fill === sw.color ? 'ring-2 ring-indigo-600 border-indigo-600' : 'border-slate-300'
                }`}
                style={{
                  backgroundColor: sw.color === 'transparent' ? '#ffffff' : sw.color,
                  backgroundImage:
                    sw.color === 'transparent'
                      ? 'linear-gradient(135deg, transparent 42%, #ef4444 45%, #ef4444 55%, transparent 58%)'
                      : undefined,
                }}
              />
            ))}
          </div>
          <div className="flex items-center justify-between gap-2 pt-1 border-t border-slate-100">
            <label className="flex items-center gap-1.5 text-[11px] font-semibold text-slate-700 cursor-pointer">
              <span>لون مخصص:</span>
              <input
                type="color"
                value={shapeState.fill.startsWith('#') ? shapeState.fill : '#eff6ff'}
                onChange={(e) => onUpdateShape({ fill: e.target.value })}
                className="w-7 h-6 rounded border border-slate-300 cursor-pointer"
              />
            </label>
            <button
              type="button"
              onClick={() => onUpdateShape({ fill: 'transparent' })}
              className="px-2 py-1 rounded bg-slate-100 hover:bg-slate-200 text-[10.5px] font-bold text-slate-700 cursor-pointer"
            >
              بلا تعبئة
            </button>
          </div>
          <div className="space-y-1">
            <div className="flex justify-between text-[11px] text-slate-600 font-semibold">
              <span>مستوى الشفافية / العتامة</span>
              <span>{shapeState.opacity}%</span>
            </div>
            <input
              type="range"
              min={0}
              max={100}
              step={5}
              value={shapeState.opacity}
              onChange={(e) => onUpdateShape({ opacity: Number(e.target.value) })}
              className="w-full accent-indigo-600 cursor-pointer"
            />
          </div>
        </div>
      )}

      {openSection === 'outline' && (
        <div className="bg-white/98 backdrop-blur-md border border-sky-200 rounded-xl shadow-xl p-2.5 w-72 space-y-2.5 text-xs">
          <div className="font-bold text-slate-800">حدود الشكل (اللون، السماكة، النمط)</div>
          <div className="flex flex-wrap items-center gap-1.5">
            {STROKE_SWATCHES.map((c) => (
              <button
                key={c}
                type="button"
                onClick={() =>
                  onUpdateShape({
                    stroke: c,
                    strokeDash: shapeState.strokeDash === 'none' ? 'solid' : shapeState.strokeDash,
                    strokeWidth: shapeState.strokeWidth <= 0 ? 2 : shapeState.strokeWidth,
                  })
                }
                className={`w-6 h-6 rounded-md border cursor-pointer ${
                  shapeState.stroke === c ? 'ring-2 ring-indigo-600 border-white' : 'border-slate-300'
                }`}
                style={{ backgroundColor: c }}
              />
            ))}
            <input
              type="color"
              value={shapeState.stroke.startsWith('#') ? shapeState.stroke : '#2563eb'}
              onChange={(e) =>
                onUpdateShape({
                  stroke: e.target.value,
                  strokeDash: shapeState.strokeDash === 'none' ? 'solid' : shapeState.strokeDash,
                })
              }
              className="w-7 h-6 rounded border border-slate-300 cursor-pointer"
              title="لون حدود مخصص"
            />
          </div>

          <div className="space-y-1">
            <div className="text-[11px] font-semibold text-slate-600">سماكة الحد:</div>
            <div className="grid grid-cols-5 gap-1">
              {[0, 1, 2, 3, 5].map((w) => (
                <button
                  key={w}
                  type="button"
                  onClick={() =>
                    onUpdateShape({
                      strokeWidth: w,
                      strokeDash: w === 0 ? 'none' : shapeState.strokeDash === 'none' ? 'solid' : shapeState.strokeDash,
                    })
                  }
                  className={`py-1 rounded border text-[10.5px] font-bold cursor-pointer ${
                    shapeState.strokeWidth === w
                      ? 'bg-indigo-600 text-white border-indigo-600'
                      : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-sky-50'
                  }`}
                >
                  {w === 0 ? 'بلا' : `${w}px`}
                </button>
              ))}
            </div>
          </div>

          <div className="space-y-1">
            <div className="text-[11px] font-semibold text-slate-600">نمط الخط:</div>
            <div className="grid grid-cols-4 gap-1">
              {(
                [
                  { id: 'solid', label: 'متصل' },
                  { id: 'dashed', label: 'متقطع' },
                  { id: 'dotted', label: 'منقط' },
                  { id: 'none', label: 'بدون' },
                ] as Array<{ id: ShapeStrokeDash; label: string }>
              ).map((d) => (
                <button
                  key={d.id}
                  type="button"
                  onClick={() =>
                    onUpdateShape({
                      strokeDash: d.id,
                      strokeWidth: d.id === 'none' ? 0 : Math.max(1.5, shapeState.strokeWidth),
                    })
                  }
                  className={`py-1 rounded border text-[10.5px] font-bold cursor-pointer ${
                    shapeState.strokeDash === d.id
                      ? 'bg-indigo-600 text-white border-indigo-600'
                      : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-sky-50'
                  }`}
                >
                  {d.label}
                </button>
              ))}
            </div>
          </div>
        </div>
      )}

      {openSection === 'image' && (
        <div className="bg-white/98 backdrop-blur-md border border-emerald-200 rounded-xl shadow-xl p-2.5 w-76 space-y-2.5 text-xs">
          <div className="font-bold text-slate-800 flex items-center justify-between">
            <span>تركيب صورة داخل الشكل / فوق الخلفية</span>
            {shapeState.imageSrc && (
              <span className="text-[10px] font-bold px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800">
                مُركّبة
              </span>
            )}
          </div>

          <label className="w-full flex items-center justify-center gap-1.5 px-2.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-bold cursor-pointer shadow-xs transition">
            <Upload className="w-3.5 h-3.5" />
            <span>{shapeState.imageSrc ? 'تغيير الصورة من الجهاز' : 'اختيار صورة من الجهاز'}</span>
            <input
              type="file"
              accept="image/*"
              onChange={handleAttachShapeImage}
              className="sr-only"
            />
          </label>

          {imageLoadError && (
            <div className="text-[10.5px] font-semibold text-rose-700 bg-rose-50 border border-rose-200 rounded-md px-2 py-1">
              {imageLoadError}
            </div>
          )}

          {shapeState.imageSrc ? (
            <>
              <div className="grid grid-cols-2 gap-1.5">
                <div className="space-y-1">
                  <div className="text-[10.5px] font-semibold text-slate-600">ملاءمة الصورة:</div>
                  <div className="grid grid-cols-2 gap-1">
                    {(
                      [
                        { id: 'cover', label: 'ملء' },
                        { id: 'contain', label: 'احتواء' },
                      ] as Array<{ id: ShapeImageFit; label: string }>
                    ).map((fitOpt) => (
                      <button
                        key={fitOpt.id}
                        type="button"
                        onClick={() => onUpdateShape({ imageFit: fitOpt.id })}
                        className={`py-1 rounded border text-[10.5px] font-bold cursor-pointer ${
                          shapeState.imageFit === fitOpt.id
                            ? 'bg-emerald-600 text-white border-emerald-600'
                            : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-sky-50'
                        }`}
                      >
                        {fitOpt.label}
                      </button>
                    ))}
                  </div>
                </div>

                <div className="space-y-1">
                  <div className="text-[10.5px] font-semibold text-slate-600">أسلوب التركيب:</div>
                  <div className="grid grid-cols-2 gap-1">
                    {(
                      [
                        { id: 'clip', label: 'قص بالشكل' },
                        { id: 'overlay', label: 'فوق الخلفية' },
                      ] as Array<{ id: ShapeImageMaskMode; label: string }>
                    ).map((maskOpt) => (
                      <button
                        key={maskOpt.id}
                        type="button"
                        onClick={() => onUpdateShape({ imageMaskMode: maskOpt.id })}
                        className={`py-1 rounded border text-[10px] font-bold cursor-pointer ${
                          shapeState.imageMaskMode === maskOpt.id
                            ? 'bg-emerald-600 text-white border-emerald-600'
                            : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-sky-50'
                        }`}
                      >
                        {maskOpt.label}
                      </button>
                    ))}
                  </div>
                </div>
              </div>

              <div className="space-y-1">
                <div className="text-[10.5px] font-semibold text-slate-600">الترتيب مع الإطار والحدود:</div>
                <div className="grid grid-cols-2 gap-1">
                  {(
                    [
                      { id: 'under-border', label: 'الإطار أمام الصورة' },
                      { id: 'over-border', label: 'الصورة أمام الإطار' },
                    ] as Array<{ id: ShapeImageLayerOrder; label: string }>
                  ).map((layerOpt) => (
                    <button
                      key={layerOpt.id}
                      type="button"
                      onClick={() => onUpdateShape({ imageLayerOrder: layerOpt.id })}
                      className={`py-1 rounded border text-[10.5px] font-bold cursor-pointer ${
                        shapeState.imageLayerOrder === layerOpt.id
                          ? 'bg-indigo-600 text-white border-indigo-600'
                          : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-sky-50'
                      }`}
                    >
                      {layerOpt.label}
                    </button>
                  ))}
                </div>
              </div>

              <div className="space-y-1.5 pt-1 border-t border-slate-100">
                <div className="flex items-center justify-between text-[10.5px] text-slate-700 font-semibold">
                  <span>حجم الصورة (التكبير):</span>
                  <span className="font-mono text-emerald-700">{shapeState.imageScale}%</span>
                </div>
                <input
                  type="range"
                  min={40}
                  max={200}
                  step={5}
                  value={shapeState.imageScale}
                  onChange={(e) => onUpdateShape({ imageScale: Number(e.target.value) })}
                  className="w-full accent-emerald-600 cursor-pointer"
                />

                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <div className="flex justify-between text-[10px] text-slate-600 font-semibold">
                      <span>إزاحة أفقية</span>
                      <span className="font-mono">{shapeState.imageOffsetX}%</span>
                    </div>
                    <input
                      type="range"
                      min={-60}
                      max={60}
                      step={2}
                      value={shapeState.imageOffsetX}
                      onChange={(e) => onUpdateShape({ imageOffsetX: Number(e.target.value) })}
                      className="w-full accent-indigo-600 cursor-pointer"
                    />
                  </div>
                  <div>
                    <div className="flex justify-between text-[10px] text-slate-600 font-semibold">
                      <span>إزاحة عمودية</span>
                      <span className="font-mono">{shapeState.imageOffsetY}%</span>
                    </div>
                    <input
                      type="range"
                      min={-60}
                      max={60}
                      step={2}
                      value={shapeState.imageOffsetY}
                      onChange={(e) => onUpdateShape({ imageOffsetY: Number(e.target.value) })}
                      className="w-full accent-indigo-600 cursor-pointer"
                    />
                  </div>
                </div>

                <div>
                  <div className="flex justify-between text-[10px] text-slate-600 font-semibold">
                    <span>شفافية الصورة</span>
                    <span className="font-mono">{shapeState.imageOpacity}%</span>
                  </div>
                  <input
                    type="range"
                    min={10}
                    max={100}
                    step={5}
                    value={shapeState.imageOpacity}
                    onChange={(e) => onUpdateShape({ imageOpacity: Number(e.target.value) })}
                    className="w-full accent-indigo-600 cursor-pointer"
                  />
                </div>
              </div>

              <div className="flex items-center justify-between gap-1.5 pt-1 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => onUpdateShape({ imageScale: 100, imageOffsetX: 0, imageOffsetY: 0, imageOpacity: 100 })}
                  className="flex items-center gap-1 px-2 py-1 rounded-md bg-slate-100 hover:bg-slate-200 text-slate-700 text-[10.5px] font-bold cursor-pointer"
                  title="إعادة توسيط الصورة وحجمها الافتراضي"
                >
                  <RotateCcw className="w-3 h-3" />
                  <span>توسيط</span>
                </button>
                <button
                  type="button"
                  onClick={() => onUpdateShape({ imageSrc: '' })}
                  className="px-2 py-1 rounded-md bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 text-[10.5px] font-bold cursor-pointer"
                  title="إزالة الصورة مع الإبقاء على الشكل"
                >
                  إزالة الصورة فقط
                </button>
              </div>
            </>
          ) : (
            <p className="text-[10.5px] text-slate-500 leading-relaxed">
              يمكنك إرفاق صورة شخصية أو شعار لتركيبها داخل حدود الشكل أو فوق خلفيته الملونة مع إمكانية تعديل الحجم والموضع والشفافية.
            </p>
          )}
        </div>
      )}

      {openSection === 'wrap' && (
        <div className="bg-white/98 backdrop-blur-md border border-sky-200 rounded-xl shadow-xl p-2.5 w-64 space-y-1.5 text-xs">
          <div className="font-bold text-slate-800 pb-1 border-b border-slate-100">خيارات التفاف النص والموضع</div>
          {(
            [
              { id: 'inline', label: 'سطري (كتلة مستقلة مع السطر)' },
              { id: 'float-right', label: 'التفاف النص — محاذاة لليمين' },
              { id: 'float-left', label: 'التفاف النص — محاذاة لليسار' },
              { id: 'front', label: 'أمام النص (تحريك حر في الصفحة)' },
              { id: 'behind', label: 'خلف النص (تحريك حر خلف السطور)' },
            ] as Array<{ id: ShapeWrapMode; label: string }>
          ).map((opt) => (
            <button
              key={opt.id}
              type="button"
              onClick={() => {
                onUpdateShape({ wrapMode: opt.id });
                setOpenSection(null);
              }}
              className={`w-full text-right px-2.5 py-1.5 rounded-lg border text-[11px] font-semibold cursor-pointer transition ${
                shapeState.wrapMode === opt.id
                  ? 'bg-emerald-50 border-emerald-400 text-emerald-950 font-bold'
                  : 'bg-slate-50 hover:bg-sky-50 border-slate-200 text-slate-800'
              }`}
            >
              {opt.label}
            </button>
          ))}
        </div>
      )}

      {openSection === 'layers' && (
        <div className="bg-white/98 backdrop-blur-md border border-sky-200 rounded-xl shadow-xl p-2.5 w-60 space-y-2 text-xs">
          <div className="font-bold text-slate-800 flex items-center justify-between">
            <span>ترتيب الطبقات</span>
            <span className="text-[10px] font-mono text-slate-500">Z: {shapeState.zIndex}</span>
          </div>
          <div className="grid grid-cols-2 gap-1.5">
            <button
              type="button"
              onClick={() => onUpdateShape({ zIndex: Math.min(80, shapeState.zIndex + 2) })}
              className="flex items-center justify-center gap-1 px-2 py-1.5 rounded-lg bg-indigo-50 hover:bg-indigo-100 border border-indigo-200 text-indigo-900 text-[11px] font-bold cursor-pointer"
            >
              <ArrowUp className="w-3.5 h-3.5" />
              <span>إحضار للأمام</span>
            </button>
            <button
              type="button"
              onClick={() => onUpdateShape({ zIndex: Math.max(1, shapeState.zIndex - 2) })}
              className="flex items-center justify-center gap-1 px-2 py-1.5 rounded-lg bg-slate-50 hover:bg-slate-100 border border-slate-200 text-slate-800 text-[11px] font-bold cursor-pointer"
            >
              <ArrowDown className="w-3.5 h-3.5" />
              <span>نقل للخلف</span>
            </button>
          </div>
          <div className="pt-1 border-t border-slate-100 flex items-center justify-between gap-1">
            <span className="text-[11px] text-slate-600 font-semibold">تدوير:</span>
            <div className="flex items-center gap-1">
              {[-45, 0, 45, 90].map((deg) => (
                <button
                  key={deg}
                  type="button"
                  onClick={() => onUpdateShape({ rotationDeg: (deg + 360) % 360 })}
                  className={`px-1.5 py-0.5 rounded border text-[10px] font-mono cursor-pointer ${
                    shapeState.rotationDeg === (deg + 360) % 360
                      ? 'bg-indigo-600 text-white border-indigo-600'
                      : 'bg-slate-50 text-slate-700 border-slate-200'
                  }`}
                >
                  {deg}°
                </button>
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

import React, { useEffect, useRef, useState } from 'react';
import {
  Check,
  Image as ImageIcon,
  Layers,
  Paintbrush,
  RotateCcw,
  Upload,
  X,
} from 'lucide-react';
import {
  PageBackgroundConfig,
  PageGradientDirection,
  WordDocumentState,
} from '../../types';
import {
  buildGradientCss,
  buildPatternSvgDataUrl,
  computeSmartTextColor,
  PAGE_GRADIENT_PRESETS,
  PAGE_PATTERN_PRESETS,
  PAGE_PICTURE_PRESETS,
} from '../../utils/pageBackgroundConfig';

interface PageFillEffectsModalProps {
  isOpen: boolean;
  initialTab?: 'gradient' | 'pattern' | 'picture';
  docState: WordDocumentState;
  onUpdateDoc: (partial: Partial<WordDocumentState>) => void;
  onClose: () => void;
}

const resizeUploadedImageDataUrl = (file: File, maxDim: number = 1600): Promise<string> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error('تعذر قراءة ملف الصورة'));
    reader.onload = () => {
      const rawUrl = String(reader.result || '');
      if (file.type === 'image/svg+xml' || rawUrl.length < 450 * 1024) {
        resolve(rawUrl);
        return;
      }
      const img = new Image();
      img.onload = () => {
        const w = img.naturalWidth || 1000;
        const h = img.naturalHeight || 1000;
        if (w <= maxDim && h <= maxDim) {
          resolve(rawUrl);
          return;
        }
        const scale = maxDim / Math.max(w, h);
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(w * scale);
        canvas.height = Math.round(h * scale);
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve(rawUrl);
          return;
        }
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        resolve(canvas.toDataURL('image/jpeg', 0.88));
      };
      img.onerror = () => resolve(rawUrl);
      img.src = rawUrl;
    };
    reader.readAsDataURL(file);
  });
};

export const PageFillEffectsModal: React.FC<PageFillEffectsModalProps> = ({
  isOpen,
  initialTab = 'gradient',
  docState,
  onUpdateDoc,
  onClose,
}) => {
  const [activeTab, setActiveTab] = useState<'gradient' | 'pattern' | 'picture'>(initialTab);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const existing = docState?.pageBackground;

  // Gradient state
  const [gradColor1, setGradColor1] = useState(existing?.gradientColor1 || '#fffdf7');
  const [gradColor2, setGradColor2] = useState(existing?.gradientColor2 || '#dbeafe');
  const [gradDir, setGradDir] = useState<PageGradientDirection>(
    existing?.gradientDirection || 'vertical'
  );
  const [gradPresetId, setGradPresetId] = useState(existing?.gradientPresetId || 'sky-calm');

  // Pattern state
  const [patId, setPatId] = useState(existing?.patternId || 'arabesque-grid');
  const [patColor, setPatColor] = useState(existing?.patternColor || '#b45309');
  const [patBgColor, setPatBgColor] = useState(existing?.patternBgColor || '#fffdf7');

  // Picture state
  const [picDataUrl, setPicDataUrl] = useState<string>(
    existing?.pictureDataUrl || PAGE_PICTURE_PRESETS[0].dataUrl
  );
  const [picPresetId, setPicPresetId] = useState<string>(
    existing?.picturePresetId || PAGE_PICTURE_PRESETS[0].id
  );
  const [picFit, setPicFit] = useState<'cover' | 'contain' | 'tile'>(
    existing?.pictureFit || 'cover'
  );

  // Opacity (0 - 100)
  const [opacity, setOpacity] = useState<number>(
    typeof existing?.opacity === 'number'
      ? existing.opacity
      : initialTab === 'picture'
      ? 65
      : 100
  );

  useEffect(() => {
    if (!isOpen) return;
    setActiveTab(initialTab);
    const cur = docState?.pageBackground;
    if (cur) {
      if (cur.gradientColor1) setGradColor1(cur.gradientColor1);
      if (cur.gradientColor2) setGradColor2(cur.gradientColor2);
      if (cur.gradientDirection) setGradDir(cur.gradientDirection);
      if (cur.gradientPresetId) setGradPresetId(cur.gradientPresetId);
      if (cur.patternId) setPatId(cur.patternId);
      if (cur.patternColor) setPatColor(cur.patternColor);
      if (cur.patternBgColor) setPatBgColor(cur.patternBgColor);
      if (cur.pictureDataUrl) setPicDataUrl(cur.pictureDataUrl);
      if (cur.picturePresetId) setPicPresetId(cur.picturePresetId);
      if (cur.pictureFit) setPicFit(cur.pictureFit);
      setOpacity(typeof cur.opacity === 'number' ? cur.opacity : 100);
    } else {
      setOpacity(initialTab === 'picture' ? 65 : 100);
    }
  }, [isOpen, initialTab]);

  if (!isOpen) return null;

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const dataUrl = await resizeUploadedImageDataUrl(file);
      setPicDataUrl(dataUrl);
      setPicPresetId('custom-upload');
      if (opacity === 100) setOpacity(60);
    } catch {
      // ignore invalid file
    } finally {
      e.target.value = '';
    }
  };

  const handleApply = () => {
    let nextCfg: PageBackgroundConfig;
    let nextPageBgColor = '#ffffff';

    if (activeTab === 'gradient') {
      nextCfg = {
        mode: 'gradient',
        gradientColor1: gradColor1,
        gradientColor2: gradColor2,
        gradientDirection: gradDir,
        gradientPresetId: gradPresetId,
        opacity,
      };
      nextPageBgColor = opacity > 55 ? gradColor1 : '#ffffff';
    } else if (activeTab === 'pattern') {
      nextCfg = {
        mode: 'pattern',
        patternId: patId,
        patternColor: patColor,
        patternBgColor: patBgColor,
        opacity,
      };
      nextPageBgColor = patBgColor || '#ffffff';
    } else {
      nextCfg = {
        mode: 'picture',
        pictureDataUrl: picDataUrl,
        picturePresetId: picPresetId,
        pictureFit: picFit,
        opacity,
      };
      nextPageBgColor = '#ffffff';
    }

    const nextTextColor = computeSmartTextColor(nextPageBgColor, docState?.textColor);
    onUpdateDoc({
      pageBgColor: nextPageBgColor,
      pageBackground: nextCfg,
      ...(nextTextColor ? { textColor: nextTextColor } : {}),
    });
    onClose();
  };

  const handleClearFill = () => {
    onUpdateDoc({
      pageBgColor: '#ffffff',
      pageBackground: { mode: 'none', color: '#ffffff', opacity: 100 },
      textColor:
        docState?.textColor === '#f8fafc' || docState?.textColor === '#ffffff'
          ? '#0f172a'
          : docState?.textColor,
    });
    onClose();
  };

  const opacity01 = Math.max(0, Math.min(1, opacity / 100));

  return (
    <div
      className="fixed inset-0 bg-slate-900/55 backdrop-blur-[1.5px] flex items-center justify-center p-2 sm:p-4 z-[99999] select-none"
      dir="rtl"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="w-[620px] max-w-[96vw] bg-[#f3f4f6] border border-slate-400/90 rounded-lg shadow-2xl text-slate-900 flex flex-col max-h-[92vh] overflow-hidden">
        {/* Title Bar */}
        <div className="flex items-center justify-between px-3.5 py-2 bg-white border-b border-slate-200">
          <div className="flex items-center gap-2">
            <Paintbrush className="w-4 h-4 text-sky-700" />
            <h2 className="text-xs sm:text-[13px] font-bold text-slate-800">
              تأثيرات تعبئة خلفية الصفحة (Fill Effects)
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 text-slate-500 hover:text-rose-600 hover:bg-rose-50 rounded cursor-pointer transition"
            title="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Office Tabs */}
        <div className="px-3 pt-2.5 bg-[#f3f4f6] flex items-end gap-1 border-b border-slate-300 overflow-x-auto">
          {(
            [
              { id: 'gradient', label: 'تدرجات لونية', icon: Paintbrush },
              { id: 'pattern', label: 'نقش وزخرفة', icon: Layers },
              { id: 'picture', label: 'صورة خلفية (Picture)', icon: ImageIcon },
            ] as const
          ).map((tab) => {
            const Icon = tab.icon;
            const isSel = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => setActiveTab(tab.id)}
                className={`px-3 py-1.5 text-xs font-bold border rounded-t-md flex items-center gap-1.5 whitespace-nowrap cursor-pointer transition ${
                  isSel
                    ? 'bg-white border-slate-300 border-b-white text-slate-900 -mb-[1px] z-10'
                    : 'bg-[#e5e7eb] border-slate-300/80 text-slate-700 hover:bg-slate-100'
                }`}
              >
                <Icon className="w-3.5 h-3.5 text-sky-700" />
                <span>{tab.label}</span>
              </button>
            );
          })}
        </div>

        {/* Body */}
        <div className="bg-white p-3.5 sm:p-4 overflow-y-auto flex-1">
          <div className="grid grid-cols-1 md:grid-cols-[1fr_190px] gap-4 items-start">
            {/* Left/Main Controls */}
            <div className="space-y-3 min-w-0">
              {activeTab === 'gradient' && (
                <>
                  <div>
                    <div className="text-xs font-bold text-slate-800 mb-1.5">قوالب التدرج الجاهزة:</div>
                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-1.5">
                      {PAGE_GRADIENT_PRESETS.map((p) => {
                        const isSel = gradPresetId === p.id;
                        return (
                          <button
                            key={p.id}
                            type="button"
                            onClick={() => {
                              setGradPresetId(p.id);
                              setGradColor1(p.color1);
                              setGradColor2(p.color2);
                              setGradDir(p.direction);
                            }}
                            className={`p-1.5 rounded-lg border text-right cursor-pointer transition ${
                              isSel
                                ? 'border-amber-500 ring-1 ring-amber-400 bg-amber-50/40 font-bold'
                                : 'border-slate-200 hover:bg-slate-50 font-semibold'
                            }`}
                          >
                            <div
                              className="w-full h-7 rounded border border-slate-300 mb-1"
                              style={{ background: buildGradientCss(p.color1, p.color2, p.direction) }}
                            />
                            <div className="text-[10px] text-slate-700 truncate">{p.label}</div>
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  <div className="grid grid-cols-2 gap-2.5">
                    <label className="flex items-center justify-between p-2 rounded-lg border border-slate-200 bg-slate-50/70 cursor-pointer">
                      <span className="text-xs font-bold text-slate-700">اللون الأول:</span>
                      <input
                        type="color"
                        value={gradColor1}
                        onChange={(e) => {
                          setGradColor1(e.target.value);
                          setGradPresetId('custom');
                        }}
                        className="w-7 h-6 rounded border border-slate-300 cursor-pointer bg-transparent"
                      />
                    </label>
                    <label className="flex items-center justify-between p-2 rounded-lg border border-slate-200 bg-slate-50/70 cursor-pointer">
                      <span className="text-xs font-bold text-slate-700">اللون الثاني:</span>
                      <input
                        type="color"
                        value={gradColor2}
                        onChange={(e) => {
                          setGradColor2(e.target.value);
                          setGradPresetId('custom');
                        }}
                        className="w-7 h-6 rounded border border-slate-300 cursor-pointer bg-transparent"
                      />
                    </label>
                  </div>

                  <div>
                    <div className="text-xs font-bold text-slate-800 mb-1.5">اتجاه التدرج:</div>
                    <div className="grid grid-cols-5 gap-1.5">
                      {(
                        [
                          { id: 'vertical', label: 'عمودي' },
                          { id: 'horizontal', label: 'أفقي' },
                          { id: 'diagonal-down', label: 'قطري ↘' },
                          { id: 'diagonal-up', label: 'قطري ↗' },
                          { id: 'radial', label: 'مركزي' },
                        ] as Array<{ id: PageGradientDirection; label: string }>
                      ).map((d) => (
                        <button
                          key={d.id}
                          type="button"
                          onClick={() => setGradDir(d.id)}
                          className={`p-1.5 rounded border text-center cursor-pointer transition ${
                            gradDir === d.id
                              ? 'border-sky-600 bg-sky-50 font-bold text-sky-900'
                              : 'border-slate-200 hover:bg-slate-50 text-slate-700'
                          }`}
                        >
                          <div
                            className="w-full h-5 rounded-xs border border-slate-300 mb-1"
                            style={{ background: buildGradientCss(gradColor1, gradColor2, d.id) }}
                          />
                          <span className="text-[10px]">{d.label}</span>
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}

              {activeTab === 'pattern' && (
                <>
                  <div>
                    <div className="text-xs font-bold text-slate-800 mb-1.5">اختر النقش الزخرفي:</div>
                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-1.5">
                      {PAGE_PATTERN_PRESETS.map((p) => {
                        const isSel = patId === p.id;
                        return (
                          <button
                            key={p.id}
                            type="button"
                            onClick={() => {
                              setPatId(p.id);
                              setPatColor(p.defaultColor);
                              setPatBgColor(p.defaultBgColor);
                            }}
                            className={`p-1.5 rounded-lg border text-right cursor-pointer transition ${
                              isSel
                                ? 'border-amber-500 ring-1 ring-amber-400 bg-amber-50/40 font-bold'
                                : 'border-slate-200 hover:bg-slate-50 font-semibold'
                            }`}
                          >
                            <div
                              className="w-full h-8 rounded border border-slate-300 mb-1"
                              style={{
                                backgroundColor: p.defaultBgColor,
                                backgroundImage: `url('${buildPatternSvgDataUrl(p.id, p.defaultColor)}')`,
                                backgroundRepeat: 'repeat',
                              }}
                            />
                            <div className="text-[10px] text-slate-700 truncate">{p.label}</div>
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  <div className="grid grid-cols-2 gap-2.5">
                    <label className="flex items-center justify-between p-2 rounded-lg border border-slate-200 bg-slate-50/70 cursor-pointer">
                      <span className="text-xs font-bold text-slate-700">لون النقش:</span>
                      <input
                        type="color"
                        value={patColor}
                        onChange={(e) => setPatColor(e.target.value)}
                        className="w-7 h-6 rounded border border-slate-300 cursor-pointer bg-transparent"
                      />
                    </label>
                    <label className="flex items-center justify-between p-2 rounded-lg border border-slate-200 bg-slate-50/70 cursor-pointer">
                      <span className="text-xs font-bold text-slate-700">خلفية النقش:</span>
                      <input
                        type="color"
                        value={patBgColor}
                        onChange={(e) => setPatBgColor(e.target.value)}
                        className="w-7 h-6 rounded border border-slate-300 cursor-pointer bg-transparent"
                      />
                    </label>
                  </div>
                </>
              )}

              {activeTab === 'picture' && (
                <>
                  <div className="flex items-center justify-between gap-2 p-2.5 rounded-lg bg-sky-50/70 border border-sky-200">
                    <div>
                      <div className="text-xs font-bold text-slate-800">إدراج صورة من جهازك كخلفية للصفحة</div>
                      <div className="text-[10px] text-slate-600">
                        تغطي كامل ورقة A4 (210 × 297 مم) من الحافة إلى الحافة تلقائياً
                      </div>
                    </div>
                    <input
                      ref={fileInputRef}
                      type="file"
                      accept="image/*"
                      onChange={handleFileUpload}
                      className="hidden"
                    />
                    <button
                      type="button"
                      onClick={() => fileInputRef.current?.click()}
                      className="px-3 py-1.5 bg-sky-700 hover:bg-sky-800 text-white rounded-md text-xs font-bold flex items-center gap-1.5 cursor-pointer shrink-0 shadow-2xs"
                    >
                      <Upload className="w-3.5 h-3.5" />
                      <span>تحديد صورة...</span>
                    </button>
                  </div>

                  <div>
                    <div className="text-xs font-bold text-slate-800 mb-1.5">خلفيات فنية جاهزة:</div>
                    <div className="grid grid-cols-2 gap-1.5">
                      {PAGE_PICTURE_PRESETS.map((preset) => {
                        const isSel = picPresetId === preset.id;
                        return (
                          <button
                            key={preset.id}
                            type="button"
                            onClick={() => {
                              setPicPresetId(preset.id);
                              setPicDataUrl(preset.dataUrl);
                              setOpacity(preset.recommendedOpacity);
                              setPicFit('cover');
                            }}
                            className={`p-1.5 rounded-lg border flex items-center gap-2 text-right cursor-pointer transition ${
                              isSel
                                ? 'border-amber-500 ring-1 ring-amber-400 bg-amber-50/50 font-bold'
                                : 'border-slate-200 hover:bg-slate-50 font-semibold'
                            }`}
                          >
                            <img
                              src={preset.dataUrl}
                              alt=""
                              className="w-9 h-12 rounded border border-slate-300 object-cover shrink-0"
                            />
                            <div className="min-w-0 flex-1">
                              <div className="text-[11px] text-slate-800 truncate">{preset.label}</div>
                              <div className="text-[10px] text-slate-500">شفافية مقترحة: {preset.recommendedOpacity}%</div>
                            </div>
                            {isSel && <Check className="w-3.5 h-3.5 text-amber-700 shrink-0" />}
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  <div>
                    <div className="text-xs font-bold text-slate-800 mb-1">نمط التمدد والاحتواء:</div>
                    <div className="grid grid-cols-3 gap-1.5">
                      {(
                        [
                          { id: 'cover', label: 'تغطية كاملة للورقة (حافة لحافة)' },
                          { id: 'contain', label: 'احتواء داخل الورقة' },
                          { id: 'tile', label: 'تكرار متراص' },
                        ] as const
                      ).map((m) => (
                        <button
                          key={m.id}
                          type="button"
                          onClick={() => setPicFit(m.id)}
                          className={`py-1.5 px-2 rounded border text-[10px] cursor-pointer transition ${
                            picFit === m.id
                              ? 'border-sky-600 bg-sky-50 text-sky-900 font-bold'
                              : 'border-slate-200 hover:bg-slate-50 text-slate-700 font-semibold'
                          }`}
                        >
                          {m.label}
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}

              {/* Opacity Control Slider + Numeric Input (الشفافية) */}
              <div className="p-2.5 rounded-lg bg-slate-50 border border-slate-200 space-y-1.5">
                <div className="flex items-center justify-between">
                  <span className="text-xs font-bold text-slate-800">الشفافية / درجة وضوح الخلفية:</span>
                  <div className="flex items-center gap-1 bg-white border border-slate-300 rounded px-1.5 py-0.5">
                    <input
                      type="number"
                      min={0}
                      max={100}
                      value={opacity}
                      onChange={(e) => {
                        const n = parseInt(e.target.value, 10);
                        setOpacity(Number.isNaN(n) ? 0 : Math.max(0, Math.min(100, n)));
                      }}
                      className="w-10 text-center text-xs font-mono font-bold outline-none tabular-nums"
                    />
                    <span className="text-[11px] font-bold text-slate-500">%</span>
                  </div>
                </div>
                <input
                  type="range"
                  min={5}
                  max={100}
                  step={1}
                  value={opacity}
                  onChange={(e) => setOpacity(Number(e.target.value))}
                  className="w-full accent-sky-700 cursor-pointer"
                />
                <div className="flex justify-between text-[10px] text-slate-500 font-semibold">
                  <span>باهت (مناسب لوضوح النصوص)</span>
                  <span>كامل الوضوح (100%)</span>
                </div>
              </div>
            </div>

            {/* Right Column: Live A4 Full-Bleed Preview */}
            <div className="space-y-2">
              <div className="text-xs font-bold text-slate-800">معاينة ورقة A4 (حافة لحافة):</div>
              <div className="bg-slate-100 border border-slate-300 rounded-lg p-3 flex flex-col items-center justify-center">
                <div
                  className="relative bg-white shadow-md border border-slate-300 overflow-hidden flex flex-col justify-center items-center px-3 text-center"
                  style={{ width: '132px', height: '187px' }} // exact 210:297 ratio
                >
                  {activeTab === 'gradient' && (
                    <div
                      className="absolute inset-0 pointer-events-none"
                      style={{
                        background: buildGradientCss(gradColor1, gradColor2, gradDir),
                        opacity: opacity01,
                      }}
                    />
                  )}
                  {activeTab === 'pattern' && (
                    <div
                      className="absolute inset-0 pointer-events-none"
                      style={{
                        backgroundColor: patBgColor,
                        backgroundImage: `url('${buildPatternSvgDataUrl(patId, patColor)}')`,
                        backgroundRepeat: 'repeat',
                        opacity: opacity01,
                      }}
                    />
                  )}
                  {activeTab === 'picture' && picDataUrl && (
                    picFit === 'tile' ? (
                      <div
                        className="absolute inset-0 pointer-events-none"
                        style={{
                          backgroundImage: `url('${picDataUrl}')`,
                          backgroundRepeat: 'repeat',
                          backgroundSize: '48px auto',
                          opacity: opacity01,
                        }}
                      />
                    ) : (
                      <img
                        src={picDataUrl}
                        alt=""
                        className="absolute inset-0 w-full h-full pointer-events-none"
                        style={{
                          objectFit: picFit === 'contain' ? 'contain' : 'cover',
                          opacity: opacity01,
                        }}
                      />
                    )
                  )}

                  {/* Sample Text Overlay to verify readability */}
                  <div className="relative z-10 w-full space-y-1.5 pointer-events-none">
                    <div className="text-[9px] font-bold text-slate-800 bg-white/40 rounded px-1">
                      بسم الله الرحمن الرحيم
                    </div>
                    <div className="h-1 bg-slate-700/70 w-full rounded-full" />
                    <div className="h-1 bg-slate-700/70 w-4/5 mx-auto rounded-full" />
                    <div className="h-1 bg-slate-700/70 w-full rounded-full" />
                    <div className="h-1 bg-slate-700/70 w-3/4 mx-auto rounded-full" />
                  </div>
                </div>
                <span className="mt-2 text-[10px] font-mono text-slate-500">A4 — 210mm × 297mm</span>
              </div>
            </div>
          </div>
        </div>

        {/* Footer */}
        <div className="px-3.5 py-2.5 bg-[#f3f4f6] border-t border-slate-300 flex items-center justify-between gap-2">
          <button
            type="button"
            onClick={handleClearFill}
            className="px-3 py-1.5 bg-white hover:bg-rose-50 border border-slate-300 hover:border-rose-300 rounded-xs text-xs font-bold text-rose-700 cursor-pointer flex items-center gap-1"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            <span>بلا لون / إزالة الخلفية</span>
          </button>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={handleApply}
              className="px-6 py-1.5 bg-white hover:bg-sky-50 border-2 border-sky-600 rounded-xs text-xs font-bold text-slate-900 cursor-pointer shadow-2xs"
            >
              موافق
            </button>
            <button
              type="button"
              onClick={onClose}
              className="px-5 py-1.5 bg-[#e5e7eb] hover:bg-slate-200 border border-slate-400 rounded-xs text-xs font-semibold text-slate-800 cursor-pointer"
            >
              إلغاء الأمر
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

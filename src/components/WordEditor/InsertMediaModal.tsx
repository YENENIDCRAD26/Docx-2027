import React, { useState, useRef, useEffect } from 'react';
import { 
  Table as TableIcon, 
  Image as ImageIcon, 
  X, 
  Plus, 
  Minus, 
  Eye, 
  Sliders, 
  Palette, 
  Upload, 
  Link as LinkIcon 
} from 'lucide-react';

export interface TableInsertOptions {
  padding: number;
  borderStyle: 'solid' | 'dashed' | 'dotted' | 'double' | 'none';
  borderColor: string;
  borderWidth: number;
  hasHeaderRow: boolean;
  zebraStripes: boolean;
  headerBgColor: string;
}

export interface ImageInsertOptions {
  url: string;
  altText: string;
  width: string;
  alignment: 'right' | 'center' | 'left';
  borderRadius: number;
  borderWidth: number;
  borderColor: string;
  shadow: 'none' | 'sm' | 'md' | 'lg';
}

interface InsertMediaModalProps {
  isOpen: boolean;
  initialTab?: 'table' | 'image';
  onClose: () => void;
  onInsertTable: (rows: number, cols: number, options?: TableInsertOptions) => void;
  onInsertImage: (options: ImageInsertOptions) => void;
}

export const InsertMediaModal: React.FC<InsertMediaModalProps> = ({
  isOpen,
  initialTab = 'table',
  onClose,
  onInsertTable,
  onInsertImage,
}) => {
  const [activeTab, setActiveTab] = useState<'table' | 'image'>(initialTab);
  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (isOpen) {
      setActiveTab(initialTab);
    }
  }, [isOpen, initialTab]);

  const [rows, setRows] = useState<number>(3);
  const [cols, setCols] = useState<number>(3);
  const [hoveredRows, setHoveredRows] = useState<number>(0);
  const [hoveredCols, setHoveredCols] = useState<number>(0);
  const [tablePadding, setTablePadding] = useState<number>(8);
  const [tableBorderStyle, setTableBorderStyle] = useState<'solid' | 'dashed' | 'dotted' | 'double' | 'none'>('solid');
  const [tableBorderColor, setTableBorderColor] = useState<string>('#cbd5e1');
  const [tableBorderWidth, setTableBorderWidth] = useState<number>(1);
  const [hasHeaderRow, setHasHeaderRow] = useState<boolean>(true);
  const [zebraStripes, setZebraStripes] = useState<boolean>(false);
  const [headerBgColor, setHeaderBgColor] = useState<string>('#f1f5f9');

  const [imgUrl, setImgUrl] = useState<string>('');
  const [imgAlt, setImgAlt] = useState<string>('');
  const [imgWidth, setImgWidth] = useState<string>('100%');
  const [imgAlignment, setImgAlignment] = useState<'right' | 'center' | 'left'>('center');
  const [imgBorderRadius, setImgBorderRadius] = useState<number>(8);
  const [imgBorderWidth, setImgBorderWidth] = useState<number>(0);
  const [imgBorderColor, setImgBorderColor] = useState<string>('#cbd5e1');
  const [imgShadow, setImgShadow] = useState<'none' | 'sm' | 'md' | 'lg'>('md');

  if (!isOpen) return null;

  const maxGridRows = 8;
  const maxGridCols = 8;
  const activeRows = hoveredRows || rows;
  const activeCols = hoveredCols || cols;

  const colorSwatches = [
    { name: 'رمادي قياسي', hex: '#cbd5e1' },
    { name: 'رمادي داكن', hex: '#94a3b8' },
    { name: 'أزرق كحلي', hex: '#1e3a8a' },
    { name: 'أزرق ملكي', hex: '#2563eb' },
    { name: 'أخضر زمردي', hex: '#059669' },
    { name: 'أحمر عنابي', hex: '#b91c1c' },
    { name: 'أسود داكن', hex: '#334155' },
  ];

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onload = (event) => {
        if (event.target?.result) {
          setImgUrl(event.target.result as string);
          setImgAlt(file.name.replace(/\.[^/.]+$/, ""));
        }
      };
      reader.readAsDataURL(file);
    }
  };

  const handleConfirmTable = () => {
    onInsertTable(rows, cols, {
      padding: tablePadding,
      borderStyle: tableBorderStyle,
      borderColor: tableBorderColor,
      borderWidth: tableBorderWidth,
      hasHeaderRow,
      zebraStripes,
      headerBgColor,
    });
    onClose();
  };

  const handleConfirmImage = () => {
    if (!imgUrl) {
      alert('يرجى اختيار صورة أو إدخال رابط الصورة أولاً');
      return;
    }
    onInsertImage({
      url: imgUrl,
      altText: imgAlt,
      width: imgWidth,
      alignment: imgAlignment,
      borderRadius: imgBorderRadius,
      borderWidth: imgBorderWidth,
      borderColor: imgBorderColor,
      shadow: imgShadow,
    });
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/60 backdrop-blur-sm select-none p-3" dir="rtl">
      <div className="bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl w-full max-w-2xl max-h-[92vh] flex flex-col overflow-hidden text-slate-100">
        
        <div className="flex items-center justify-between px-5 py-3 bg-slate-800/90 border-b border-slate-700/80 shrink-0">
          <div className="flex items-center gap-2">
            <button
              onClick={() => setActiveTab('table')}
              className={`flex items-center gap-2 px-3 py-1.5 rounded-lg text-xs font-bold transition cursor-pointer ${
                activeTab === 'table' ? 'bg-blue-600 text-white shadow-md' : 'text-slate-400 hover:bg-slate-700 hover:text-white'
              }`}
            >
              <TableIcon className="w-4 h-4" />
              <span>إدراج جدول</span>
            </button>
            <button
              onClick={() => setActiveTab('image')}
              className={`flex items-center gap-2 px-3 py-1.5 rounded-lg text-xs font-bold transition cursor-pointer ${
                activeTab === 'image' ? 'bg-blue-600 text-white shadow-md' : 'text-slate-400 hover:bg-slate-700 hover:text-white'
              }`}
            >
              <ImageIcon className="w-4 h-4" />
              <span>إدراج صورة</span>
            </button>
          </div>

          <button onClick={onClose} className="text-slate-400 hover:text-white p-1.5 rounded-lg hover:bg-slate-700/80 transition cursor-pointer">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 sm:p-5 overflow-y-auto space-y-5 flex-1">
          {activeTab === 'table' && (
            <div className="space-y-5">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                <div className="space-y-4">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-bold text-slate-200 flex items-center gap-1.5">
                      <Sliders className="w-3.5 h-3.5 text-blue-400" />
                      <span>تحديد أبعاد الجدول:</span>
                    </span>
                    <span className="text-xs font-mono font-bold px-2 py-0.5 rounded-full bg-blue-950 text-blue-300 border border-blue-800/60">
                      {activeCols} أعمدة × {activeRows} صفوف
                    </span>
                  </div>

                  <div 
                    className="grid gap-1 p-2.5 bg-slate-950 rounded-xl border border-slate-800 justify-center cursor-pointer"
                    style={{ gridTemplateColumns: `repeat(${maxGridCols}, minmax(0, 1fr))` }}
                    onMouseLeave={() => { setHoveredRows(0); setHoveredCols(0); }}
                  >
                    {Array.from({ length: maxGridRows }).map((_, rIndex) => {
                      const r = rIndex + 1;
                      return Array.from({ length: maxGridCols }).map((_, cIndex) => {
                        const c = cIndex + 1;
                        const isSelected = r <= activeRows && c <= activeCols;
                        return (
                          <div
                            key={`${r}-${c}`}
                            onMouseEnter={() => { setHoveredRows(r); setHoveredCols(c); }}
                            onClick={() => { setRows(r); setCols(c); }}
                            className={`w-6 h-6 sm:w-7 sm:h-7 rounded-md border transition-all ${
                              isSelected ? 'bg-blue-600/50 border-blue-400' : 'bg-slate-900/80 border-slate-800'
                            }`}
                          />
                        );
                      });
                    })}
                  </div>
                </div>

                <div className="space-y-4">
                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-200 block">نمط حدود الجدول:</label>
                    <select
                      value={tableBorderStyle}
                      onChange={(e) => setTableBorderStyle(e.target.value as any)}
                      className="w-full bg-slate-950 text-slate-100 border border-slate-700 rounded-xl px-3 py-1.5 text-xs outline-none"
                    >
                      <option value="solid">صلب (Solid)</option>
                      <option value="dashed">متقطع (Dashed)</option>
                      <option value="dotted">منقط (Dotted)</option>
                      <option value="double">مزدوج (Double)</option>
                      <option value="none">بدون حدود (None)</option>
                    </select>
                  </div>
                </div>
              </div>

              <button
                onClick={handleConfirmTable}
                className="w-full flex items-center justify-center gap-2 py-3 bg-blue-600 hover:bg-blue-500 text-white rounded-xl font-bold text-xs shadow-lg transition cursor-pointer"
              >
                <Plus className="w-4 h-4" />
                <span>إدراج الجدول بالخصائص المختارة</span>
              </button>
            </div>
          )}

          {activeTab === 'image' && (
            <div className="space-y-5">
              <div className="space-y-4">
                <input type="file" ref={fileInputRef} onChange={handleFileUpload} accept="image/*" className="hidden" />
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="w-full py-2.5 px-3 bg-slate-800 hover:bg-slate-700 border border-slate-700 rounded-xl flex items-center justify-center gap-2 text-xs font-bold text-blue-400 transition cursor-pointer"
                >
                  <Upload className="w-4 h-4" />
                  <span>رفع صورة من الجهاز</span>
                </button>

                <div className="relative">
                  <LinkIcon className="w-3.5 h-3.5 absolute right-3 top-3 text-slate-500" />
                  <input
                    type="url"
                    placeholder="https://example.com/image.jpg"
                    value={imgUrl}
                    onChange={(e) => setImgUrl(e.target.value)}
                    className="w-full bg-slate-950 text-slate-100 border border-slate-700 rounded-xl pr-9 pl-3 py-2 text-xs outline-none"
                  />
                </div>
              </div>

              <button
                onClick={handleConfirmImage}
                className="w-full flex items-center justify-center gap-2 py-3 bg-blue-600 hover:bg-blue-500 text-white rounded-xl font-bold text-xs shadow-lg transition cursor-pointer"
              >
                <Plus className="w-4 h-4" />
                <span>إدراج الصورة بالمستند</span>
              </button>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

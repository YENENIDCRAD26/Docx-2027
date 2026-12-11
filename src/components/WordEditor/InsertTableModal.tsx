import React, { useState } from 'react';
import { 
  Table as TableIcon, 
  X, 
  Plus, 
  Minus, 
  Eye, 
  Check, 
  Sliders, 
  Palette, 
  Sparkles,
  Maximize2
} from 'lucide-react';

export interface TableInsertOptions {
  padding: number; // e.g. 4, 8, 12, 16
  borderStyle: 'solid' | 'dashed' | 'dotted' | 'double' | 'none';
  borderColor: string;
  borderWidth: number; // 1, 2, 3
  hasHeaderRow: boolean;
  zebraStripes: boolean;
  headerBgColor: string;
}

interface InsertTableModalProps {
  isOpen: boolean;
  onClose: () => void;
  onInsert: (rows: number, cols: number, options?: TableInsertOptions) => void;
}

export const InsertTableModal: React.FC<InsertTableModalProps> = ({
  isOpen,
  onClose,
  onInsert,
}) => {
  const [rows, setRows] = useState<number>(3);
  const [cols, setCols] = useState<number>(3);
  const [hoveredRows, setHoveredRows] = useState<number>(0);
  const [hoveredCols, setHoveredCols] = useState<number>(0);

  // Table Design Options
  const [padding, setPadding] = useState<number>(8); // 4, 8, 12, 16
  const [borderStyle, setBorderStyle] = useState<'solid' | 'dashed' | 'dotted' | 'double' | 'none'>('solid');
  const [borderColor, setBorderColor] = useState<string>('#cbd5e1');
  const [borderWidth, setBorderWidth] = useState<number>(1);
  const [hasHeaderRow, setHasHeaderRow] = useState<boolean>(true);
  const [zebraStripes, setZebraStripes] = useState<boolean>(false);
  const [headerBgColor, setHeaderBgColor] = useState<string>('#f1f5f9');

  if (!isOpen) return null;

  // Visual grid dimensions (8 rows x 8 cols)
  const maxGridRows = 8;
  const maxGridCols = 8;

  const activeRows = hoveredRows || rows;
  const activeCols = hoveredCols || cols;

  const handleCellClick = (r: number, c: number) => {
    setRows(r);
    setCols(c);
  };

  const handleConfirm = () => {
    onInsert(rows, cols, {
      padding,
      borderStyle,
      borderColor,
      borderWidth,
      hasHeaderRow,
      zebraStripes,
      headerBgColor,
    });
    onClose();
  };

  // Color Swatches
  const colorSwatches = [
    { name: 'رمادي قياسي', hex: '#cbd5e1' },
    { name: 'رمادي داكن', hex: '#94a3b8' },
    { name: 'أزرق كحلي', hex: '#1e3a8a' },
    { name: 'أزرق ملكي', hex: '#2563eb' },
    { name: 'أخضر زمردي', hex: '#059669' },
    { name: 'أحمر عنابي', hex: '#b91c1c' },
    { name: 'أسود داكن', hex: '#334155' },
  ];

  // Header Colors
  const headerColors = [
    { name: 'رمادي فاتح', hex: '#f1f5f9' },
    { name: 'رمادي هادئ', hex: '#e2e8f0' },
    { name: 'أزرق فاتح', hex: '#dbeafe' },
    { name: 'أخضر هادئ', hex: '#dcfce7' },
    { name: 'كحلي داكن', hex: '#1e3a8a' },
  ];

  // Border Style Options
  const borderStyles: Array<{ id: 'solid' | 'dashed' | 'dotted' | 'double' | 'none'; label: string }> = [
    { id: 'solid', label: 'صلب (Solid)' },
    { id: 'dashed', label: 'متقطع (Dashed)' },
    { id: 'dotted', label: 'منقط (Dotted)' },
    { id: 'double', label: 'مزدوج (Double)' },
    { id: 'none', label: 'بدون حدود (None)' },
  ];

  // Padding Options
  const paddingOptions = [
    { value: 4, label: 'ضيق (4px)' },
    { value: 8, label: 'عادي (8px)' },
    { value: 12, label: 'مريح (12px)' },
    { value: 16, label: 'واسع (16px)' },
  ];

  // Render max 4x4 preview in modal to fit gracefully while demonstrating exact styling
  const previewDisplayRows = Math.min(activeRows, 5);
  const previewDisplayCols = Math.min(activeCols, 5);

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/60 backdrop-blur-sm select-none p-3" dir="rtl">
      <div className="bg-slate-900 border border-slate-700 rounded-2xl shadow-2xl w-full max-w-2xl max-h-[92vh] flex flex-col overflow-hidden text-slate-100 animate-in fade-in zoom-in duration-150">
        
        {/* Modal Header */}
        <div className="flex items-center justify-between px-5 py-3.5 bg-slate-800/90 border-b border-slate-700/80 shrink-0">
          <div className="flex items-center gap-2.5 text-blue-400 font-bold text-sm">
            <div className="w-7 h-7 rounded-lg bg-blue-600/20 flex items-center justify-center border border-blue-500/30">
              <TableIcon className="w-4 h-4 text-blue-400" />
            </div>
            <div>
              <span className="block leading-tight text-white font-extrabold">إدراج جدول وتنسيق الخلايا</span>
              <span className="text-[10px] text-slate-400 font-normal">حدد الأبعاد وخصائص الحدود والتباعد مع معاينة حية فورية</span>
            </div>
          </div>
          <button 
            onClick={onClose}
            className="text-slate-400 hover:text-white p-1.5 rounded-lg hover:bg-slate-700/80 transition cursor-pointer"
            title="إغلاق النافذة"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Modal Content - Two Column Responsive Layout */}
        <div className="p-4 sm:p-5 overflow-y-auto space-y-5 flex-1 scrollbar-thin">
          
          <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
            
            {/* COLUMN 1: Dimensions Grid & Manual Controls */}
            <div className="space-y-4">
              
              <div className="flex items-center justify-between">
                <span className="text-xs font-bold text-slate-200 flex items-center gap-1.5">
                  <Sliders className="w-3.5 h-3.5 text-blue-400" />
                  <span>تحديد أبعاد الجدول:</span>
                </span>
                <span className="text-xs font-mono font-bold px-2 py-0.5 rounded-full bg-blue-950 text-blue-300 border border-blue-800/60 shadow-inner">
                  {activeCols} أعمدة × {activeRows} صفوف
                </span>
              </div>

              {/* Interactive Grid (8x8) */}
              <div 
                className="grid gap-1 p-2.5 bg-slate-950 rounded-xl border border-slate-800 justify-center cursor-pointer shadow-inner"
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
                        onClick={() => handleCellClick(r, c)}
                        className={`w-6 h-6 sm:w-7 sm:h-7 rounded-md border transition-all duration-75 ${
                          isSelected
                            ? 'bg-blue-600/50 border-blue-400 shadow-xs shadow-blue-500/30 scale-[1.02]'
                            : 'bg-slate-900/80 border-slate-800 hover:border-slate-600'
                        }`}
                        title={`${c} أعمدة × ${r} صفوف`}
                      />
                    );
                  });
                })}
              </div>

              <p className="text-[10.5px] text-center text-slate-400">
                مرر المؤشر لتحديد الأبعاد أو استخدم أدوات التحكم أدناه
              </p>

              {/* Direct Numerical Controls */}
              <div className="grid grid-cols-2 gap-2 text-xs">
                {/* Columns */}
                <div className="bg-slate-800/60 p-2 rounded-xl border border-slate-700/60 flex items-center justify-between">
                  <span className="text-slate-300 font-medium text-[11px]">الأعمدة:</span>
                  <div className="flex items-center gap-1.5">
                    <button 
                      type="button"
                      onClick={() => setCols(Math.max(1, cols - 1))}
                      className="p-1 bg-slate-700 hover:bg-slate-600 rounded-lg text-slate-200 transition cursor-pointer"
                    >
                      <Minus className="w-3 h-3" />
                    </button>
                    <span className="w-5 text-center font-mono font-bold text-blue-300 text-xs">{cols}</span>
                    <button 
                      type="button"
                      onClick={() => setCols(Math.min(20, cols + 1))}
                      className="p-1 bg-slate-700 hover:bg-slate-600 rounded-lg text-slate-200 transition cursor-pointer"
                    >
                      <Plus className="w-3 h-3" />
                    </button>
                  </div>
                </div>

                {/* Rows */}
                <div className="bg-slate-800/60 p-2 rounded-xl border border-slate-700/60 flex items-center justify-between">
                  <span className="text-slate-300 font-medium text-[11px]">الصفوف:</span>
                  <div className="flex items-center gap-1.5">
                    <button 
                      type="button"
                      onClick={() => setRows(Math.max(1, rows - 1))}
                      className="p-1 bg-slate-700 hover:bg-slate-600 rounded-lg text-slate-200 transition cursor-pointer"
                    >
                      <Minus className="w-3 h-3" />
                    </button>
                    <span className="w-5 text-center font-mono font-bold text-blue-300 text-xs">{rows}</span>
                    <button 
                      type="button"
                      onClick={() => setRows(Math.min(50, rows + 1))}
                      className="p-1 bg-slate-700 hover:bg-slate-600 rounded-lg text-slate-200 transition cursor-pointer"
                    >
                      <Plus className="w-3 h-3" />
                    </button>
                  </div>
                </div>
              </div>

              {/* Cell Padding Selection (تباعد الخلايا) */}
              <div className="space-y-1.5">
                <label className="text-xs font-bold text-slate-200 block">
                  تباعد الخلايا (Cell Padding):
                </label>
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-1.5">
                  {paddingOptions.map((opt) => (
                    <button
                      key={opt.value}
                      type="button"
                      onClick={() => setPadding(opt.value)}
                      className={`py-1.5 px-2 rounded-lg text-[11px] font-bold border transition text-center cursor-pointer ${
                        padding === opt.value
                          ? 'bg-blue-600 text-white border-blue-400 shadow-xs'
                          : 'bg-slate-800/80 text-slate-300 border-slate-700 hover:bg-slate-700'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>
              </div>

            </div>

            {/* COLUMN 2: Border Styling & Options */}
            <div className="space-y-4">
              
              {/* Border Style Option */}
              <div className="space-y-1.5">
                <label className="text-xs font-bold text-slate-200 block">
                  نمط حدود الجدول (Border Style):
                </label>
                <select
                  value={borderStyle}
                  onChange={(e) => setBorderStyle(e.target.value as any)}
                  className="w-full bg-slate-950 text-slate-100 border border-slate-700 rounded-xl px-3 py-1.5 text-xs outline-none focus:border-blue-500 cursor-pointer"
                >
                  {borderStyles.map((s) => (
                    <option key={s.id} value={s.id}>
                      {s.label}
                    </option>
                  ))}
                </select>
              </div>

              {/* Border Color & Width */}
              <div className="grid grid-cols-2 gap-3">
                
                {/* Color Swatches */}
                <div className="space-y-1.5">
                  <label className="text-[11px] font-bold text-slate-300 block flex items-center gap-1">
                    <Palette className="w-3 h-3 text-amber-400" />
                    <span>لون الحدود:</span>
                  </label>
                  <div className="flex items-center gap-1.5 flex-wrap">
                    {colorSwatches.map((swatch) => (
                      <button
                        key={swatch.hex}
                        type="button"
                        onClick={() => setBorderColor(swatch.hex)}
                        className={`w-5 h-5 rounded-full border transition transform active:scale-95 cursor-pointer ${
                          borderColor === swatch.hex
                            ? 'ring-2 ring-blue-400 ring-offset-2 ring-offset-slate-900 scale-110'
                            : 'border-white/20 hover:scale-105'
                        }`}
                        style={{ backgroundColor: swatch.hex }}
                        title={swatch.name}
                      />
                    ))}
                    <input
                      type="color"
                      value={borderColor}
                      onChange={(e) => setBorderColor(e.target.value)}
                      className="w-5 h-5 rounded cursor-pointer bg-transparent border-none p-0"
                      title="لون مخصص"
                    />
                  </div>
                </div>

                {/* Border Width */}
                <div className="space-y-1.5">
                  <label className="text-[11px] font-bold text-slate-300 block">
                    سُمك الحدود:
                  </label>
                  <div className="flex items-center gap-1">
                    {[1, 2, 3].map((w) => (
                      <button
                        key={w}
                        type="button"
                        onClick={() => setBorderWidth(w)}
                        className={`flex-1 py-1 rounded-lg text-xs font-bold border transition cursor-pointer ${
                          borderWidth === w
                            ? 'bg-blue-600 text-white border-blue-400'
                            : 'bg-slate-800 text-slate-300 border-slate-700 hover:bg-slate-700'
                        }`}
                      >
                        {w}px
                      </button>
                    ))}
                  </div>
                </div>

              </div>

              {/* Extra Features (Header Row & Zebra Stripes) */}
              <div className="bg-slate-800/40 p-3 rounded-xl border border-slate-700/60 space-y-2.5">
                
                {/* Header Row Toggle */}
                <div className="flex items-center justify-between">
                  <label className="text-xs text-slate-200 font-semibold flex items-center gap-2 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={hasHeaderRow}
                      onChange={(e) => setHasHeaderRow(e.target.checked)}
                      className="w-3.5 h-3.5 rounded accent-blue-600 cursor-pointer"
                    />
                    <span>صف رأس مميز (Header Row)</span>
                  </label>

                  {hasHeaderRow && (
                    <div className="flex items-center gap-1">
                      {headerColors.map((hc) => (
                        <button
                          key={hc.hex}
                          type="button"
                          onClick={() => setHeaderBgColor(hc.hex)}
                          className={`w-4 h-4 rounded-full border transition cursor-pointer ${
                            headerBgColor === hc.hex ? 'ring-2 ring-blue-400 scale-110' : 'border-white/20'
                          }`}
                          style={{ backgroundColor: hc.hex }}
                          title={hc.name}
                        />
                      ))}
                    </div>
                  )}
                </div>

                {/* Zebra Stripes Toggle */}
                <div className="flex items-center justify-between">
                  <label className="text-xs text-slate-200 font-semibold flex items-center gap-2 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={zebraStripes}
                      onChange={(e) => setZebraStripes(e.target.checked)}
                      className="w-3.5 h-3.5 rounded accent-blue-600 cursor-pointer"
                    />
                    <span>تظليل الصفوف التبادلية (Zebra Stripes)</span>
                  </label>
                </div>

              </div>

            </div>

          </div>

          {/* ================= LIVE PREVIEW SECTION ================= */}
          <div className="bg-slate-950 p-3.5 rounded-2xl border border-slate-800 space-y-2">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-amber-300 flex items-center gap-1.5">
                <Eye className="w-3.5 h-3.5 text-amber-400 animate-pulse" />
                <span>المعاينة الحية للجدول النهائي (Live Preview):</span>
              </span>
              <span className="text-[10px] text-slate-400 font-mono">
                {activeCols} × {activeRows} | تباعد: {padding}px | حدود: {borderStyle}
              </span>
            </div>

            {/* Simulated Document Sheet Background for Realistic Table Preview */}
            <div className="bg-white text-slate-900 p-3 rounded-xl shadow-inner overflow-x-auto min-h-[110px] flex items-center justify-center">
              <table 
                style={{ 
                  width: '100%', 
                  borderCollapse: 'collapse', 
                  border: borderStyle === 'none' ? 'none' : `${borderWidth}px ${borderStyle} ${borderColor}`,
                  direction: 'rtl'
                }}
              >
                {hasHeaderRow && (
                  <thead>
                    <tr style={{ backgroundColor: headerBgColor }}>
                      {Array.from({ length: previewDisplayCols }).map((_, cIdx) => (
                        <th 
                          key={cIdx}
                          style={{
                            border: borderStyle === 'none' ? 'none' : `${borderWidth}px ${borderStyle} ${borderColor}`,
                            padding: `${padding}px`,
                            fontWeight: 'bold',
                            textAlign: 'right',
                            fontSize: '11px',
                            color: headerBgColor === '#1e3a8a' ? '#ffffff' : '#0f172a'
                          }}
                        >
                          العمود {cIdx + 1}
                        </th>
                      ))}
                    </tr>
                  </thead>
                )}
                <tbody>
                  {Array.from({ length: previewDisplayRows }).map((_, rIdx) => {
                    const rowNum = rIdx + 1;
                    const isEven = rowNum % 2 === 0;
                    const rowBg = zebraStripes && isEven ? '#f8fafc' : '#ffffff';
                    return (
                      <tr key={rIdx} style={{ backgroundColor: rowBg }}>
                        {Array.from({ length: previewDisplayCols }).map((_, cIdx) => (
                          <td 
                            key={cIdx}
                            style={{
                              border: borderStyle === 'none' ? 'none' : `${borderWidth}px ${borderStyle} ${borderColor}`,
                              padding: `${padding}px`,
                              textAlign: 'right',
                              fontSize: '10.5px',
                              color: '#334155'
                            }}
                          >
                            بيان {rowNum}-{cIdx + 1}
                          </td>
                        ))}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            
            {(activeRows > 5 || activeCols > 5) && (
              <p className="text-[10px] text-slate-400 text-center font-mono">
                * المعاينة الحية تعرض أبعاد حتى 5×5 للمعاينة البصرية، بينما سيعتمد الجدول المندرج أبعادك الفعلية ({activeCols}×{activeRows}).
              </p>
            )}
          </div>

          {/* Confirm Button */}
          <button
            onClick={handleConfirm}
            className="w-full flex items-center justify-center gap-2 py-3 bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 text-white rounded-xl font-bold text-xs shadow-lg shadow-blue-600/30 transition cursor-pointer active:scale-[0.99]"
          >
            <Plus className="w-4 h-4" />
            <span>إدراج الجدول بالمستند بالأنماط المختارة</span>
          </button>

        </div>
      </div>
    </div>
  );
};







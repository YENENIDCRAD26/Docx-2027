import React, { useState, useMemo } from 'react';
import { 
  BarChart, 
  Bar, 
  LineChart, 
  Line, 
  PieChart, 
  Pie, 
  Cell, 
  AreaChart, 
  Area, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  Legend, 
  ResponsiveContainer 
} from 'recharts';
import { 
  BarChart3, 
  PieChart as PieChartIcon, 
  LineChart as LineChartIcon, 
  AreaChart as AreaChartIcon, 
  X, 
  Check, 
  Palette, 
  Sparkles, 
  Table, 
  Layers, 
  HelpCircle,
  Plus
} from 'lucide-react';
import { ExcelSheet, SheetChart, SheetChartDataPoint } from '../../types';
import { extractChartDataFromRange } from './ExcelChartOverlay';

interface ExcelChartModalProps {
  isOpen: boolean;
  onClose: () => void;
  sheet: ExcelSheet;
  selectedRange?: { start: string; end: string } | null;
  selectedCell?: string;
  onInsertChart: (chart: SheetChart) => void;
  onInjectSampleData?: () => void;
}

const COLOR_PALETTES: Record<string, { name: string; colors: string[] }> = {
  emerald: {
    name: 'زمردي كلاسيكي',
    colors: ['#10b981', '#059669', '#34d399', '#6ee7b7', '#047857', '#a7f3d0']
  },
  blue: {
    name: 'أزرق ملكي',
    colors: ['#3b82f6', '#2563eb', '#60a5fa', '#1d4ed8', '#93c5fd', '#1e40af']
  },
  amber: {
    name: 'ذهبي / برتقالي',
    colors: ['#f59e0b', '#d97706', '#fbbf24', '#b45309', '#fcd34d', '#78350f']
  },
  purple: {
    name: 'أرجواني ملكي',
    colors: ['#8b5cf6', '#7c3aed', '#a78bfa', '#6d28d9', '#c4b5fd', '#5b21b6']
  },
  rose: {
    name: 'وردي / قرمزي',
    colors: ['#f43f5e', '#e11d48', '#fb7185', '#be123c', '#fda4af', '#9f1239']
  }
};

export const ExcelChartModal: React.FC<ExcelChartModalProps> = ({
  isOpen,
  onClose,
  sheet,
  selectedRange,
  selectedCell = 'A1',
  onInsertChart,
  onInjectSampleData
}) => {
  // Determine default range based on active selection or sheet contents
  const initialRange = useMemo(() => {
    if (selectedRange && selectedRange.start && selectedRange.end) {
      return `${selectedRange.start}:${selectedRange.end}`;
    }
    // Try to auto-detect filled range (like A1:B6)
    const hasA2 = !!sheet?.data?.['A2']?.value;
    const hasB2 = !!sheet?.data?.['B2']?.value;
    if (hasA2 && hasB2) {
      let maxR = 2;
      while (maxR <= 20 && (sheet.data[`A${maxR}`]?.value || sheet.data[`B${maxR}`]?.value)) {
        maxR++;
      }
      return `A1:B${maxR - 1}`;
    }
    return 'A1:B6';
  }, [selectedRange, sheet]);

  const [rangeInput, setRangeInput] = useState<string>(initialRange);
  const [chartType, setChartType] = useState<'column' | 'pie' | 'line' | 'area'>('column');
  const [chartTitle, setChartTitle] = useState<string>('مخطط بياني تحليلي');
  const [paletteKey, setPaletteKey] = useState<string>('emerald');

  // Keep range updated when modal opens with new selection
  React.useEffect(() => {
    if (isOpen) {
      setRangeInput(initialRange);
      // Auto-set title if header exists
      const parts = initialRange.toUpperCase().split(':');
      if (parts.length === 2) {
        const col2 = parts[1].replace(/\d+/, '');
        const headerCell = sheet?.data?.[`${col2}1`]?.value || sheet?.data?.[`${parts[0]}`]?.value;
        if (headerCell && typeof headerCell === 'string' && headerCell.trim() && isNaN(Number(headerCell))) {
          setChartTitle(`مخطط ${headerCell.trim()}`);
        } else {
          setChartTitle(chartType === 'pie' ? 'مخطط دائري للبيانات' : 'مخطط بياني للأعمدة');
        }
      }
    }
  }, [isOpen, initialRange]);

  const activeColors = COLOR_PALETTES[paletteKey]?.colors || COLOR_PALETTES.emerald.colors;

  // Extract data from current range
  const chartData: SheetChartDataPoint[] = useMemo(() => {
    try {
      return extractChartDataFromRange(sheet, rangeInput.trim());
    } catch {
      return [];
    }
  }, [sheet, rangeInput]);

  if (!isOpen) return null;

  const handleApply = () => {
    const finalData = chartData.length > 0 
      ? chartData 
      : [{ name: 'عنصر 1', value: 100 }, { name: 'عنصر 2', value: 75 }, { name: 'عنصر 3', value: 50 }];

    const newChart: SheetChart = {
      id: `chart_${Date.now()}`,
      type: chartType,
      title: chartTitle.trim() || (chartType === 'pie' ? 'مخطط دائري للبيانات' : 'مخطط بياني عمودي'),
      range: rangeInput.toUpperCase().trim(),
      x: 80 + ((sheet.charts?.length || 0) % 4) * 35,
      y: 90 + ((sheet.charts?.length || 0) % 4) * 30,
      width: chartType === 'pie' ? 440 : 460,
      height: 290,
      data: finalData,
      color: paletteKey,
    };

    onInsertChart(newChart);
    onClose();
  };

  return (
    <div 
      className="fixed inset-0 z-[150] bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-3 animate-in fade-in"
      dir="rtl"
      onClick={onClose}
    >
      <div 
        className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-2xl overflow-hidden flex flex-col max-h-[92vh] animate-in zoom-in-95 duration-150"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-5 py-3.5 bg-gradient-to-r from-emerald-600 via-teal-600 to-emerald-700 text-white flex items-center justify-between shadow-sm">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-white/20 backdrop-blur-xs flex items-center justify-center text-white shadow-xs">
              <BarChart3 className="w-4 h-4" />
            </div>
            <div>
              <h3 className="font-bold text-sm">أداة توليد الرسوم والمخططات البيانية (Recharts)</h3>
              <p className="text-[11px] text-emerald-100">تحويل نطاق خلايا إكسل إلى مخطط عمودي أو دائري تفاعلي</p>
            </div>
          </div>
          <button 
            onClick={onClose}
            className="w-7 h-7 rounded-lg bg-white/10 hover:bg-white/25 flex items-center justify-center text-white transition cursor-pointer"
            title="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Modal Body */}
        <div className="p-5 overflow-y-auto space-y-4 flex-1">
          {/* Top row: Type selection & Range */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
            {/* Chart Type Selector */}
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1.5 flex items-center gap-1.5">
                <Layers className="w-3.5 h-3.5 text-emerald-600" />
                <span>نوع المخطط البياني:</span>
              </label>
              <div className="grid grid-cols-2 gap-2">
                <button
                  type="button"
                  onClick={() => setChartType('column')}
                  className={`p-2 rounded-xl border flex items-center gap-2 transition cursor-pointer text-xs font-bold ${
                    chartType === 'column'
                      ? 'border-emerald-600 bg-emerald-50/80 text-emerald-900 shadow-xs ring-1 ring-emerald-500'
                      : 'border-slate-200 bg-white hover:bg-slate-50 text-slate-700'
                  }`}
                >
                  <div className={`p-1.5 rounded-lg ${chartType === 'column' ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-600'}`}>
                    <BarChart3 className="w-4 h-4" />
                  </div>
                  <div className="text-right">
                    <div className="leading-tight">مخطط عمودي</div>
                    <div className="text-[10px] text-slate-500 font-normal">أعمدة رأسية (Column)</div>
                  </div>
                </button>

                <button
                  type="button"
                  onClick={() => setChartType('pie')}
                  className={`p-2 rounded-xl border flex items-center gap-2 transition cursor-pointer text-xs font-bold ${
                    chartType === 'pie'
                      ? 'border-emerald-600 bg-emerald-50/80 text-emerald-900 shadow-xs ring-1 ring-emerald-500'
                      : 'border-slate-200 bg-white hover:bg-slate-50 text-slate-700'
                  }`}
                >
                  <div className={`p-1.5 rounded-lg ${chartType === 'pie' ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-600'}`}>
                    <PieChartIcon className="w-4 h-4" />
                  </div>
                  <div className="text-right">
                    <div className="leading-tight">مخطط دائري</div>
                    <div className="text-[10px] text-slate-500 font-normal">قطاع نسبي (Pie)</div>
                  </div>
                </button>

                <button
                  type="button"
                  onClick={() => setChartType('line')}
                  className={`p-2 rounded-xl border flex items-center gap-2 transition cursor-pointer text-xs font-bold ${
                    chartType === 'line'
                      ? 'border-emerald-600 bg-emerald-50/80 text-emerald-900 shadow-xs ring-1 ring-emerald-500'
                      : 'border-slate-200 bg-white hover:bg-slate-50 text-slate-700'
                  }`}
                >
                  <div className={`p-1.5 rounded-lg ${chartType === 'line' ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-600'}`}>
                    <LineChartIcon className="w-4 h-4" />
                  </div>
                  <div className="text-right">
                    <div className="leading-tight">مخطط خطي</div>
                    <div className="text-[10px] text-slate-500 font-normal">خط بياني (Line)</div>
                  </div>
                </button>

                <button
                  type="button"
                  onClick={() => setChartType('area')}
                  className={`p-2 rounded-xl border flex items-center gap-2 transition cursor-pointer text-xs font-bold ${
                    chartType === 'area'
                      ? 'border-emerald-600 bg-emerald-50/80 text-emerald-900 shadow-xs ring-1 ring-emerald-500'
                      : 'border-slate-200 bg-white hover:bg-slate-50 text-slate-700'
                  }`}
                >
                  <div className={`p-1.5 rounded-lg ${chartType === 'area' ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-600'}`}>
                    <AreaChartIcon className="w-4 h-4" />
                  </div>
                  <div className="text-right">
                    <div className="leading-tight">مخطط مساحي</div>
                    <div className="text-[10px] text-slate-500 font-normal">تدرج مساحة (Area)</div>
                  </div>
                </button>
              </div>
            </div>

            {/* Range & Title Controls */}
            <div className="space-y-2.5">
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1 flex items-center justify-between">
                  <span className="flex items-center gap-1.5">
                    <Table className="w-3.5 h-3.5 text-blue-600" />
                    <span>نطاق الخلايا المحدد (Range):</span>
                  </span>
                  {selectedRange && (
                    <button
                      type="button"
                      onClick={() => setRangeInput(`${selectedRange.start}:${selectedRange.end}`)}
                      className="text-[10px] text-emerald-700 hover:underline font-bold"
                    >
                      استخدام التحديد الحالي ({selectedRange.start}:{selectedRange.end})
                    </button>
                  )}
                </label>
                <div className="relative">
                  <input
                    type="text"
                    value={rangeInput}
                    onChange={(e) => setRangeInput(e.target.value)}
                    placeholder="مثال: A1:B6 أو B2:C10"
                    className="w-full text-xs font-mono px-3 py-2 bg-slate-50 border border-slate-300 rounded-xl focus:bg-white focus:outline-none focus:border-emerald-500 focus:ring-1 focus:ring-emerald-500 transition uppercase"
                  />
                  <span className="absolute left-2.5 top-1/2 -translate-y-1/2 text-[10px] text-slate-400 font-mono">
                    {chartData.length} عناصر
                  </span>
                </div>
                <p className="text-[10px] text-slate-500 mt-0.5">
                  العمود الأول للتسميات، والعمود الثاني للقيم الرقمية.
                </p>
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  عنوان المخطط:
                </label>
                <input
                  type="text"
                  value={chartTitle}
                  onChange={(e) => setChartTitle(e.target.value)}
                  placeholder="أدخل عنواناً للمخطط البياني..."
                  className="w-full text-xs px-3 py-1.5 bg-slate-50 border border-slate-300 rounded-xl focus:bg-white focus:outline-none focus:border-emerald-500 focus:ring-1 focus:ring-emerald-500 transition"
                />
              </div>

              {/* Color Palette */}
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1 flex items-center gap-1">
                  <Palette className="w-3.5 h-3.5 text-purple-600" />
                  <span>نظام الألوان:</span>
                </label>
                <div className="flex items-center gap-2">
                  {Object.keys(COLOR_PALETTES).map((pKey) => {
                    const pal = COLOR_PALETTES[pKey];
                    const isSelected = paletteKey === pKey;
                    return (
                      <button
                        key={pKey}
                        type="button"
                        onClick={() => setPaletteKey(pKey)}
                        className={`group relative flex items-center gap-0.5 p-1 rounded-lg border transition ${
                          isSelected ? 'border-slate-800 bg-slate-100 ring-1 ring-slate-800' : 'border-slate-200 hover:border-slate-300'
                        }`}
                        title={pal.name}
                      >
                        <span 
                          className="w-4 h-4 rounded-full border border-black/10 inline-block shadow-2xs" 
                          style={{ backgroundColor: pal.colors[0] }} 
                        />
                        <span 
                          className="w-3 h-3 rounded-full border border-black/10 inline-block -mr-1" 
                          style={{ backgroundColor: pal.colors[1] }} 
                        />
                      </button>
                    );
                  })}
                  <span className="text-[11px] text-slate-500 font-medium mr-1">
                    {COLOR_PALETTES[paletteKey]?.name}
                  </span>
                </div>
              </div>
            </div>
          </div>

          {/* Interactive Live Preview Box */}
          <div className="bg-slate-50 border border-slate-200 rounded-2xl p-3 relative">
            <div className="flex items-center justify-between mb-2 pb-1.5 border-b border-slate-200">
              <span className="text-xs font-bold text-slate-700 flex items-center gap-1.5">
                <Sparkles className="w-3.5 h-3.5 text-emerald-600" />
                <span>معاينة حية للمخطط (Live Recharts Preview):</span>
              </span>
              <span className="text-[10px] font-mono text-slate-500 bg-white px-2 py-0.5 rounded border border-slate-200">
                {rangeInput}
              </span>
            </div>

            <div className="w-full h-56 bg-white rounded-xl border border-slate-200 p-2 shadow-xs">
              {chartData.length === 0 ? (
                <div className="w-full h-full flex flex-col items-center justify-center gap-2 text-center p-4">
                  <div className="w-10 h-10 rounded-full bg-amber-50 border border-amber-200 flex items-center justify-center text-amber-600">
                    <HelpCircle className="w-5 h-5" />
                  </div>
                  <div>
                    <p className="text-xs font-bold text-slate-700">لم يتم العثور على بيانات رقمية في النطاق ({rangeInput})</p>
                    <p className="text-[11px] text-slate-500 mt-0.5">
                      تأكد من تحديد عمودين: الأول للأسماء والثاني للأرقام.
                    </p>
                  </div>
                  {onInjectSampleData && (
                    <button
                      type="button"
                      onClick={() => {
                        onInjectSampleData();
                        setRangeInput('A1:B5');
                        setChartTitle('إحصائية مبيعات المنتجات');
                      }}
                      className="mt-1 px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-xs font-bold flex items-center gap-1.5 transition cursor-pointer shadow-xs active:scale-95"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>إدراج بيانات تجريبية في الورقة (A1:B5)</span>
                    </button>
                  )}
                </div>
              ) : (
                <ResponsiveContainer width="100%" height="100%" minHeight={180}>
                  {chartType === 'pie' ? (
                    <PieChart margin={{ top: 10, right: 10, left: 10, bottom: 10 }}>
                      <Tooltip 
                        contentStyle={{ backgroundColor: '#1e293b', borderRadius: '8px', border: 'none', color: '#fff', fontSize: '12px' }}
                      />
                      <Legend wrapperStyle={{ fontSize: '11px', paddingTop: '4px' }} />
                      <Pie
                        data={chartData}
                        dataKey="value"
                        nameKey="name"
                        cx="50%"
                        cy="50%"
                        outerRadius={75}
                        innerRadius={32}
                        paddingAngle={3}
                        label={({ name, percent }: { name?: string; percent?: number }) => `${name || ''}: ${((percent || 0) * 100).toFixed(0)}%`}
                      >
                        {chartData.map((_, index) => (
                          <Cell key={`cell-${index}`} fill={activeColors[index % activeColors.length]} />
                        ))}
                      </Pie>
                    </PieChart>
                  ) : chartType === 'line' ? (
                    <LineChart data={chartData} margin={{ top: 10, right: 20, left: 0, bottom: 15 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                      <XAxis dataKey="name" tick={{ fontSize: 11, fill: '#64748b' }} />
                      <YAxis tick={{ fontSize: 11, fill: '#64748b' }} />
                      <Tooltip 
                        contentStyle={{ backgroundColor: '#1e293b', borderRadius: '8px', border: 'none', color: '#fff', fontSize: '12px' }}
                      />
                      <Legend wrapperStyle={{ fontSize: '11px', paddingTop: '4px' }} />
                      <Line 
                        type="monotone" 
                        dataKey="value" 
                        name="القيمة" 
                        stroke={activeColors[0]} 
                        strokeWidth={2.5} 
                        dot={{ r: 4, fill: activeColors[0] }} 
                      />
                    </LineChart>
                  ) : chartType === 'area' ? (
                    <AreaChart data={chartData} margin={{ top: 10, right: 20, left: 0, bottom: 15 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                      <XAxis dataKey="name" tick={{ fontSize: 11, fill: '#64748b' }} />
                      <YAxis tick={{ fontSize: 11, fill: '#64748b' }} />
                      <Tooltip 
                        contentStyle={{ backgroundColor: '#1e293b', borderRadius: '8px', border: 'none', color: '#fff', fontSize: '12px' }}
                      />
                      <Legend wrapperStyle={{ fontSize: '11px', paddingTop: '4px' }} />
                      <Area 
                        type="monotone" 
                        dataKey="value" 
                        name="القيمة" 
                        stroke={activeColors[0]} 
                        fill={activeColors[0]} 
                        fillOpacity={0.25} 
                      />
                    </AreaChart>
                  ) : (
                    <BarChart data={chartData} margin={{ top: 10, right: 20, left: 0, bottom: 15 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                      <XAxis dataKey="name" tick={{ fontSize: 11, fill: '#64748b' }} />
                      <YAxis tick={{ fontSize: 11, fill: '#64748b' }} />
                      <Tooltip 
                        contentStyle={{ backgroundColor: '#1e293b', borderRadius: '8px', border: 'none', color: '#fff', fontSize: '12px' }}
                      />
                      <Legend wrapperStyle={{ fontSize: '11px', paddingTop: '4px' }} />
                      <Bar 
                        dataKey="value" 
                        name="القيمة" 
                        fill={activeColors[0]} 
                        radius={[4, 4, 0, 0]}
                      >
                        {chartData.map((_, index) => (
                          <Cell key={`cell-${index}`} fill={activeColors[index % activeColors.length]} />
                        ))}
                      </Bar>
                    </BarChart>
                  )}
                </ResponsiveContainer>
              )}
            </div>
          </div>
        </div>

        {/* Footer Actions */}
        <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-between">
          <div className="text-[11px] text-slate-500">
            يمكنك سحب وتغيير حجم وتعديل نوع المخطط لاحقاً مباشرة على الورقة.
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-3 py-1.5 rounded-xl border border-slate-300 text-xs font-bold text-slate-700 hover:bg-slate-100 transition cursor-pointer"
            >
              إلغاء
            </button>
            <button
              type="button"
              onClick={handleApply}
              disabled={chartData.length === 0}
              className={`px-4 py-1.5 rounded-xl text-xs font-bold flex items-center gap-1.5 transition cursor-pointer shadow-sm ${
                chartData.length > 0
                  ? 'bg-emerald-600 hover:bg-emerald-700 text-white active:scale-95'
                  : 'bg-slate-200 text-slate-400 cursor-not-allowed'
              }`}
            >
              <Check className="w-3.5 h-3.5" />
              <span>إدراج المخطط في الورقة 📊</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

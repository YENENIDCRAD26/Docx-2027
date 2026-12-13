import React from 'react';

interface TypographySlidersProps {
  letterSpacing: number;
  setLetterSpacing: (val: number) => void;
  lineSpacing: number;
  setLineSpacing: (val: number) => void;
  paragraphSpacing: number;
  setParagraphSpacing: (val: number) => void;
}

export const TypographySliders: React.FC<TypographySlidersProps> = ({
  letterSpacing, setLetterSpacing,
  lineSpacing, setLineSpacing,
  paragraphSpacing, setParagraphSpacing
}) => {
  return (
    <div className="space-y-4 p-4 bg-white dark:bg-slate-900 rounded-lg border border-slate-200 dark:border-slate-800 shadow-sm" dir="rtl">
      <div className="space-y-2">
        <div className="flex justify-between items-center text-xs font-bold text-slate-700 dark:text-slate-200">
          <span>التباعد بين الحروف</span>
          <span className="font-mono text-blue-600">{letterSpacing}px</span>
        </div>
        <input 
          type="range" 
          value={letterSpacing} 
          min={-200} 
          max={200} 
          step={10} 
          onChange={(e) => setLetterSpacing(Number(e.target.value))} 
          className="w-full accent-blue-600 cursor-pointer"
        />
      </div>
      <div className="space-y-2">
        <div className="flex justify-between items-center text-xs font-bold text-slate-700 dark:text-slate-200">
          <span>المسافة بين السطور</span>
          <span className="font-mono text-blue-600">{lineSpacing}</span>
        </div>
        <input 
          type="range" 
          value={lineSpacing} 
          min={0.5} 
          max={3} 
          step={0.1} 
          onChange={(e) => setLineSpacing(Number(e.target.value))} 
          className="w-full accent-blue-600 cursor-pointer"
        />
      </div>
      <div className="space-y-2">
        <div className="flex justify-between items-center text-xs font-bold text-slate-700 dark:text-slate-200">
          <span>المسافات بين الفقرات</span>
          <span className="font-mono text-blue-600">{paragraphSpacing}px</span>
        </div>
        <input 
          type="range" 
          value={paragraphSpacing} 
          min={0} 
          max={50} 
          step={1} 
          onChange={(e) => setParagraphSpacing(Number(e.target.value))} 
          className="w-full accent-blue-600 cursor-pointer"
        />
      </div>
    </div>
  );
};

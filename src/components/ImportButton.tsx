import React, { useRef } from 'react';
import { UniversalImporter } from '../utils/universalImporter';
import type { WordDocumentState } from '../types';
import { FolderOpen } from 'lucide-react';

export interface ImportButtonProps {
  onContentLoaded: (html: string) => void;
  onMetadataLoaded?: (meta: Partial<WordDocumentState>, title?: string) => void;
  onError: (msg: string) => void;
  className?: string;
  buttonText?: string;
}

export const ImportButton: React.FC<ImportButtonProps> = ({ 
  onContentLoaded, 
  onMetadataLoaded,
  onError,
  className,
  buttonText = 'فتح واستيراد مستند'
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;

    try {
      const file = files[0];
      const result = await UniversalImporter.importFile(file);

      if (result.success && result.htmlContent) {
        if (onMetadataLoaded && result.wordPartial) {
          onMetadataLoaded(result.wordPartial, result.title);
        }
        onContentLoaded(result.htmlContent);
      } else {
        onError(result.error || 'حدث خطأ أثناء قراءة المستند أو أن الملف فارغ.');
      }
    } catch (err: any) {
      console.error('ImportButton error:', err);
      onError(err?.message || 'حدث خطأ غير متوقع أثناء استيراد الملف.');
    } finally {
      // تصفير المدخل للسماح برفع نفس الملف مرة أخرى
      if (e.target) {
        e.target.value = '';
      }
    }
  };

  return (
    <div className="inline-block" dir="rtl">
      <input 
        type="file" 
        ref={fileInputRef} 
        onChange={handleFileChange} 
        accept=".docx,.pdf,.xlsx,.xls,.doc,.txt,.html" 
        style={{ display: 'none' }} 
      />
      <button 
        type="button" 
        onClick={() => fileInputRef.current?.click()}
        className={className || "flex items-center gap-1.5 px-3 py-1.5 bg-blue-600 hover:bg-blue-700 text-white rounded text-xs font-semibold shadow hover:shadow-md transition active:scale-95 cursor-pointer"}
        title="فتح واستيراد مستند (DOCX • PDF • XLSX)"
      >
        <FolderOpen className="w-4 h-4 text-white" />
        <span>{buttonText}</span>
      </button>
    </div>
  );
};

export default ImportButton;

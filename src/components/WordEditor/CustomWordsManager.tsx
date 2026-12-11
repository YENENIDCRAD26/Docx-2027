import React, { useState, useEffect } from 'react';
import { 
  Plus, 
  Trash2, 
  Sparkles, 
  BookOpen, 
  Search, 
  Check, 
  X,
  Keyboard,
  FileText
} from 'lucide-react';

export interface CustomWord {
  id: string;
  word: string; // الكلمة أو العبارة مع التشكيل الكامل مثل: "الْمُطَالَبَةُ"
  shortcut: string; // اختصار سريع
}

const DEFAULT_CUSTOM_WORDS: CustomWord[] = [
  { id: '1', word: 'الْمُطَالَبَةُ الْقَضَائِيَّةُ', shortcut: 'مط' },
  { id: '2', word: 'الْحَجْرُ التَّحَفُّظِيُّ', shortcut: 'حج' },
  { id: '3', word: 'بِسْمِ اللَّهِ الرَّحْمَنِ الرَّحِيمِ', shortcut: 'بس' },
  { id: '4', word: 'فَضِيلَةُ الْقَاضِي الْعَلاَّمَةُ', shortcut: 'قض' },
  { id: '5', word: 'وَالسَّلَامُ عَلَيْكُمْ وَرَحْمَةُ اللَّهِ وَبَرَكَاتُهُ', shortcut: 'سل' },
  { id: '6', word: 'مُذَكَّرَةُ دِفَاعٍ قَانُونِيَّةٍ', shortcut: 'مذ' },
  { id: '7', word: 'صَاحِبَ الْفَضِيلَةِ وَالْسَّعَادَةِ', shortcut: 'فض' },
  { id: '8', word: 'عَقْدُ اتِّفَاقٍ وَشَرَاكَةٍ', shortcut: 'عق' },
];

const LOCAL_STORAGE_KEY = 'office_custom_vocalized_words_v1';

interface CustomWordsManagerProps {
  onInsertWord: (word: string) => void;
  onClose?: () => void;
  isModal?: boolean;
}

export const CustomWordsManager: React.FC<CustomWordsManagerProps> = ({ 
  onInsertWord, 
  onClose,
  isModal = false
}) => {
  const [words, setWords] = useState<CustomWord[]>(() => {
    try {
      const saved = localStorage.getItem(LOCAL_STORAGE_KEY);
      if (saved) return JSON.parse(saved);
    } catch (e) {
      console.warn('Error loading custom words:', e);
    }
    return DEFAULT_CUSTOM_WORDS;
  });

  const [newWord, setNewWord] = useState('');
  const [newShortcut, setNewShortcut] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [lastInsertedId, setLastInsertedId] = useState<string | null>(null);

  // Sync to local storage
  useEffect(() => {
    try {
      localStorage.setItem(LOCAL_STORAGE_KEY, JSON.stringify(words));
    } catch (e) {
      console.warn('Error saving custom words:', e);
    }
  }, [words]);

  const handleAddWord = (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    if (newWord.trim() && newShortcut.trim()) {
      const newItem: CustomWord = {
        id: Date.now().toString(),
        word: newWord.trim(),
        shortcut: newShortcut.trim(),
      };
      setWords((prev) => [newItem, ...prev]);
      setNewWord('');
      setNewShortcut('');
    }
  };

  const handleDeleteWord = (id: string) => {
    setWords((prev) => prev.filter((w) => w.id !== id));
  };

  const handleWordClick = (item: CustomWord) => {
    onInsertWord(item.word);
    setLastInsertedId(item.id);
    setTimeout(() => setLastInsertedId(null), 1200);
  };

  const filteredWords = words.filter(
    (w) =>
      w.word.includes(searchQuery) ||
      w.shortcut.toLowerCase().includes(searchQuery.toLowerCase())
  );

  const content = (
    <div className="custom-words-panel p-3.5 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl shadow-xl text-right direction-rtl select-none font-sans" dir="rtl">
      
      {/* Header */}
      <div className="flex items-center justify-between pb-2.5 mb-3 border-b border-slate-200 dark:border-slate-800">
        <div className="flex items-center gap-2">
          <div className="p-1.5 rounded-lg bg-blue-100 text-blue-700 dark:bg-blue-900/50 dark:text-blue-300">
            <BookOpen className="w-4 h-4" />
          </div>
          <div>
            <h3 className="font-bold text-xs sm:text-sm text-slate-800 dark:text-slate-100 flex items-center gap-1.5">
              <span>الكلمات المخصصة والمصطلحات المشكّلة</span>
              <span className="text-[10px] bg-blue-600 text-white px-1.5 py-0.2 rounded font-mono font-bold">
                {words.length}
              </span>
            </h3>
            <p className="text-[10.5px] text-slate-500 dark:text-slate-400">انقر على أي كلمة لإدراجها مباشرة مع التشكيل الكامل في المستند</p>
          </div>
        </div>

        {onClose && (
          <button
            onClick={onClose}
            className="p-1 rounded-lg text-slate-400 hover:text-slate-600 hover:bg-slate-100 dark:hover:bg-slate-800 transition cursor-pointer"
            title="إغلاق"
          >
            <X className="w-4 h-4" />
          </button>
        )}
      </div>

      {/* Add New Word Form */}
      <form onSubmit={handleAddWord} className="flex flex-wrap sm:flex-nowrap gap-2 mb-3">
        <input 
          type="text" 
          placeholder="الكلمة مع التشكيل (مثل: الْقَاضِي)" 
          value={newWord} 
          onChange={(e) => setNewWord(e.target.value)}
          className="border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 px-3 py-1.5 text-xs rounded-xl focus:outline-none focus:border-blue-500 flex-1 font-semibold text-slate-800 dark:text-slate-100"
        />
        <input 
          type="text" 
          placeholder="الاختصار" 
          value={newShortcut} 
          onChange={(e) => setNewShortcut(e.target.value)}
          className="border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 px-2.5 py-1.5 text-xs rounded-xl focus:outline-none focus:border-blue-500 w-24 text-center font-bold font-mono text-slate-800 dark:text-slate-100"
        />
        <button 
          type="submit" 
          disabled={!newWord.trim() || !newShortcut.trim()}
          className="bg-blue-600 hover:bg-blue-700 active:scale-95 disabled:opacity-50 text-white px-3.5 py-1.5 text-xs font-bold rounded-xl transition flex items-center gap-1 cursor-pointer shrink-0 shadow-xs"
        >
          <Plus className="w-3.5 h-3.5" />
          <span>إضافة</span>
        </button>
      </form>

      {/* Search Filter */}
      {words.length > 5 && (
        <div className="relative mb-2.5">
          <input
            type="text"
            placeholder="بحث في الكلمات والاختصارات..."
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            className="w-full pl-8 pr-3 py-1 text-xs border border-slate-200 dark:border-slate-700 rounded-lg bg-slate-50 dark:bg-slate-800 focus:outline-none focus:border-blue-400 text-slate-700 dark:text-slate-200"
          />
          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1.5" />
        </div>
      )}

      {/* Words Badges Grid */}
      <div className="flex flex-wrap gap-1.5 max-h-48 overflow-y-auto p-1 bg-slate-50 dark:bg-slate-800/50 rounded-xl border border-slate-100 dark:border-slate-800">
        {filteredWords.length === 0 ? (
          <div className="w-full text-center py-4 text-xs text-slate-400">
            لا توجد مصطلحات مطابقة للبحث
          </div>
        ) : (
          filteredWords.map((item) => {
            const isInserted = lastInsertedId === item.id;

            return (
              <div
                key={item.id}
                className={`group flex items-center gap-1 px-2.5 py-1.5 rounded-xl border transition cursor-pointer select-none ${
                  isInserted
                    ? 'bg-emerald-600 text-white border-emerald-700 shadow-xs scale-105'
                    : 'bg-white dark:bg-slate-800 text-slate-800 dark:text-slate-100 border-slate-200 dark:border-slate-700 hover:border-blue-500 hover:bg-blue-50 dark:hover:bg-blue-950/40 hover:text-blue-700'
                }`}
              >
                <button
                  onClick={() => handleWordClick(item)}
                  className="flex items-center gap-1.5 text-xs font-bold font-serif"
                  title={`انقر للإدراج بالتشكيل الكامل (الاختصار: ${item.shortcut})`}
                >
                  {isInserted ? (
                    <Check className="w-3.5 h-3.5 text-white" />
                  ) : null}
                  <span>{item.word}</span>
                  <span className="text-[10px] bg-slate-100 dark:bg-slate-700 text-slate-500 dark:text-slate-300 px-1 py-0.2 rounded font-mono font-bold">
                    {item.shortcut}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    handleDeleteWord(item.id);
                  }}
                  className="opacity-0 group-hover:opacity-100 text-slate-400 hover:text-rose-600 p-0.5 rounded transition cursor-pointer mr-1"
                  title="حذف المصطلحات"
                >
                  <Trash2 className="w-3 h-3" />
                </button>
              </div>
            );
          })
        )}
      </div>

    </div>
  );

  if (isModal) {
    return (
      <div className="fixed inset-0 bg-black/60 backdrop-blur-xs flex items-center justify-center z-[210] p-4 font-sans" dir="rtl">
        <div className="max-w-lg w-full">
          {content}
        </div>
      </div>
    );
  }

  return content;
};

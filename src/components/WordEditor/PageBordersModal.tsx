import React, { useEffect, useState } from 'react';
import {
  AlignJustify,
  Check,
  ChevronDown,
  ChevronUp,
  Frame,
  HelpCircle,
  Minus,
  PaintBucket,
  SlidersHorizontal,
  Square,
  X,
} from 'lucide-react';
import {
  PageBorderApplyTo,
  PageBorderMarginsPt,
  PageBorderMeasureFrom,
  PageBorderPreset,
  PageBorderSides,
  PageLineStyle,
  WordDocumentState,
} from '../../types';
import {
  adjustHexColor,
  DEFAULT_BORDER_MARGINS_PT,
  DEFAULT_BORDER_SIDES,
  normalizeBorderMarginsPt,
  normalizeBorderSides,
  OFFICE_DEFAULT_BORDER_MARGINS_PT,
  PAGE_BORDER_ART_FRAMES,
  PAGE_BORDER_COLOR_PALETTE,
  PAGE_BORDER_PATTERNS,
  PAGE_BORDER_WIDTH_OPTIONS,
  parseBorderWidthPt,
} from '../../utils/pageBorderConfig';
import {
  PAGE_LINE_COLOR_SWATCHES,
  PAGE_LINE_PRESETS,
  PAGE_LINE_SPACING_OPTIONS,
} from '../../utils/pageLinesConfig';

interface PageBordersModalProps {
  isOpen?: boolean;
  onClose: () => void;
  docState: WordDocumentState;
  onUpdateDoc: (partial: Partial<WordDocumentState>) => void;
  onApplyParagraphBorder?: (style: string) => void;
  initialTab?: 'borders' | 'lines';
}

type ModalTabId = 'paragraph-borders' | 'page-border' | 'shading' | 'lines';

const renderPatternSvgPreview = (
  patternId: string,
  color: string = '#1e293b',
  widthPt: number = 2.25
) => {
  const strokeColor = color || '#1e293b';
  const strokeW = Math.min(5.5, Math.max(1.2, widthPt * 0.95));

  if (patternId === 'double' || patternId === 'court') {
    const outerW = patternId === 'court' ? Math.max(2.6, strokeW * 0.8) : Math.max(1.5, strokeW * 0.45);
    const innerW = patternId === 'court' ? 1 : outerW;
    return (
      <svg viewBox="0 0 180 18" className="w-full h-4" preserveAspectRatio="none">
        <line x1="2" y1="6" x2="178" y2="6" stroke={strokeColor} strokeWidth={outerW} />
        <line x1="2" y1="12" x2="178" y2="12" stroke={strokeColor} strokeWidth={innerW} />
      </svg>
    );
  }

  if (patternId === 'triple') {
    return (
      <svg viewBox="0 0 180 18" className="w-full h-4" preserveAspectRatio="none">
        <line x1="2" y1="4.5" x2="178" y2="4.5" stroke={strokeColor} strokeWidth="1.5" />
        <line x1="2" y1="9" x2="178" y2="9" stroke={strokeColor} strokeWidth="1.5" />
        <line x1="2" y1="13.5" x2="178" y2="13.5" stroke={strokeColor} strokeWidth="1.5" />
      </svg>
    );
  }

  if (patternId === 'thick-thin') {
    return (
      <svg viewBox="0 0 180 18" className="w-full h-4" preserveAspectRatio="none">
        <line x1="2" y1="6.5" x2="178" y2="6.5" stroke={strokeColor} strokeWidth="4.2" />
        <line x1="2" y1="12.5" x2="178" y2="12.5" stroke={strokeColor} strokeWidth="1.2" />
      </svg>
    );
  }

  if (patternId === 'thin-thick') {
    return (
      <svg viewBox="0 0 180 18" className="w-full h-4" preserveAspectRatio="none">
        <line x1="2" y1="5.5" x2="178" y2="5.5" stroke={strokeColor} strokeWidth="1.2" />
        <line x1="2" y1="11.5" x2="178" y2="11.5" stroke={strokeColor} strokeWidth="4.2" />
      </svg>
    );
  }

  let dashArray = '';
  if (patternId === 'dotted') dashArray = '2,3';
  else if (patternId === 'dashed') dashArray = '6,4';
  else if (patternId === 'dashed-wide') dashArray = '12,5';
  else if (patternId === 'dash-dot') dashArray = '10,3,2,3';
  else if (patternId === 'dash-dot-dot') dashArray = '10,3,2,3,2,3';

  return (
    <svg viewBox="0 0 180 18" className="w-full h-4" preserveAspectRatio="none">
      <line
        x1="2"
        y1="9"
        x2="178"
        y2="9"
        stroke={strokeColor}
        strokeWidth={strokeW}
        strokeDasharray={dashArray || undefined}
      />
    </svg>
  );
};

export const PageBordersModal: React.FC<PageBordersModalProps> = ({
  isOpen = true,
  onClose,
  docState,
  onUpdateDoc,
  onApplyParagraphBorder,
  initialTab = 'borders',
}) => {
  const [activeTab, setActiveTab] = useState<ModalTabId>(
    initialTab === 'lines' ? 'lines' : 'page-border'
  );

  // Page border staged state
  const isBorderOffInitially =
    !docState?.showBorders ||
    !docState?.borderStyle ||
    docState.borderStyle === 'none' ||
    docState.pageBorderStyle === 'none';

  const initialRawStyle = isBorderOffInitially
    ? 'none'
    : docState?.borderStyle || docState?.pageBorderStyle || 'single';

  const initialSides = normalizeBorderSides(
    isBorderOffInitially
      ? { top: false, bottom: false, right: false, left: false }
      : docState?.pageBorderSides
  );

  const [preset, setPreset] = useState<PageBorderPreset>(() => {
    if (isBorderOffInitially) return 'none';
    if (docState?.pageBorderPreset) return docState.pageBorderPreset;
    if (initialRawStyle === 'shadow') return 'shadow';
    if (!initialSides.top || !initialSides.bottom || !initialSides.right || !initialSides.left) {
      return 'custom';
    }
    return 'box';
  });

  const [patternId, setPatternId] = useState<string>(() => {
    if (initialRawStyle === 'none') return 'thick-thin';
    if (['royal', 'islamic', 'andalous', 'diwani', 'certificate', 'gold'].includes(initialRawStyle)) {
      return 'double';
    }
    return initialRawStyle;
  });

  const [artFrame, setArtFrame] = useState<string>(() => {
    if (docState?.pageBorderArt && docState.pageBorderArt !== 'none') return docState.pageBorderArt;
    if (['royal', 'islamic', 'andalous', 'diwani', 'certificate', 'gold'].includes(initialRawStyle)) {
      return initialRawStyle;
    }
    return 'none';
  });

  const [borderColor, setBorderColor] = useState<string>(
    docState?.borderColor || docState?.pageBorderColor || '#1e3a8a'
  );
  const [widthPt, setWidthPt] = useState<number>(() =>
    parseBorderWidthPt(docState?.pageBorderWidth ?? docState?.borderWidth, 2.25)
  );
  const [sides, setSides] = useState<PageBorderSides>(initialSides);
  const [applyTo, setApplyTo] = useState<PageBorderApplyTo>(
    docState?.pageBorderApplyTo || 'whole-document'
  );

  // Options sub-modal staged state
  const [measureFrom, setMeasureFrom] = useState<PageBorderMeasureFrom>(
    docState?.pageBorderMeasureFrom === 'text' ? 'text' : 'edge'
  );
  const [marginsPt, setMarginsPt] = useState<PageBorderMarginsPt>(() =>
    normalizeBorderMarginsPt(docState?.pageBorderMarginsPt)
  );
  const [alwaysInFront, setAlwaysInFront] = useState<boolean>(
    docState?.pageBorderAlwaysInFront !== false
  );
  const [surroundHeader, setSurroundHeader] = useState<boolean>(
    docState?.pageBorderSurroundHeader !== false
  );
  const [surroundFooter, setSurroundFooter] = useState<boolean>(
    docState?.pageBorderSurroundFooter !== false
  );
  const [alignWithText, setAlignWithText] = useState<boolean>(
    Boolean(docState?.pageBorderAlignWithText)
  );

  // Sub-modal & dropdown open state
  const [showOptionsModal, setShowOptionsModal] = useState(false);
  const [draftMarginsPt, setDraftMarginsPt] = useState<PageBorderMarginsPt>(marginsPt);
  const [draftMeasureFrom, setDraftMeasureFrom] = useState<PageBorderMeasureFrom>(measureFrom);
  const [draftAlwaysInFront, setDraftAlwaysInFront] = useState<boolean>(alwaysInFront);
  const [draftSurroundHeader, setDraftSurroundHeader] = useState<boolean>(surroundHeader);
  const [draftSurroundFooter, setDraftSurroundFooter] = useState<boolean>(surroundFooter);
  const [draftAlignWithText, setDraftAlignWithText] = useState<boolean>(alignWithText);

  const [showColorDropdown, setShowColorDropdown] = useState(false);
  const [showWidthDropdown, setShowWidthDropdown] = useState(false);

  // Paragraph border tab state
  const [paraPreset, setParaPreset] = useState<'none' | 'box' | 'shadow' | 'custom'>('box');
  const [paraPattern, setParaPattern] = useState<string>('single');
  const [paraColor, setParaColor] = useState<string>('#1e3a8a');
  const [paraWidthPt, setParaWidthPt] = useState<number>(1.5);
  const [paraSides, setParaSides] = useState<PageBorderSides>({ ...DEFAULT_BORDER_SIDES });

  // Shading tab state
  const [shadingColor, setShadingColor] = useState<string>(
    docState?.paragraphBgColor && docState.paragraphBgColor !== 'transparent'
      ? docState.paragraphBgColor
      : '#eff6ff'
  );
  const [shadingTarget, setShadingTarget] = useState<'paragraph' | 'page'>('paragraph');
  const [pageShadeColor, setPageShadeColor] = useState<string>(docState?.pageBgColor || '#ffffff');

  // Page Lines staged state
  const [lineStyle, setLineStyle] = useState<PageLineStyle>(
    (docState?.pageLineStyle || 'none') as PageLineStyle
  );
  const [lineColor, setLineColor] = useState<string>(docState?.pageLineColor || '#93c5fd');
  const [lineSpacing, setLineSpacing] = useState<number>(docState?.pageLineSpacing || 28);
  const [lineMarginRule, setLineMarginRule] = useState<boolean>(
    docState?.pageLineMarginRule !== undefined
      ? Boolean(docState.pageLineMarginRule)
      : docState?.pageLineStyle === 'legal'
  );
  const [lineOpacity, setLineOpacity] = useState<number>(docState?.pageLineOpacity ?? 0.78);

  useEffect(() => {
    if (!isOpen) return;
    setActiveTab(initialTab === 'lines' ? 'lines' : 'page-border');

    const off =
      !docState?.showBorders ||
      !docState?.borderStyle ||
      docState.borderStyle === 'none' ||
      docState.pageBorderStyle === 'none';

    const raw = off ? 'none' : docState?.borderStyle || docState?.pageBorderStyle || 'single';
    const nextSides = normalizeBorderSides(
      off ? { top: false, bottom: false, right: false, left: false } : docState?.pageBorderSides
    );

    setSides(nextSides);
    setPreset(
      off
        ? 'none'
        : docState?.pageBorderPreset ||
            (raw === 'shadow'
              ? 'shadow'
              : !nextSides.top || !nextSides.bottom || !nextSides.right || !nextSides.left
              ? 'custom'
              : 'box')
    );
    setArtFrame(
      docState?.pageBorderArt && docState.pageBorderArt !== 'none'
        ? docState.pageBorderArt
        : ['royal', 'islamic', 'andalous', 'diwani', 'certificate', 'gold'].includes(raw)
        ? raw
        : 'none'
    );
    setPatternId(
      raw === 'none'
        ? 'thick-thin'
        : ['royal', 'islamic', 'andalous', 'diwani', 'certificate', 'gold'].includes(raw)
        ? 'double'
        : raw
    );
    setBorderColor(docState?.borderColor || docState?.pageBorderColor || '#1e3a8a');
    setWidthPt(parseBorderWidthPt(docState?.pageBorderWidth ?? docState?.borderWidth, 2.25));
    setApplyTo(docState?.pageBorderApplyTo || 'whole-document');
    setMeasureFrom(docState?.pageBorderMeasureFrom === 'text' ? 'text' : 'edge');
    setMarginsPt(normalizeBorderMarginsPt(docState?.pageBorderMarginsPt));
    setAlwaysInFront(docState?.pageBorderAlwaysInFront !== false);
    setSurroundHeader(docState?.pageBorderSurroundHeader !== false);
    setSurroundFooter(docState?.pageBorderSurroundFooter !== false);
    setAlignWithText(Boolean(docState?.pageBorderAlignWithText));

    setLineStyle((docState?.pageLineStyle || 'none') as PageLineStyle);
    setLineColor(docState?.pageLineColor || '#93c5fd');
    setLineSpacing(docState?.pageLineSpacing || 28);
    setLineMarginRule(
      docState?.pageLineMarginRule !== undefined
        ? Boolean(docState.pageLineMarginRule)
        : docState?.pageLineStyle === 'legal'
    );
    setLineOpacity(docState?.pageLineOpacity ?? 0.78);
    setPageShadeColor(docState?.pageBgColor || '#ffffff');
    setShowColorDropdown(false);
    setShowWidthDropdown(false);
    setShowOptionsModal(false);
  }, [isOpen, initialTab]);

  if (isOpen === false) return null;

  const handleSelectPreset = (nextPreset: PageBorderPreset) => {
    setPreset(nextPreset);
    if (nextPreset === 'none') {
      setSides({ top: false, bottom: false, right: false, left: false });
      setArtFrame('none');
      return;
    }
    setSides({ top: true, bottom: true, right: true, left: true });
    if (nextPreset === 'shadow' && patternId === 'none') {
      setPatternId('single');
    }
  };

  const handleSelectPattern = (nextPattern: string) => {
    setPatternId(nextPattern);
    setArtFrame('none');
    if (preset === 'none') {
      setPreset(nextPattern === 'shadow' ? 'shadow' : 'box');
      setSides({ top: true, bottom: true, right: true, left: true });
    }
    const def = PAGE_BORDER_PATTERNS.find((p) => p.id === nextPattern);
    if (def?.defaultWidthPt) {
      setWidthPt(def.defaultWidthPt);
    }
  };

  const handleSelectArtFrame = (nextArt: string) => {
    setArtFrame(nextArt);
    if (nextArt !== 'none') {
      if (preset === 'none') {
        setPreset('box');
        setSides({ top: true, bottom: true, right: true, left: true });
      }
      const artDef = PAGE_BORDER_ART_FRAMES.find((a) => a.id === nextArt);
      if (artDef?.defaultColor && borderColor === '#000000') {
        setBorderColor(artDef.defaultColor);
      }
    }
  };

  const handleToggleSide = (side: keyof PageBorderSides) => {
    const next = { ...sides, [side]: !sides[side] };
    setSides(next);
    const anyOn = next.top || next.bottom || next.right || next.left;
    const allOn = next.top && next.bottom && next.right && next.left;
    if (!anyOn) {
      setPreset('none');
    } else if (allOn) {
      setPreset((prev) => (prev === 'none' || prev === 'custom' ? 'box' : prev));
    } else {
      setPreset('custom');
    }
  };

  const openOptionsDialog = () => {
    setDraftMarginsPt({ ...marginsPt });
    setDraftMeasureFrom(measureFrom);
    setDraftAlwaysInFront(alwaysInFront);
    setDraftSurroundHeader(surroundHeader);
    setDraftSurroundFooter(surroundFooter);
    setDraftAlignWithText(alignWithText);
    setShowOptionsModal(true);
  };

  const confirmOptionsDialog = () => {
    setMarginsPt(normalizeBorderMarginsPt(draftMarginsPt));
    setMeasureFrom(draftMeasureFrom);
    setAlwaysInFront(draftAlwaysInFront);
    setSurroundHeader(draftSurroundHeader);
    setSurroundFooter(draftSurroundFooter);
    setAlignWithText(draftAlignWithText);
    setShowOptionsModal(false);
  };

  const applyParagraphBorderDirect = (
    selSides: PageBorderSides,
    pPattern: string,
    pColor: string,
    pWidthPt: number,
    isShadow: boolean
  ) => {
    const activeEditor =
      (document.querySelector('[data-word-target="body"][data-active-editor="true"]') as HTMLElement | null) ||
      (document.getElementById('word-body-editable') as HTMLElement | null);

    if (!activeEditor) {
      if (onApplyParagraphBorder) {
        const allOn = selSides.top && selSides.bottom && selSides.right && selSides.left;
        onApplyParagraphBorder(allOn ? 'box' : selSides.bottom ? 'bottom' : 'none');
      }
      return;
    }

    const sel = window.getSelection();
    let targetBlock: HTMLElement | null = null;
    if (sel && sel.rangeCount > 0) {
      let node: Node | null = sel.anchorNode;
      while (node && node !== activeEditor) {
        if (
          node.nodeType === 1 &&
          ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'BLOCKQUOTE', 'LI', 'TD'].includes(node.nodeName)
        ) {
          const el = node as HTMLElement;
          if (!el.classList.contains('court-memo-document')) {
            targetBlock = el;
            break;
          }
        }
        node = node.parentNode;
      }
    }
    if (!targetBlock) {
      targetBlock = activeEditor.querySelector('p, h1, h2, h3, blockquote, li') as HTMLElement | null;
    }
    if (targetBlock) {
      const cssKind =
        pPattern === 'dotted'
          ? 'dotted'
          : pPattern.startsWith('dash')
          ? 'dashed'
          : pPattern === 'double' || pPattern === 'court' || pPattern === 'thick-thin' || pPattern === 'thin-thick'
          ? 'double'
          : 'solid';
      const cssRule = `${pWidthPt}pt ${cssKind} ${pColor}`;
      targetBlock.style.borderTop = selSides.top ? cssRule : '';
      targetBlock.style.borderBottom = selSides.bottom ? cssRule : '';
      targetBlock.style.borderRight = selSides.right ? cssRule : '';
      targetBlock.style.borderLeft = selSides.left ? cssRule : '';
      const anyOn = selSides.top || selSides.bottom || selSides.right || selSides.left;
      targetBlock.style.padding = anyOn ? '6px 10px' : '';
      targetBlock.style.boxShadow = anyOn && isShadow ? `3px 3px 0 ${adjustHexColor(pColor, 40)}55` : '';
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
  };

  const applyShadingDirect = () => {
    if (shadingTarget === 'page') {
      onUpdateDoc({ pageBgColor: pageShadeColor });
      return;
    }
    const activeEditor =
      (document.querySelector('[data-word-target="body"][data-active-editor="true"]') as HTMLElement | null) ||
      (document.getElementById('word-body-editable') as HTMLElement | null);
    if (activeEditor) {
      const sel = window.getSelection();
      let targetBlock: HTMLElement | null = null;
      if (sel && sel.rangeCount > 0) {
        let node: Node | null = sel.anchorNode;
        while (node && node !== activeEditor) {
          if (
            node.nodeType === 1 &&
            ['P', 'H1', 'H2', 'H3', 'H4', 'DIV', 'BLOCKQUOTE', 'LI', 'TD'].includes(node.nodeName)
          ) {
            const el = node as HTMLElement;
            if (!el.classList.contains('court-memo-document')) {
              targetBlock = el;
              break;
            }
          }
          node = node.parentNode;
        }
      }
      if (!targetBlock) {
        targetBlock = activeEditor.querySelector('p, h1, h2, h3, blockquote, li') as HTMLElement | null;
      }
      if (targetBlock) {
        if (!shadingColor || shadingColor === 'transparent') {
          targetBlock.style.backgroundColor = '';
          targetBlock.style.padding = '';
          targetBlock.style.borderRadius = '';
        } else {
          targetBlock.style.backgroundColor = shadingColor;
          targetBlock.style.padding = '8px 14px';
          targetBlock.style.borderRadius = '6px';
        }
        activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
      }
    }
    onUpdateDoc({ paragraphBgColor: shadingColor });
  };

  const handleConfirmAll = () => {
    if (activeTab === 'lines') {
      onUpdateDoc({
        pageLineStyle: lineStyle,
        pageLineColor: lineColor,
        pageLineSpacing: lineSpacing,
        pageLineMarginRule: lineMarginRule,
        pageLineOpacity: lineOpacity,
      });
      onClose();
      return;
    }

    if (activeTab === 'shading') {
      applyShadingDirect();
      onClose();
      return;
    }

    if (activeTab === 'paragraph-borders') {
      const anyOn =
        paraPreset !== 'none' &&
        (paraSides.top || paraSides.bottom || paraSides.right || paraSides.left);
      applyParagraphBorderDirect(
        anyOn ? paraSides : { top: false, bottom: false, right: false, left: false },
        paraPattern,
        paraColor,
        paraWidthPt,
        paraPreset === 'shadow'
      );
      onClose();
      return;
    }

    // Main tab: Page Border (حد الصفحة)
    const anySideOn = sides.top || sides.bottom || sides.right || sides.left;
    const isEnabled = preset !== 'none' && anySideOn;
    const effectiveStyle = !isEnabled
      ? 'none'
      : artFrame !== 'none'
      ? artFrame
      : preset === 'shadow' && patternId === 'single'
      ? 'shadow'
      : patternId || 'single';

    onUpdateDoc({
      showBorders: isEnabled,
      borderStyle: effectiveStyle as any,
      pageBorderStyle: effectiveStyle,
      borderColor,
      pageBorderColor: borderColor,
      borderWidth: widthPt,
      pageBorderWidth: `${widthPt}pt`,
      pageBorderPreset: isEnabled ? preset : 'none',
      pageBorderSides: isEnabled ? { ...sides } : { top: false, bottom: false, right: false, left: false },
      pageBorderArt: isEnabled ? artFrame : 'none',
      pageBorderApplyTo: applyTo,
      pageBorderMeasureFrom: measureFrom,
      pageBorderMarginsPt: { ...marginsPt },
      pageBorderAlwaysInFront: alwaysInFront,
      pageBorderSurroundHeader: surroundHeader,
      pageBorderSurroundFooter: surroundFooter,
      pageBorderAlignWithText: alignWithText,
    });
    onClose();
  };

  const handleInsertHorizontalRule = () => {
    const activeEditor =
      (document.querySelector('[data-word-target="body"][data-active-editor="true"]') as HTMLElement | null) ||
      (document.getElementById('word-body-editable') as HTMLElement | null);
    if (activeEditor) {
      activeEditor.focus();
      const ruleHtml = `<hr style="border: 0; border-top: ${Math.max(1, widthPt)}pt solid ${borderColor}; margin: 10px 0;" />`;
      document.execCommand('insertHTML', false, ruleHtml);
      activeEditor.dispatchEvent(new Event('input', { bubbles: true }));
    }
    onClose();
  };

  const buildPreviewEdgeCss = (
    pId: string,
    c: string,
    wPt: number,
    is3d: boolean,
    isShadow: boolean
  ) => {
    const px = Math.max(1.5, Math.min(7, wPt * 1.15));
    let cssStyle = 'solid';
    if (pId === 'dotted') cssStyle = 'dotted';
    else if (pId === 'dashed' || pId === 'dashed-wide' || pId === 'dash-dot' || pId === 'dash-dot-dot')
      cssStyle = 'dashed';
    else if (pId === 'double' || pId === 'triple' || pId === 'thick-thin' || pId === 'thin-thick' || pId === 'court')
      cssStyle = 'double';
    if (is3d) cssStyle = 'ridge';

    const effectivePx = cssStyle === 'double' ? Math.max(4, px + 2) : px;
    return {
      borderStyle: cssStyle,
      borderWidthPx: effectivePx,
      color: c,
      boxShadow: isShadow ? `4px 4px 0 ${adjustHexColor(c, 55)}99` : undefined,
    };
  };

  const pagePreviewEdge = buildPreviewEdgeCss(
    artFrame !== 'none' ? 'double' : patternId,
    borderColor,
    widthPt,
    preset === '3d',
    preset === 'shadow'
  );

  const paraPreviewEdge = buildPreviewEdgeCss(
    paraPattern,
    paraColor,
    paraWidthPt,
    false,
    paraPreset === 'shadow'
  );

  const renderPresetIcon = (id: PageBorderPreset, isSelected: boolean) => {
    const accent = isSelected ? '#b91c1c' : '#334155';
    return (
      <div className="w-9 h-9 bg-white border border-slate-300 flex items-center justify-center relative shrink-0 shadow-2xs">
        {/* miniature text lines */}
        <div className="w-5 space-y-[2.5px]">
          <div className="h-[1.5px] bg-slate-400 w-full" />
          <div className="h-[1.5px] bg-slate-400 w-4/5" />
          <div className="h-[1.5px] bg-slate-400 w-full" />
          <div className="h-[1.5px] bg-slate-400 w-3/4" />
        </div>
        {id !== 'none' && (
          <div
            className="absolute inset-[3px] pointer-events-none"
            style={{
              border:
                id === 'custom'
                  ? `1.5px dashed ${accent}`
                  : id === '3d'
                  ? `2.5px ridge ${accent}`
                  : `2px solid ${accent}`,
              boxShadow: id === 'shadow' ? '2px 2px 0 #334155' : undefined,
            }}
          />
        )}
      </div>
    );
  };

  const renderSideButtonIcon = (side: keyof PageBorderSides, active: boolean) => {
    const stroke = active ? '#b91c1c' : '#94a3b8';
    return (
      <div className="w-5 h-5 bg-white border border-slate-300 relative flex items-center justify-center">
        <div className="w-2.5 space-y-[2px]">
          <div className="h-[1px] bg-slate-300 w-full" />
          <div className="h-[1px] bg-slate-300 w-3/4" />
          <div className="h-[1px] bg-slate-300 w-full" />
        </div>
        <div
          className="absolute inset-0.5 pointer-events-none"
          style={{
            borderTop: side === 'top' ? `2.5px solid ${stroke}` : '1px dotted #cbd5e1',
            borderBottom: side === 'bottom' ? `2.5px solid ${stroke}` : '1px dotted #cbd5e1',
            borderRight: side === 'right' ? `2.5px solid ${stroke}` : '1px dotted #cbd5e1',
            borderLeft: side === 'left' ? `2.5px solid ${stroke}` : '1px dotted #cbd5e1',
          }}
        />
      </div>
    );
  };

  const renderLineMiniPreview = (styleId: PageLineStyle) => {
    if (styleId === 'none') {
      return (
        <span className="w-7 h-5 rounded border border-slate-300 bg-white flex items-center justify-center text-[10px]">
          🚫
        </span>
      );
    }
    const lc = lineColor || '#93c5fd';
    if (styleId === 'dots') {
      return (
        <span
          className="w-7 h-5 rounded border border-slate-300 bg-white shrink-0"
          style={{
            backgroundImage: `radial-gradient(circle, ${lc} 1px, transparent 1px)`,
            backgroundSize: '5px 5px',
          }}
        />
      );
    }
    if (styleId === 'grid' || styleId === 'grid-fine') {
      const cell = styleId === 'grid-fine' ? 4 : 6;
      return (
        <span
          className="w-7 h-5 rounded border border-slate-300 bg-white shrink-0"
          style={{
            backgroundImage: `linear-gradient(to right, ${lc} 1px, transparent 1px), linear-gradient(to bottom, ${lc} 1px, transparent 1px)`,
            backgroundSize: `${cell}px ${cell}px`,
          }}
        />
      );
    }
    const bType =
      styleId === 'dashed'
        ? 'dashed'
        : styleId === 'dotted'
        ? 'dotted'
        : styleId === 'double'
        ? 'double'
        : 'solid';
    return (
      <span className="w-7 h-5 rounded border border-slate-300 bg-white shrink-0 relative overflow-hidden flex flex-col justify-evenly px-0.5">
        <span style={{ borderBottom: `${styleId === 'double' ? '2px' : '1px'} ${bType} ${lc}` }} />
        <span style={{ borderBottom: `${styleId === 'double' ? '2px' : '1px'} ${bType} ${lc}` }} />
        <span style={{ borderBottom: `${styleId === 'double' ? '2px' : '1px'} ${bType} ${lc}` }} />
        {styleId === 'legal' && <span className="absolute top-0 bottom-0 right-1.5 w-px bg-rose-400" />}
      </span>
    );
  };

  const renderNumericSpinner = (
    label: string,
    val: number,
    onChange: (nextVal: number) => void
  ) => (
    <div className="flex items-center justify-between gap-2">
      <label className="text-xs font-semibold text-slate-700 whitespace-nowrap">{label}</label>
      <div className="flex items-center border border-slate-300 bg-white rounded-xs overflow-hidden shadow-2xs h-7">
        <div className="flex items-center px-1.5 bg-white">
          <input
            type="number"
            min={0}
            max={72}
            step={1}
            value={val}
            onChange={(e) => {
              const parsed = parseFloat(e.target.value);
              onChange(Number.isNaN(parsed) ? 0 : Math.max(0, Math.min(72, Math.round(parsed))));
            }}
            className="w-10 text-center text-xs font-mono font-bold text-slate-900 bg-transparent outline-none tabular-nums"
          />
          <span className="text-[11px] text-slate-600 font-semibold pr-0.5 select-none">نقطة</span>
        </div>
        <div className="flex flex-col border-r border-slate-300 bg-slate-50 w-5 h-full">
          <button
            type="button"
            onClick={() => onChange(Math.min(72, val + 1))}
            className="flex-1 flex items-center justify-center hover:bg-sky-100 text-slate-700 border-b border-slate-200 cursor-pointer"
            title="زيادة نقطة واحدة"
          >
            <ChevronUp className="w-3 h-3" />
          </button>
          <button
            type="button"
            onClick={() => onChange(Math.max(0, val - 1))}
            className="flex-1 flex items-center justify-center hover:bg-sky-100 text-slate-700 cursor-pointer"
            title="إنقاص نقطة واحدة"
          >
            <ChevronDown className="w-3 h-3" />
          </button>
        </div>
      </div>
    </div>
  );

  return (
    <div
      className="fixed inset-0 bg-slate-900/55 backdrop-blur-[1.5px] flex items-center justify-center p-2 sm:p-4 z-[99999] select-none"
      dir="rtl"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget && !showOptionsModal) onClose();
      }}
    >
      {/* Main Office-Style Borders and Shading Dialog */}
      <div
        className="w-[650px] max-w-[97vw] bg-[#f3f4f6] border border-slate-400/90 rounded-lg shadow-2xl text-slate-900 flex flex-col max-h-[92vh] overflow-hidden"
        dir="rtl"
      >
        {/* Dialog Window Title Bar */}
        <div className="flex items-center justify-between px-3.5 py-2 bg-white border-b border-slate-200">
          <div className="flex items-center gap-2">
            <Frame className="w-4 h-4 text-sky-700" />
            <h2 className="text-xs sm:text-[13px] font-bold text-slate-800">حدود وتظليل</h2>
          </div>
          <div className="flex items-center gap-1.5">
            <span
              className="p-1 text-slate-400 rounded hover:bg-slate-100"
              title="إعدادات حدود الصفحة والفقرات والتظليل المتقدمة"
            >
              <HelpCircle className="w-3.5 h-3.5" />
            </span>
            <button
              type="button"
              onClick={onClose}
              className="p-1 text-slate-500 hover:text-rose-600 hover:bg-rose-50 rounded cursor-pointer transition"
              title="إغلاق"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Office Folder Tabs */}
        <div className="px-3 pt-2.5 bg-[#f3f4f6] flex items-end gap-1 border-b border-slate-300 overflow-x-auto">
          {(
            [
              { id: 'paragraph-borders', label: 'حدود', icon: Square },
              { id: 'page-border', label: 'حد الصفحة', icon: Frame },
              { id: 'shading', label: 'تظليل', icon: PaintBucket },
              { id: 'lines', label: 'تسطير الصفحة', icon: AlignJustify },
            ] as Array<{ id: ModalTabId; label: string; icon: React.ComponentType<any> }>
          ).map((tab) => {
            const Icon = tab.icon;
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => setActiveTab(tab.id)}
                className={`px-3 py-1.5 text-xs font-bold border rounded-t-md flex items-center gap-1.5 whitespace-nowrap cursor-pointer transition ${
                  active
                    ? 'bg-white border-slate-300 border-b-white text-slate-900 -mb-[1px] z-10 shadow-2xs'
                    : 'bg-[#e5e7eb] border-slate-300/80 text-slate-700 hover:bg-slate-100'
                }`}
              >
                <Icon className="w-3.5 h-3.5 text-sky-700" />
                <span>{tab.label}</span>
              </button>
            );
          })}
        </div>

        {/* Tab Workspace Container */}
        <div className="bg-white p-3 sm:p-4 overflow-y-auto flex-1">
          {/* ================= PAGE BORDER TAB (حد الصفحة) ================= */}
          {activeTab === 'page-border' && (
            <div className="grid grid-cols-1 md:grid-cols-[122px_1fr_210px] gap-4 items-start">
              {/* Right Column: الإعداد */}
              <div>
                <div className="text-xs font-bold text-slate-800 mb-2">الإعداد:</div>
                <div className="grid grid-cols-3 md:grid-cols-1 gap-1.5">
                  {(
                    [
                      { id: 'none', label: 'بلا' },
                      { id: 'box', label: 'إحاطة' },
                      { id: 'shadow', label: 'مظلل' },
                      { id: '3d', label: 'ثلاثي الأبعاد' },
                      { id: 'custom', label: 'مخصص' },
                    ] as Array<{ id: PageBorderPreset; label: string }>
                  ).map((item) => {
                    const isSelected = preset === item.id;
                    return (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => handleSelectPreset(item.id)}
                        className={`flex items-center gap-2 p-1.5 rounded-sm border text-right cursor-pointer transition ${
                          isSelected
                            ? 'bg-sky-50 border-sky-600 ring-1 ring-sky-600 text-slate-900 font-bold'
                            : 'bg-white border-transparent hover:bg-slate-50 hover:border-slate-300 text-slate-700 font-semibold'
                        }`}
                      >
                        {renderPresetIcon(item.id, isSelected)}
                        <span className="text-[11px] leading-tight">{item.label}</span>
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Center Column: النمط، اللون، العرض، رسم/صورة */}
              <div className="space-y-2.5 min-w-0">
                <div>
                  <div className="text-xs font-bold text-slate-800 mb-1">النمط:</div>
                  <div className="border border-slate-400/80 bg-white h-[136px] overflow-y-auto p-1 space-y-0.5 rounded-xs shadow-inner">
                    {PAGE_BORDER_PATTERNS.map((pat) => {
                      const active = artFrame === 'none' && patternId === pat.id && preset !== 'none';
                      return (
                        <button
                          key={pat.id}
                          type="button"
                          onClick={() => handleSelectPattern(pat.id)}
                          title={pat.label}
                          className={`w-full px-2 py-1 flex items-center justify-between gap-2 rounded-xs cursor-pointer transition ${
                            active
                              ? 'border border-dashed border-sky-700 bg-sky-50/70'
                              : 'border border-transparent hover:bg-slate-100'
                          }`}
                        >
                          <div className="flex-1 min-w-0">
                            {renderPatternSvgPreview(pat.id, borderColor, widthPt)}
                          </div>
                        </button>
                      );
                    })}
                  </div>
                </div>

                {/* اللون */}
                <div className="relative">
                  <div className="text-xs font-bold text-slate-800 mb-1">اللون:</div>
                  <button
                    type="button"
                    onClick={() => {
                      setShowColorDropdown((v) => !v);
                      setShowWidthDropdown(false);
                    }}
                    className="w-full h-8 px-2 bg-white border border-slate-400/90 hover:border-sky-600 rounded-xs flex items-center justify-between gap-2 cursor-pointer"
                  >
                    <span
                      className="flex-1 h-4 border border-slate-300"
                      style={{ backgroundColor: borderColor }}
                    />
                    <ChevronDown className="w-3.5 h-3.5 text-slate-600 shrink-0" />
                  </button>

                  {showColorDropdown && (
                    <div className="absolute right-0 left-0 top-full mt-1 bg-white border border-slate-300 rounded-md shadow-xl p-2.5 z-50 space-y-2">
                      <button
                        type="button"
                        onClick={() => {
                          setBorderColor('#000000');
                          setShowColorDropdown(false);
                        }}
                        className="w-full py-1 px-2 text-xs font-bold text-right border border-slate-200 rounded hover:bg-sky-50 flex items-center gap-2 cursor-pointer"
                      >
                        <span className="w-4 h-4 bg-black border border-slate-400 inline-block" />
                        <span>التلقائي (أسود)</span>
                      </button>
                      <div className="grid grid-cols-6 gap-1.5">
                        {PAGE_BORDER_COLOR_PALETTE.map((c) => (
                          <button
                            key={c}
                            type="button"
                            onClick={() => {
                              setBorderColor(c);
                              setShowColorDropdown(false);
                            }}
                            className={`w-6 h-6 rounded-xs border cursor-pointer transition ${
                              borderColor.toLowerCase() === c.toLowerCase()
                                ? 'ring-2 ring-amber-500 scale-110'
                                : 'border-slate-300'
                            }`}
                            style={{ backgroundColor: c }}
                          />
                        ))}
                      </div>
                      <label className="flex items-center justify-between pt-1.5 border-t border-slate-200 text-[11px] font-bold text-slate-700 cursor-pointer">
                        <span>ألوان إضافية...</span>
                        <input
                          type="color"
                          value={borderColor}
                          onChange={(e) => setBorderColor(e.target.value)}
                          className="w-7 h-5 border border-slate-300 rounded cursor-pointer"
                        />
                      </label>
                    </div>
                  )}
                </div>

                {/* العرض */}
                <div className="relative">
                  <div className="text-xs font-bold text-slate-800 mb-1">العرض:</div>
                  <button
                    type="button"
                    onClick={() => {
                      setShowWidthDropdown((v) => !v);
                      setShowColorDropdown(false);
                    }}
                    className="w-full h-8 px-2 bg-white border border-slate-400/90 hover:border-sky-600 rounded-xs flex items-center justify-between gap-2 cursor-pointer"
                  >
                    <div className="flex items-center justify-between flex-1 gap-2">
                      <span className="text-xs font-semibold text-slate-800 whitespace-nowrap tabular-nums">
                        {widthPt} نقطة
                      </span>
                      <span
                        className="flex-1 inline-block"
                        style={{
                          height: `${Math.max(1, Math.min(6, widthPt))}px`,
                          backgroundColor: borderColor,
                        }}
                      />
                    </div>
                    <ChevronDown className="w-3.5 h-3.5 text-slate-600 shrink-0" />
                  </button>

                  {showWidthDropdown && (
                    <div className="absolute right-0 left-0 top-full mt-1 bg-white border border-slate-300 rounded-md shadow-xl p-1 z-50 max-h-48 overflow-y-auto space-y-0.5">
                      {PAGE_BORDER_WIDTH_OPTIONS.map((w) => (
                        <button
                          key={w.value}
                          type="button"
                          onClick={() => {
                            setWidthPt(w.value);
                            setShowWidthDropdown(false);
                          }}
                          className={`w-full px-2 py-1.5 flex items-center justify-between gap-3 rounded-xs text-xs cursor-pointer ${
                            widthPt === w.value
                              ? 'bg-sky-100 text-sky-900 font-bold'
                              : 'hover:bg-slate-100 text-slate-700'
                          }`}
                        >
                          <span className="whitespace-nowrap tabular-nums w-16 text-right">
                            {w.label}
                          </span>
                          <span
                            className="flex-1"
                            style={{
                              height: `${Math.max(1, Math.min(6, w.value))}px`,
                              backgroundColor: borderColor,
                            }}
                          />
                        </button>
                      ))}
                    </div>
                  )}
                </div>

                {/* رسم / صورة */}
                <div>
                  <div className="text-xs font-bold text-slate-800 mb-1">رسم/صورة:</div>
                  <select
                    value={artFrame}
                    onChange={(e) => handleSelectArtFrame(e.target.value)}
                    className="w-full h-8 px-2 bg-white border border-slate-400/90 hover:border-sky-600 rounded-xs text-xs font-semibold text-slate-800 outline-none cursor-pointer"
                  >
                    {PAGE_BORDER_ART_FRAMES.map((art) => (
                      <option key={art.id} value={art.id}>
                        {art.id === 'none' ? '(بلا)' : `${art.badge} ${art.label}`}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              {/* Left Column: معاينة + تطبيق على + خيارات... */}
              <div className="flex flex-col h-full justify-between space-y-3">
                <div>
                  <div className="flex items-center gap-2 mb-1.5">
                    <span className="text-xs font-bold text-slate-800">معاينة</span>
                    <div className="h-px flex-1 bg-slate-200" />
                  </div>
                  <p className="text-[11px] text-slate-600 text-center leading-snug mb-3">
                    انقر على المخطط أدناه أو استخدم الأزرار لتطبيق الحدود
                  </p>

                  {/* Interactive Diagram + Side Buttons */}
                  <div className="flex flex-col items-center gap-2 bg-slate-50/70 border border-slate-200 rounded p-3">
                    <div className="flex items-center gap-3">
                      {/* Right-hand stack: Top & Bottom toggle buttons */}
                      <div className="flex flex-col gap-5">
                        <button
                          type="button"
                          onClick={() => handleToggleSide('top')}
                          title="تبديل الحد العلوي"
                          className={`p-1 border rounded-xs cursor-pointer transition ${
                            sides.top
                              ? 'bg-sky-100 border-sky-600 shadow-inner'
                              : 'bg-white border-slate-300 hover:bg-slate-100'
                          }`}
                        >
                          {renderSideButtonIcon('top', sides.top)}
                        </button>
                        <button
                          type="button"
                          onClick={() => handleToggleSide('bottom')}
                          title="تبديل الحد السفلي"
                          className={`p-1 border rounded-xs cursor-pointer transition ${
                            sides.bottom
                              ? 'bg-sky-100 border-sky-600 shadow-inner'
                              : 'bg-white border-slate-300 hover:bg-slate-100'
                          }`}
                        >
                          {renderSideButtonIcon('bottom', sides.bottom)}
                        </button>
                      </div>

                      {/* Interactive Page Schematic */}
                      <div className="relative w-28 h-28 bg-white border border-slate-200 flex items-center justify-center p-2.5">
                        {/* Office Corner Crop Marks */}
                        <span className="absolute top-1 right-1 w-2 h-2 border-t border-r border-slate-400 pointer-events-none" />
                        <span className="absolute top-1 left-1 w-2 h-2 border-t border-l border-slate-400 pointer-events-none" />
                        <span className="absolute bottom-1 right-1 w-2 h-2 border-b border-r border-slate-400 pointer-events-none" />
                        <span className="absolute bottom-1 left-1 w-2 h-2 border-b border-l border-slate-400 pointer-events-none" />

                        {/* Live Rendered Border Diagram */}
                        <div
                          className="w-full h-full relative flex flex-col justify-center gap-1.5 px-3 py-2 bg-white"
                          style={{
                            borderTop:
                              preset !== 'none' && sides.top
                                ? `${pagePreviewEdge.borderWidthPx}px ${pagePreviewEdge.borderStyle} ${pagePreviewEdge.color}`
                                : '1px solid transparent',
                            borderBottom:
                              preset !== 'none' && sides.bottom
                                ? `${pagePreviewEdge.borderWidthPx}px ${pagePreviewEdge.borderStyle} ${pagePreviewEdge.color}`
                                : '1px solid transparent',
                            borderRight:
                              preset !== 'none' && sides.right
                                ? `${pagePreviewEdge.borderWidthPx}px ${pagePreviewEdge.borderStyle} ${pagePreviewEdge.color}`
                                : '1px solid transparent',
                            borderLeft:
                              preset !== 'none' && sides.left
                                ? `${pagePreviewEdge.borderWidthPx}px ${pagePreviewEdge.borderStyle} ${pagePreviewEdge.color}`
                                : '1px solid transparent',
                            boxShadow:
                              preset === 'shadow' &&
                              (sides.top || sides.bottom || sides.right || sides.left)
                                ? pagePreviewEdge.boxShadow
                                : undefined,
                          }}
                        >
                          {/* Decorative badge if Art selected */}
                          {artFrame !== 'none' && preset !== 'none' && (
                            <span className="absolute -top-2 left-1/2 -translate-x-1/2 bg-white px-1 text-[9px] text-amber-600 font-bold">
                              {PAGE_BORDER_ART_FRAMES.find((a) => a.id === artFrame)?.badge || '❖'}
                            </span>
                          )}

                          {/* Sample text lines */}
                          <div className="h-1 bg-slate-400 w-full rounded-full" />
                          <div className="h-1 bg-slate-400 w-5/6 rounded-full" />
                          <div className="h-1 bg-slate-400 w-full rounded-full" />
                          <div className="h-1 bg-slate-400 w-4/5 rounded-full" />
                          <div className="h-1 bg-slate-400 w-3/4 rounded-full" />

                          {/* Clickable Edge Hotzones */}
                          <button
                            type="button"
                            onClick={() => handleToggleSide('top')}
                            title="انقر لتفعيل/إلغاء الحد العلوي"
                            className="absolute -top-2 left-2 right-2 h-4 cursor-pointer bg-transparent"
                          />
                          <button
                            type="button"
                            onClick={() => handleToggleSide('bottom')}
                            title="انقر لتفعيل/إلغاء الحد السفلي"
                            className="absolute -bottom-2 left-2 right-2 h-4 cursor-pointer bg-transparent"
                          />
                          <button
                            type="button"
                            onClick={() => handleToggleSide('right')}
                            title="انقر لتفعيل/إلغاء الحد الأيمن"
                            className="absolute top-2 bottom-2 -right-2 w-4 cursor-pointer bg-transparent"
                          />
                          <button
                            type="button"
                            onClick={() => handleToggleSide('left')}
                            title="انقر لتفعيل/إلغاء الحد الأيسر"
                            className="absolute top-2 bottom-2 -left-2 w-4 cursor-pointer bg-transparent"
                          />
                        </div>
                      </div>
                    </div>

                    {/* Bottom Row: Left & Right toggle buttons */}
                    <div className="flex items-center gap-6 mr-8">
                      <button
                        type="button"
                        onClick={() => handleToggleSide('right')}
                        title="تبديل الحد الأيمن"
                        className={`p-1 border rounded-xs cursor-pointer transition ${
                          sides.right
                            ? 'bg-sky-100 border-sky-600 shadow-inner'
                            : 'bg-white border-slate-300 hover:bg-slate-100'
                        }`}
                      >
                        {renderSideButtonIcon('right', sides.right)}
                      </button>
                      <button
                        type="button"
                        onClick={() => handleToggleSide('left')}
                        title="تبديل الحد الأيسر"
                        className={`p-1 border rounded-xs cursor-pointer transition ${
                          sides.left
                            ? 'bg-sky-100 border-sky-600 shadow-inner'
                            : 'bg-white border-slate-300 hover:bg-slate-100'
                        }`}
                      >
                        {renderSideButtonIcon('left', sides.left)}
                      </button>
                    </div>
                  </div>
                </div>

                {/* تطبيق على + زر خيارات... */}
                <div className="space-y-2 pt-1">
                  <div>
                    <div className="text-xs font-bold text-slate-800 mb-1">تطبيق على:</div>
                    <select
                      value={applyTo}
                      onChange={(e) => setApplyTo(e.target.value as PageBorderApplyTo)}
                      className="w-full h-8 px-2 bg-white border border-slate-400/90 hover:border-sky-600 rounded-xs text-xs font-semibold text-slate-800 outline-none cursor-pointer"
                    >
                      <option value="whole-document">كامل المستند</option>
                      <option value="current-section">المقطع الحالي</option>
                      <option value="first-page-only">المقطع الحالي - الصفحة الأولى فقط</option>
                      <option value="all-except-first">المقطع الحالي - الكل عدا الصفحة الأولى</option>
                    </select>
                  </div>

                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[10px] text-slate-500 font-semibold truncate">
                      {measureFrom === 'edge' ? 'القياس: حافة الصفحة' : 'القياس: النص'} ({marginsPt.top}pt)
                    </span>
                    <button
                      type="button"
                      onClick={openOptionsDialog}
                      className="px-4 py-1.5 bg-[#e5e7eb] hover:bg-sky-50 border border-slate-400 hover:border-sky-600 rounded-xs text-xs font-bold text-slate-800 cursor-pointer transition flex items-center gap-1.5 shadow-2xs shrink-0"
                    >
                      <SlidersHorizontal className="w-3.5 h-3.5 text-sky-700" />
                      <span>خيارات...</span>
                    </button>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* ================= PARAGRAPH BORDERS TAB (حدود الفقرة) ================= */}
          {activeTab === 'paragraph-borders' && (
            <div className="grid grid-cols-1 md:grid-cols-[122px_1fr_210px] gap-4 items-start">
              <div>
                <div className="text-xs font-bold text-slate-800 mb-2">الإعداد:</div>
                <div className="grid grid-cols-2 md:grid-cols-1 gap-1.5">
                  {(
                    [
                      { id: 'none', label: 'بلا' },
                      { id: 'box', label: 'إحاطة' },
                      { id: 'shadow', label: 'مظلل' },
                      { id: 'custom', label: 'مخصص' },
                    ] as const
                  ).map((item) => (
                    <button
                      key={item.id}
                      type="button"
                      onClick={() => {
                        setParaPreset(item.id);
                        if (item.id === 'none') {
                          setParaSides({ top: false, bottom: false, right: false, left: false });
                        } else {
                          setParaSides({ top: true, bottom: true, right: true, left: true });
                        }
                      }}
                      className={`flex items-center gap-2 p-1.5 rounded-sm border text-right cursor-pointer transition ${
                        paraPreset === item.id
                          ? 'bg-sky-50 border-sky-600 ring-1 ring-sky-600 font-bold'
                          : 'bg-white border-transparent hover:bg-slate-50 hover:border-slate-300 font-semibold'
                      }`}
                    >
                      {renderPresetIcon(item.id, paraPreset === item.id)}
                      <span className="text-[11px]">{item.label}</span>
                    </button>
                  ))}
                </div>
              </div>

              <div className="space-y-2.5">
                <div>
                  <div className="text-xs font-bold text-slate-800 mb-1">نمط حد الفقرة:</div>
                  <div className="border border-slate-400/80 bg-white h-[136px] overflow-y-auto p-1 space-y-0.5 rounded-xs">
                    {PAGE_BORDER_PATTERNS.slice(0, 8).map((pat) => (
                      <button
                        key={pat.id}
                        type="button"
                        onClick={() => {
                          setParaPattern(pat.id);
                          if (paraPreset === 'none') {
                            setParaPreset('box');
                            setParaSides({ top: true, bottom: true, right: true, left: true });
                          }
                        }}
                        className={`w-full px-2 py-1 rounded-xs cursor-pointer ${
                          paraPattern === pat.id && paraPreset !== 'none'
                            ? 'border border-dashed border-sky-700 bg-sky-50/70'
                            : 'hover:bg-slate-100'
                        }`}
                      >
                        {renderPatternSvgPreview(pat.id, paraColor, paraWidthPt)}
                      </button>
                    ))}
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <div className="text-xs font-bold text-slate-800 mb-1">اللون:</div>
                    <div className="flex items-center gap-1.5 border border-slate-300 rounded-xs px-2 h-8">
                      <input
                        type="color"
                        value={paraColor}
                        onChange={(e) => setParaColor(e.target.value)}
                        className="w-6 h-5 cursor-pointer border-0 bg-transparent"
                      />
                      <span className="text-[11px] font-mono text-slate-600">{paraColor}</span>
                    </div>
                  </div>
                  <div>
                    <div className="text-xs font-bold text-slate-800 mb-1">العرض:</div>
                    <select
                      value={paraWidthPt}
                      onChange={(e) => setParaWidthPt(Number(e.target.value))}
                      className="w-full h-8 px-2 bg-white border border-slate-300 rounded-xs text-xs font-semibold outline-none"
                    >
                      {PAGE_BORDER_WIDTH_OPTIONS.map((w) => (
                        <option key={w.value} value={w.value}>
                          {w.label}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>
              </div>

              <div className="space-y-2.5">
                <div className="text-xs font-bold text-slate-800">معاينة حدود الفقرة</div>
                <div className="flex flex-col items-center gap-2 bg-slate-50/70 border border-slate-200 rounded p-3">
                  <div
                    className="w-28 h-24 bg-white p-2.5 flex flex-col justify-center gap-1.5"
                    style={{
                      borderTop:
                        paraPreset !== 'none' && paraSides.top
                          ? `${paraPreviewEdge.borderWidthPx}px ${paraPreviewEdge.borderStyle} ${paraPreviewEdge.color}`
                          : '1px dashed #e2e8f0',
                      borderBottom:
                        paraPreset !== 'none' && paraSides.bottom
                          ? `${paraPreviewEdge.borderWidthPx}px ${paraPreviewEdge.borderStyle} ${paraPreviewEdge.color}`
                          : '1px dashed #e2e8f0',
                      borderRight:
                        paraPreset !== 'none' && paraSides.right
                          ? `${paraPreviewEdge.borderWidthPx}px ${paraPreviewEdge.borderStyle} ${paraPreviewEdge.color}`
                          : '1px dashed #e2e8f0',
                      borderLeft:
                        paraPreset !== 'none' && paraSides.left
                          ? `${paraPreviewEdge.borderWidthPx}px ${paraPreviewEdge.borderStyle} ${paraPreviewEdge.color}`
                          : '1px dashed #e2e8f0',
                      boxShadow: paraPreset === 'shadow' ? paraPreviewEdge.boxShadow : undefined,
                    }}
                  >
                    <div className="h-1 bg-slate-400 w-full rounded-full" />
                    <div className="h-1 bg-slate-400 w-4/5 rounded-full" />
                    <div className="h-1 bg-slate-400 w-full rounded-full" />
                  </div>
                  <div className="flex items-center gap-1.5">
                    {(['top', 'bottom', 'right', 'left'] as Array<keyof PageBorderSides>).map((s) => (
                      <button
                        key={s}
                        type="button"
                        onClick={() => {
                          const next = { ...paraSides, [s]: !paraSides[s] };
                          setParaSides(next);
                          setParaPreset(
                            !next.top && !next.bottom && !next.right && !next.left
                              ? 'none'
                              : next.top && next.bottom && next.right && next.left
                              ? 'box'
                              : 'custom'
                          );
                        }}
                        className={`p-1 border rounded-xs cursor-pointer ${
                          paraSides[s] ? 'bg-sky-100 border-sky-600' : 'bg-white border-slate-300'
                        }`}
                      >
                        {renderSideButtonIcon(s, paraSides[s])}
                      </button>
                    ))}
                  </div>
                </div>
                <p className="text-[11px] text-slate-500">
                  سيتم تطبيق الحد على الفقرة المحددة حالياً في المحرر عند النقر على «موافق».
                </p>
              </div>
            </div>
          )}

          {/* ================= SHADING TAB (تظليل) ================= */}
          {activeTab === 'shading' && (
            <div className="grid grid-cols-1 md:grid-cols-[1fr_220px] gap-4">
              <div className="space-y-3">
                <div>
                  <div className="text-xs font-bold text-slate-800 mb-1.5">نطاق التظليل:</div>
                  <div className="grid grid-cols-2 gap-2">
                    <button
                      type="button"
                      onClick={() => setShadingTarget('paragraph')}
                      className={`py-1.5 px-2.5 rounded-sm border text-xs font-bold cursor-pointer ${
                        shadingTarget === 'paragraph'
                          ? 'bg-sky-50 border-sky-600 text-sky-900'
                          : 'bg-white border-slate-300 text-slate-700'
                      }`}
                    >
                      تظليل الفقرة الحالية
                    </button>
                    <button
                      type="button"
                      onClick={() => setShadingTarget('page')}
                      className={`py-1.5 px-2.5 rounded-sm border text-xs font-bold cursor-pointer ${
                        shadingTarget === 'page'
                          ? 'bg-sky-50 border-sky-600 text-sky-900'
                          : 'bg-white border-slate-300 text-slate-700'
                      }`}
                    >
                      لون خلفية الصفحة
                    </button>
                  </div>
                </div>

                <div>
                  <div className="text-xs font-bold text-slate-800 mb-1.5">تعبئة اللون:</div>
                  <div className="grid grid-cols-6 gap-2 p-2.5 border border-slate-300 rounded bg-slate-50/50">
                    {[
                      'transparent',
                      '#ffffff',
                      '#f8fafc',
                      '#eff6ff',
                      '#fef9c3',
                      '#ffedd5',
                      '#dcfce7',
                      '#f1f5f9',
                      '#dbeafe',
                      '#fde68a',
                      '#fecaca',
                      '#e9d5ff',
                    ].map((c) => {
                      const activeColor = shadingTarget === 'page' ? pageShadeColor : shadingColor;
                      const isSel = activeColor.toLowerCase() === c.toLowerCase();
                      return (
                        <button
                          key={c}
                          type="button"
                          onClick={() =>
                            shadingTarget === 'page'
                              ? setPageShadeColor(c === 'transparent' ? '#ffffff' : c)
                              : setShadingColor(c)
                          }
                          className={`h-7 rounded-xs border flex items-center justify-center text-[10px] font-bold cursor-pointer ${
                            isSel ? 'ring-2 ring-sky-600 border-sky-700' : 'border-slate-300'
                          }`}
                          style={{ backgroundColor: c === 'transparent' ? '#ffffff' : c }}
                        >
                          {c === 'transparent' ? 'بلا' : ''}
                        </button>
                      );
                    })}
                  </div>
                  <div className="mt-2 flex items-center justify-between text-xs font-semibold text-slate-700">
                    <span>لون مخصص للتعبئة:</span>
                    <input
                      type="color"
                      value={
                        shadingTarget === 'page'
                          ? pageShadeColor
                          : shadingColor === 'transparent'
                          ? '#ffffff'
                          : shadingColor
                      }
                      onChange={(e) =>
                        shadingTarget === 'page'
                          ? setPageShadeColor(e.target.value)
                          : setShadingColor(e.target.value)
                      }
                      className="w-8 h-6 border border-slate-300 rounded cursor-pointer"
                    />
                  </div>
                </div>
              </div>

              <div className="space-y-2">
                <div className="text-xs font-bold text-slate-800">معاينة التظليل</div>
                <div
                  className="h-36 border border-slate-300 rounded p-4 flex flex-col justify-center gap-2"
                  style={{
                    backgroundColor: shadingTarget === 'page' ? pageShadeColor : '#ffffff',
                  }}
                >
                  <div
                    className="p-2.5 rounded border border-slate-200/70 space-y-1.5"
                    style={{
                      backgroundColor:
                        shadingTarget === 'paragraph' && shadingColor !== 'transparent'
                          ? shadingColor
                          : 'transparent',
                    }}
                  >
                    <div className="h-1.5 bg-slate-700/70 w-full rounded-full" />
                    <div className="h-1.5 bg-slate-700/70 w-4/5 rounded-full" />
                    <div className="h-1.5 bg-slate-700/70 w-5/6 rounded-full" />
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* ================= PAGE LINES TAB (تسطير الصفحة - محفوظ) ================= */}
          {activeTab === 'lines' && (
            <div className="space-y-3">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5 max-h-56 overflow-y-auto pl-1">
                {PAGE_LINE_PRESETS.map((p) => {
                  const isSelected = lineStyle === p.id;
                  return (
                    <button
                      key={p.id}
                      type="button"
                      onClick={() => {
                        setLineStyle(p.id);
                        if (p.defaultSpacing) setLineSpacing(p.defaultSpacing);
                        if (p.defaultColor) setLineColor(p.defaultColor);
                        if (p.defaultMarginRule !== undefined) setLineMarginRule(p.defaultMarginRule);
                      }}
                      className={`w-full text-right p-2 rounded-lg border text-xs transition flex items-center justify-between gap-2 cursor-pointer ${
                        isSelected
                          ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950 font-bold shadow-2xs'
                          : 'border-slate-200 hover:bg-sky-50 text-slate-700'
                      }`}
                    >
                      <div className="flex items-center gap-2 min-w-0">
                        {renderLineMiniPreview(p.id)}
                        <div className="min-w-0">
                          <div className="font-bold truncate">{p.name}</div>
                          <div className="text-[10px] text-slate-500 font-normal truncate">
                            {p.description}
                          </div>
                        </div>
                      </div>
                      {isSelected && <Check className="w-3.5 h-3.5 text-amber-700 shrink-0" />}
                    </button>
                  );
                })}
              </div>

              <div className="pt-2.5 border-t border-slate-200 grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                <div className="flex items-center justify-between text-[11px] font-bold text-slate-700">
                  <span>لون التسطير:</span>
                  <div className="flex items-center gap-1.5">
                    {PAGE_LINE_COLOR_SWATCHES.map((swatch) => (
                      <button
                        key={swatch.color}
                        type="button"
                        onClick={() => setLineColor(swatch.color)}
                        className={`w-4.5 h-4.5 rounded-full border cursor-pointer transition ${
                          lineColor.toLowerCase() === swatch.color.toLowerCase()
                            ? 'ring-2 ring-amber-500 scale-110'
                            : 'border-slate-300'
                        }`}
                        style={{ backgroundColor: swatch.color }}
                        title={swatch.label}
                      />
                    ))}
                    <input
                      type="color"
                      value={lineColor}
                      onChange={(e) => setLineColor(e.target.value)}
                      className="w-5 h-5 p-0 border border-slate-300 rounded cursor-pointer bg-transparent"
                    />
                  </div>
                </div>

                <div className="flex items-center justify-between text-[11px] font-bold text-slate-700">
                  <span>تباعد الأسطر:</span>
                  <div className="flex items-center gap-1">
                    {PAGE_LINE_SPACING_OPTIONS.map((opt) => (
                      <button
                        key={opt.value}
                        type="button"
                        onClick={() => {
                          setLineSpacing(opt.value);
                          if (lineStyle === 'none') setLineStyle('ruled');
                        }}
                        className={`px-1.5 py-0.5 rounded text-[10px] border cursor-pointer transition ${
                          lineSpacing === opt.value
                            ? 'bg-sky-700 text-white border-sky-700 font-bold'
                            : 'bg-slate-100 border-slate-300 text-slate-700 hover:bg-sky-50'
                        }`}
                      >
                        {opt.label}
                      </button>
                    ))}
                  </div>
                </div>

                <div className="flex items-center justify-between text-[11px] font-bold text-slate-700">
                  <span>وضوح الخطوط:</span>
                  <div className="flex items-center gap-1">
                    {[
                      { val: 0.45, label: 'خفيف' },
                      { val: 0.78, label: 'قياسي' },
                      { val: 1, label: 'واضح' },
                    ].map((op) => (
                      <button
                        key={op.val}
                        type="button"
                        onClick={() => setLineOpacity(op.val)}
                        className={`px-2 py-0.5 rounded text-[10px] border cursor-pointer transition ${
                          Math.abs(lineOpacity - op.val) < 0.08
                            ? 'bg-sky-700 text-white border-sky-700 font-bold'
                            : 'bg-slate-100 border-slate-300 text-slate-700 hover:bg-sky-50'
                        }`}
                      >
                        {op.label}
                      </button>
                    ))}
                  </div>
                </div>

                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-bold text-slate-700">خط الهامش العمودي:</span>
                  <button
                    type="button"
                    onClick={() => {
                      const next = !lineMarginRule;
                      setLineMarginRule(next);
                      if (lineStyle === 'none' && next) setLineStyle('ruled');
                    }}
                    className={`px-2.5 py-1 rounded border text-[11px] font-bold cursor-pointer transition ${
                      lineMarginRule
                        ? 'bg-gradient-to-b from-amber-100 via-yellow-100 to-orange-100 border-amber-400 text-amber-950'
                        : 'bg-[#eef3f9] border-slate-300 text-slate-700 hover:bg-sky-50'
                    }`}
                  >
                    {lineMarginRule ? 'مفعل ✓' : 'معطل'}
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Bottom Footer Action Bar (موافق / إلغاء الأمر / خط أفقي) */}
        <div className="px-3.5 py-2.5 bg-[#f3f4f6] border-t border-slate-300 flex items-center justify-between gap-2">
          <div>
            {(activeTab === 'paragraph-borders' || activeTab === 'page-border') && (
              <button
                type="button"
                onClick={handleInsertHorizontalRule}
                className="px-3 py-1.5 bg-[#e5e7eb] hover:bg-slate-200 border border-slate-400 rounded-xs text-xs font-semibold text-slate-800 cursor-pointer flex items-center gap-1"
              >
                <Minus className="w-3.5 h-3.5" />
                <span>خط أفقي...</span>
              </button>
            )}
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={handleConfirmAll}
              className="px-6 py-1.5 bg-white hover:bg-sky-50 border-2 border-sky-600 rounded-xs text-xs font-bold text-slate-900 cursor-pointer shadow-2xs transition"
            >
              موافق
            </button>
            <button
              type="button"
              onClick={onClose}
              className="px-5 py-1.5 bg-[#e5e7eb] hover:bg-slate-200 border border-slate-400 rounded-xs text-xs font-semibold text-slate-800 cursor-pointer transition"
            >
              إلغاء الأمر
            </button>
          </div>
        </div>
      </div>

      {/* ================= SUB-MODAL: خيارات الحدود والتظليل ================= */}
      {showOptionsModal && (
        <div
          className="fixed inset-0 bg-slate-900/40 flex items-center justify-center p-3 z-[100000]"
          dir="rtl"
          onMouseDown={(e) => {
            if (e.target === e.currentTarget) setShowOptionsModal(false);
          }}
        >
          <div className="w-[360px] max-w-[95vw] bg-[#f8f9fa] border border-slate-400 rounded-md shadow-2xl text-slate-900 overflow-hidden">
            {/* Title Bar */}
            <div className="flex items-center justify-between px-3 py-2 bg-white border-b border-slate-200">
              <h3 className="text-xs font-bold text-slate-800">خيارات الحدود والتظليل</h3>
              <div className="flex items-center gap-1">
                <span className="p-0.5 text-slate-400">
                  <HelpCircle className="w-3.5 h-3.5" />
                </span>
                <button
                  type="button"
                  onClick={() => setShowOptionsModal(false)}
                  className="p-0.5 text-slate-500 hover:text-rose-600 cursor-pointer"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="p-3.5 space-y-3.5">
              {/* هامش */}
              <div className="space-y-2">
                <div className="flex items-center gap-2">
                  <span className="text-xs font-bold text-slate-800">هامش</span>
                  <div className="h-px flex-1 bg-slate-300" />
                </div>

                <div className="grid grid-cols-2 gap-x-4 gap-y-2">
                  {renderNumericSpinner('أعلى:', draftMarginsPt.top, (v) =>
                    setDraftMarginsPt((p) => ({ ...p, top: v }))
                  )}
                  {renderNumericSpinner('يسار:', draftMarginsPt.left, (v) =>
                    setDraftMarginsPt((p) => ({ ...p, left: v }))
                  )}
                  {renderNumericSpinner('أسفل:', draftMarginsPt.bottom, (v) =>
                    setDraftMarginsPt((p) => ({ ...p, bottom: v }))
                  )}
                  {renderNumericSpinner('يمين:', draftMarginsPt.right, (v) =>
                    setDraftMarginsPt((p) => ({ ...p, right: v }))
                  )}
                </div>

                {/* Quick point presets for immediate zero-gap edge or Office 24pt */}
                <div className="flex flex-wrap items-center gap-1 pt-0.5">
                  <button
                    type="button"
                    onClick={() => setDraftMarginsPt({ top: 0, bottom: 0, right: 0, left: 0 })}
                    className="px-2 py-0.5 text-[10px] font-bold bg-white hover:bg-sky-50 border border-slate-300 rounded-xs text-slate-700 cursor-pointer"
                  >
                    حافة الورقة تماماً (0 نقطة)
                  </button>
                  <button
                    type="button"
                    onClick={() => setDraftMarginsPt({ ...DEFAULT_BORDER_MARGINS_PT })}
                    className="px-2 py-0.5 text-[10px] font-bold bg-white hover:bg-sky-50 border border-slate-300 rounded-xs text-slate-700 cursor-pointer"
                  >
                    متوازن (14 نقطة)
                  </button>
                  <button
                    type="button"
                    onClick={() => setDraftMarginsPt({ ...OFFICE_DEFAULT_BORDER_MARGINS_PT })}
                    className="px-2 py-0.5 text-[10px] font-bold bg-white hover:bg-sky-50 border border-slate-300 rounded-xs text-slate-700 cursor-pointer"
                  >
                    أوفيس (24 نقطة)
                  </button>
                </div>

                {/* القياس من: */}
                <div className="flex items-center justify-end gap-2 pt-1">
                  <label className="text-xs font-semibold text-slate-700">القياس من:</label>
                  <select
                    value={draftMeasureFrom}
                    onChange={(e) => setDraftMeasureFrom(e.target.value as PageBorderMeasureFrom)}
                    className="w-36 h-7 px-2 bg-white border border-slate-400 rounded-xs text-xs font-semibold text-slate-800 outline-none cursor-pointer"
                  >
                    <option value="edge">حافة الصفحة</option>
                    <option value="text">النص</option>
                  </select>
                </div>
              </div>

              {/* خيارات */}
              <div className="space-y-1.5">
                <div className="flex items-center gap-2">
                  <span className="text-xs font-bold text-slate-800">خيارات</span>
                  <div className="h-px flex-1 bg-slate-300" />
                </div>

                <label
                  className={`flex items-center gap-2 text-xs cursor-pointer ${
                    draftMeasureFrom === 'edge' ? 'text-slate-400' : 'text-slate-800 font-semibold'
                  }`}
                >
                  <input
                    type="checkbox"
                    checked={draftAlignWithText}
                    disabled={draftMeasureFrom === 'edge'}
                    onChange={(e) => setDraftAlignWithText(e.target.checked)}
                    className="accent-sky-700 w-3.5 h-3.5"
                  />
                  <span>محاذاة حدود الفقرات وحواف الجداول مع حدود الصفحة</span>
                </label>

                <label className="flex items-center gap-2 text-xs text-slate-800 font-semibold cursor-pointer">
                  <input
                    type="checkbox"
                    checked={draftAlwaysInFront}
                    onChange={(e) => setDraftAlwaysInFront(e.target.checked)}
                    className="accent-sky-700 w-3.5 h-3.5"
                  />
                  <span>عرض في المقدمة دوماً</span>
                </label>

                <label className="flex items-center gap-2 text-xs text-slate-800 font-semibold cursor-pointer">
                  <input
                    type="checkbox"
                    checked={draftSurroundHeader}
                    onChange={(e) => setDraftSurroundHeader(e.target.checked)}
                    className="accent-sky-700 w-3.5 h-3.5"
                  />
                  <span>إحاطة رأس الصفحة</span>
                </label>

                <label className="flex items-center gap-2 text-xs text-slate-800 font-semibold cursor-pointer">
                  <input
                    type="checkbox"
                    checked={draftSurroundFooter}
                    onChange={(e) => setDraftSurroundFooter(e.target.checked)}
                    className="accent-sky-700 w-3.5 h-3.5"
                  />
                  <span>إحاطة تذييل الصفحة</span>
                </label>
              </div>

              {/* معاينة Options */}
              <div className="space-y-1.5">
                <div className="flex items-center gap-2">
                  <span className="text-xs font-bold text-slate-800">معاينة</span>
                  <div className="h-px flex-1 bg-slate-300" />
                </div>

                <div className="bg-white border border-slate-200 rounded py-3 flex items-center justify-center">
                  {/* Outer Physical A4 Paper Box */}
                  <div className="relative w-28 h-28 bg-white border border-slate-300 shadow-2xs">
                    {/* Inner Border Frame reflecting draftMeasureFrom & draftMarginsPt */}
                    <div
                      className="absolute bg-white flex flex-col justify-center gap-1.5 px-2.5"
                      style={{
                        top:
                          draftMeasureFrom === 'edge'
                            ? `${Math.min(18, Math.round(draftMarginsPt.top * 0.35))}px`
                            : `${Math.max(4, 18 - Math.round(draftMarginsPt.top * 0.35))}px`,
                        bottom:
                          draftMeasureFrom === 'edge'
                            ? `${Math.min(18, Math.round(draftMarginsPt.bottom * 0.35))}px`
                            : `${Math.max(4, 18 - Math.round(draftMarginsPt.bottom * 0.35))}px`,
                        right:
                          draftMeasureFrom === 'edge'
                            ? `${Math.min(18, Math.round(draftMarginsPt.right * 0.35))}px`
                            : `${Math.max(4, 18 - Math.round(draftMarginsPt.right * 0.35))}px`,
                        left:
                          draftMeasureFrom === 'edge'
                            ? `${Math.min(18, Math.round(draftMarginsPt.left * 0.35))}px`
                            : `${Math.max(4, 18 - Math.round(draftMarginsPt.left * 0.35))}px`,
                        borderTop: sides.top
                          ? `${pagePreviewEdge.borderWidthPx}px ${pagePreviewEdge.borderStyle} ${pagePreviewEdge.color}`
                          : 'none',
                        borderBottom: sides.bottom
                          ? `${pagePreviewEdge.borderWidthPx}px ${pagePreviewEdge.borderStyle} ${pagePreviewEdge.color}`
                          : 'none',
                        borderRight: sides.right
                          ? `${pagePreviewEdge.borderWidthPx}px ${pagePreviewEdge.borderStyle} ${pagePreviewEdge.color}`
                          : 'none',
                        borderLeft: sides.left
                          ? `${pagePreviewEdge.borderWidthPx}px ${pagePreviewEdge.borderStyle} ${pagePreviewEdge.color}`
                          : 'none',
                      }}
                    >
                      <div className="h-1 bg-slate-400 w-full rounded-full" />
                      <div className="h-1 bg-slate-400 w-4/5 rounded-full" />
                      <div className="h-1 bg-slate-400 w-full rounded-full" />
                      <div className="h-1 bg-slate-400 w-3/4 rounded-full" />
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* Sub-Modal Footer */}
            <div className="px-3.5 py-2.5 bg-[#f3f4f6] border-t border-slate-300 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={confirmOptionsDialog}
                className="px-5 py-1 bg-white hover:bg-sky-50 border-2 border-sky-600 rounded-xs text-xs font-bold text-slate-900 cursor-pointer"
              >
                موافق
              </button>
              <button
                type="button"
                onClick={() => setShowOptionsModal(false)}
                className="px-4 py-1 bg-[#e5e7eb] hover:bg-slate-200 border border-slate-400 rounded-xs text-xs font-semibold text-slate-800 cursor-pointer"
              >
                إلغاء الأمر
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

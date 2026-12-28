import React from 'react';
import { PageBorderSides, WordDocumentState } from '../../types';
import {
  adjustHexColor,
  PT_TO_PX,
  ResolvedPageBorderLayout,
  resolvePageBorderLayout,
} from '../../utils/pageBorderConfig';
import { buildPageLinesOverlayHtml, resolvePageLineLayout } from '../../utils/pageLinesConfig';
import {
  buildPageBackgroundLayerHtml,
  ResolvedPageBackground,
  resolvePageBackground,
} from '../../utils/pageBackgroundConfig';

interface PageBorderDecoratorProps {
  docState: WordDocumentState;
  pageWidthCm: number;
  pageHeightCm: number;
  totalPages?: number;
  pageNumber?: number;
}

const renderSvgDashedEdge = (
  edge: 'top' | 'bottom' | 'right' | 'left',
  patternId: string,
  color: string,
  widthPt: number
) => {
  const strokePx = Math.max(1, widthPt * PT_TO_PX);
  let dash = '6,4';
  if (patternId === 'dotted') dash = `${Math.max(1.5, strokePx)},${Math.max(2.5, strokePx * 1.4)}`;
  else if (patternId === 'dashed-wide') dash = `${Math.max(10, strokePx * 4)},${Math.max(4, strokePx * 1.8)}`;
  else if (patternId === 'dash-dot') dash = `${Math.max(9, strokePx * 3.5)},3,${Math.max(2, strokePx)},3`;
  else if (patternId === 'dash-dot-dot') dash = `${Math.max(9, strokePx * 3.5)},3,${Math.max(2, strokePx)},3,${Math.max(2, strokePx)},3`;

  const isHorizontal = edge === 'top' || edge === 'bottom';
  const style: React.CSSProperties = {
    position: 'absolute',
    pointerEvents: 'none',
    ...(edge === 'top' ? { top: 0, left: 0, right: 0, height: `${strokePx + 2}px` } : {}),
    ...(edge === 'bottom' ? { bottom: 0, left: 0, right: 0, height: `${strokePx + 2}px` } : {}),
    ...(edge === 'right' ? { top: 0, bottom: 0, right: 0, width: `${strokePx + 2}px` } : {}),
    ...(edge === 'left' ? { top: 0, bottom: 0, left: 0, width: `${strokePx + 2}px` } : {}),
  };

  return (
    <svg
      key={`svg-${edge}`}
      xmlns="http://www.w3.org/2000/svg"
      style={style}
      width="100%"
      height="100%"
      preserveAspectRatio="none"
    >
      <line
        x1={isHorizontal ? '0' : '50%'}
        y1={isHorizontal ? '50%' : '0'}
        x2={isHorizontal ? '100%' : '50%'}
        y2={isHorizontal ? '50%' : '100%'}
        stroke={color}
        strokeWidth={strokePx}
        strokeDasharray={dash}
      />
    </svg>
  );
};

const renderSvgDashedEdgeHtml = (
  edge: 'top' | 'bottom' | 'right' | 'left',
  patternId: string,
  color: string,
  widthPt: number
): string => {
  const strokePx = Math.max(1, widthPt * PT_TO_PX);
  let dash = '6,4';
  if (patternId === 'dotted') dash = `${Math.max(1.5, strokePx)},${Math.max(2.5, strokePx * 1.4)}`;
  else if (patternId === 'dashed-wide') dash = `${Math.max(10, strokePx * 4)},${Math.max(4, strokePx * 1.8)}`;
  else if (patternId === 'dash-dot') dash = `${Math.max(9, strokePx * 3.5)},3,${Math.max(2, strokePx)},3`;
  else if (patternId === 'dash-dot-dot') dash = `${Math.max(9, strokePx * 3.5)},3,${Math.max(2, strokePx)},3,${Math.max(2, strokePx)},3`;

  const isHorizontal = edge === 'top' || edge === 'bottom';
  const posCss =
    edge === 'top'
      ? `top: 0; left: 0; right: 0; height: ${strokePx + 2}px;`
      : edge === 'bottom'
      ? `bottom: 0; left: 0; right: 0; height: ${strokePx + 2}px;`
      : edge === 'right'
      ? `top: 0; bottom: 0; right: 0; width: ${strokePx + 2}px;`
      : `top: 0; bottom: 0; left: 0; width: ${strokePx + 2}px;`;

  return `<svg xmlns="http://www.w3.org/2000/svg" style="position: absolute; pointer-events: none; ${posCss}" width="100%" height="100%" preserveAspectRatio="none"><line x1="${
    isHorizontal ? '0' : '50%'
  }" y1="${isHorizontal ? '50%' : '0'}" x2="${isHorizontal ? '100%' : '50%'}" y2="${
    isHorizontal ? '50%' : '100%'
  }" stroke="${color}" stroke-width="${strokePx}" stroke-dasharray="${dash}" /></svg>`;
};

const buildPerSideCssProps = (
  sides: PageBorderSides,
  borderRule: string,
  bottomLeftDarkRule?: string
): React.CSSProperties => ({
  borderTop: sides.top ? borderRule : 'none',
  borderRight: sides.right ? borderRule : 'none',
  borderBottom: sides.bottom ? (bottomLeftDarkRule || borderRule) : 'none',
  borderLeft: sides.left ? (bottomLeftDarkRule || borderRule) : 'none',
});

const buildPerSideCssString = (
  sides: PageBorderSides,
  borderRule: string,
  bottomLeftDarkRule?: string
): string => {
  const bRule = bottomLeftDarkRule || borderRule;
  return [
    `border-top: ${sides.top ? borderRule : 'none'};`,
    `border-right: ${sides.right ? borderRule : 'none'};`,
    `border-bottom: ${sides.bottom ? bRule : 'none'};`,
    `border-left: ${sides.left ? bRule : 'none'};`,
  ].join(' ');
};

const renderCornerArabesqueSvg = (
  positionStyle: React.CSSProperties,
  color: string,
  key: string
) => (
  <svg
    key={key}
    style={{
      position: 'absolute',
      width: '64px',
      height: '64px',
      pointerEvents: 'none',
      ...positionStyle,
    }}
    viewBox="0 0 64 64"
    fill="none"
    xmlns="http://www.w3.org/2000/svg"
  >
    <path
      d="M0 0 L64 0 L64 12 C40 12 28 20 20 28 C12 36 12 48 12 64 L0 64 Z"
      fill={color}
      fillOpacity="0.12"
    />
    <path
      d="M60 4 C42 4 30 14 22 22 C14 30 4 42 4 60"
      stroke={color}
      strokeWidth="2.5"
      strokeLinecap="round"
    />
    <path
      d="M52 4 C38 6 28 16 20 24 C12 32 6 42 4 52"
      stroke="#d97706"
      strokeWidth="1.5"
      strokeLinecap="round"
    />
    <circle cx="16" cy="16" r="4" fill={color} />
    <circle cx="16" cy="16" r="2" fill="#fbbf24" />
    <circle cx="36" cy="10" r="2.5" fill={color} />
    <circle cx="10" cy="36" r="2.5" fill={color} />
    <path d="M16 6 L16 10 M16 22 L16 26 M6 16 L10 16 M22 16 L26 16" stroke="#d97706" strokeWidth="1.2" />
  </svg>
);

const renderCornerArabesqueHtml = (transformAndPosCss: string, color: string): string => `
  <svg style="position: absolute; width: 64px; height: 64px; pointer-events: none; ${transformAndPosCss}" viewBox="0 0 64 64" fill="none" xmlns="http://www.w3.org/2000/svg">
    <path d="M0 0 L64 0 L64 12 C40 12 28 20 20 28 C12 36 12 48 12 64 L0 64 Z" fill="${color}" fill-opacity="0.12" />
    <path d="M60 4 C42 4 30 14 22 22 C14 30 4 42 4 60" stroke="${color}" stroke-width="2.5" stroke-linecap="round" />
    <path d="M52 4 C38 6 28 16 20 24 C12 32 6 42 4 52" stroke="#d97706" stroke-width="1.5" stroke-linecap="round" />
    <circle cx="16" cy="16" r="4" fill="${color}" />
    <circle cx="16" cy="16" r="2" fill="#fbbf24" />
    <circle cx="36" cy="10" r="2.5" fill="${color}" />
    <circle cx="10" cy="36" r="2.5" fill="${color}" />
    <path d="M16 6 L16 10 M16 22 L16 26 M6 16 L10 16 M22 16 L26 16" stroke="#d97706" stroke-width="1.2" />
  </svg>
`;

const renderFrameReact = (resolved: ResolvedPageBorderLayout, pageNumber: number = 1) => {
  const { artFrame, patternId, preset, sides, color, widthPt } = resolved;
  const effectiveStyle = artFrame !== 'none' ? artFrame : patternId;
  const shadowCss =
    preset === 'shadow' || effectiveStyle === 'shadow'
      ? `4px 4px 0 ${adjustHexColor(color, 35)}66, 0 6px 18px rgba(0,0,0,0.08)`
      : effectiveStyle === 'classic'
      ? '0 4px 12px rgba(0,0,0,0.06)'
      : undefined;

  // 1. ROYAL / ISLAMIC ORNAMENTAL FRAME
  if (effectiveStyle === 'royal' || effectiveStyle === 'islamic' || effectiveStyle === 'andalous' || effectiveStyle === 'diwani') {
    const outerW = Math.max(widthPt, 2);
    return (
      <div style={{ width: '100%', height: '100%', position: 'relative', boxSizing: 'border-box', pointerEvents: 'none', boxShadow: shadowCss }}>
        <div
          style={{
            position: 'absolute',
            inset: 0,
            boxSizing: 'border-box',
            borderRadius: '2px',
            ...buildPerSideCssProps(sides, `${outerW}pt solid ${color}`),
          }}
        />
        <div
          style={{
            position: 'absolute',
            top: sides.top ? '6px' : 0,
            right: sides.right ? '6px' : 0,
            bottom: sides.bottom ? '6px' : 0,
            left: sides.left ? '6px' : 0,
            boxSizing: 'border-box',
            borderRadius: '2px',
            opacity: 0.85,
            ...buildPerSideCssProps(sides, `1px solid ${color}`),
          }}
        />
        <div
          style={{
            position: 'absolute',
            top: sides.top ? '10px' : 0,
            right: sides.right ? '10px' : 0,
            bottom: sides.bottom ? '10px' : 0,
            left: sides.left ? '10px' : 0,
            boxSizing: 'border-box',
            borderRadius: '2px',
            opacity: 0.5,
            ...buildPerSideCssProps(sides, `0.5px dashed ${color}`),
          }}
        />
        {(sides.top && sides.right) && renderCornerArabesqueSvg({ top: 0, right: 0, transform: 'scaleX(-1)' }, color, 'tr')}
        {(sides.top && sides.left) && renderCornerArabesqueSvg({ top: 0, left: 0 }, color, 'tl')}
        {(sides.bottom && sides.right) && renderCornerArabesqueSvg({ bottom: 0, right: 0, transform: 'scale(-1)' }, color, 'br')}
        {(sides.bottom && sides.left) && renderCornerArabesqueSvg({ bottom: 0, left: 0, transform: 'scaleY(-1)' }, color, 'bl')}

        {sides.top && (
          <div
            style={{
              position: 'absolute',
              top: 0,
              left: '50%',
              transform: 'translate(-50%, -50%)',
              backgroundColor: '#ffffff',
              padding: '2px 12px',
              border: '1px solid #f59e0b',
              borderRadius: '9999px',
              display: 'flex',
              alignItems: 'center',
              gap: '4px',
              boxShadow: '0 1px 2px rgba(0,0,0,0.05)',
            }}
          >
            <span style={{ color: '#d97706', fontSize: '12px' }}>◈</span>
            <span style={{ color: '#1e3a8a', fontSize: '12px', fontWeight: 700, fontFamily: 'serif' }}>❖</span>
            <span style={{ color: '#d97706', fontSize: '12px' }}>◈</span>
          </div>
        )}

        {sides.bottom && (
          <div
            style={{
              position: 'absolute',
              bottom: 0,
              left: '50%',
              transform: 'translate(-50%, 50%)',
              backgroundColor: color,
              color: '#ffffff',
              width: '24px',
              height: '24px',
              borderRadius: '9999px',
              border: '2px solid #f59e0b',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              fontWeight: 700,
              fontSize: '11px',
              boxShadow: '0 1px 3px rgba(0,0,0,0.2)',
            }}
          >
            {pageNumber}
          </div>
        )}
      </div>
    );
  }

  // 2. CERTIFICATE FRAME
  if (effectiveStyle === 'certificate') {
    const outerW = Math.max(widthPt, 3);
    return (
      <div style={{ width: '100%', height: '100%', position: 'relative', boxSizing: 'border-box', pointerEvents: 'none', boxShadow: shadowCss }}>
        <div style={{ position: 'absolute', inset: 0, boxSizing: 'border-box', ...buildPerSideCssProps(sides, `${outerW}pt solid ${color}`) }} />
        <div
          style={{
            position: 'absolute',
            top: sides.top ? '6px' : 0,
            right: sides.right ? '6px' : 0,
            bottom: sides.bottom ? '6px' : 0,
            left: sides.left ? '6px' : 0,
            boxSizing: 'border-box',
            ...buildPerSideCssProps(sides, '2px solid #d97706'),
          }}
        />
        <div
          style={{
            position: 'absolute',
            top: sides.top ? '12px' : 0,
            right: sides.right ? '12px' : 0,
            bottom: sides.bottom ? '12px' : 0,
            left: sides.left ? '12px' : 0,
            boxSizing: 'border-box',
            ...buildPerSideCssProps(sides, `1px dashed ${color}`),
          }}
        />
      </div>
    );
  }

  // 3. GOLD ORNATE
  if (effectiveStyle === 'gold') {
    const outerW = Math.max(widthPt, 2.75);
    return (
      <div style={{ width: '100%', height: '100%', position: 'relative', boxSizing: 'border-box', pointerEvents: 'none', boxShadow: shadowCss }}>
        <div style={{ position: 'absolute', inset: 0, boxSizing: 'border-box', ...buildPerSideCssProps(sides, `${outerW}pt solid #b45309`) }} />
        <div
          style={{
            position: 'absolute',
            top: sides.top ? '6px' : 0,
            right: sides.right ? '6px' : 0,
            bottom: sides.bottom ? '6px' : 0,
            left: sides.left ? '6px' : 0,
            boxSizing: 'border-box',
            ...buildPerSideCssProps(sides, '1.5px solid #fde047'),
          }}
        />
        {(sides.top && sides.right) && <div style={{ position: 'absolute', top: '6px', right: '6px', color: '#d97706', fontWeight: 700, fontSize: '12px' }}>◈</div>}
        {(sides.top && sides.left) && <div style={{ position: 'absolute', top: '6px', left: '6px', color: '#d97706', fontWeight: 700, fontSize: '12px' }}>◈</div>}
        {(sides.bottom && sides.right) && <div style={{ position: 'absolute', bottom: '6px', right: '6px', color: '#d97706', fontWeight: 700, fontSize: '12px' }}>◈</div>}
        {(sides.bottom && sides.left) && <div style={{ position: 'absolute', bottom: '6px', left: '6px', color: '#d97706', fontWeight: 700, fontSize: '12px' }}>◈</div>}
      </div>
    );
  }

  // 4. MULTI-LINE PATTERNS: double, court, double-navy, thick-thin, thin-thick
  if (
    effectiveStyle === 'court' ||
    effectiveStyle === 'double' ||
    effectiveStyle === 'double-navy' ||
    effectiveStyle === 'thick-thin' ||
    effectiveStyle === 'thin-thick'
  ) {
    const isThickThin = effectiveStyle === 'thick-thin' || effectiveStyle === 'court';
    const isThinThick = effectiveStyle === 'thin-thick';
    const outerPt = isThickThin
      ? Math.max(1.5, widthPt * 0.65)
      : isThinThick
      ? Math.max(0.75, widthPt * 0.28)
      : Math.max(0.75, widthPt * 0.42);
    const innerPt = isThickThin
      ? Math.max(0.75, widthPt * 0.25)
      : isThinThick
      ? Math.max(1.5, widthPt * 0.65)
      : outerPt;
    const gapPx = Math.max(3, Math.round((outerPt + 1.5) * PT_TO_PX));
    const darkTone = preset === '3d' ? adjustHexColor(color, -45) : color;
    const lightTone = preset === '3d' ? adjustHexColor(color, 45) : color;

    return (
      <div style={{ width: '100%', height: '100%', position: 'relative', pointerEvents: 'none', boxSizing: 'border-box', boxShadow: shadowCss }}>
        <div
          style={{
            position: 'absolute',
            inset: 0,
            boxSizing: 'border-box',
            ...buildPerSideCssProps(sides, `${outerPt}pt solid ${lightTone}`, `${outerPt}pt solid ${darkTone}`),
          }}
        />
        <div
          style={{
            position: 'absolute',
            top: sides.top ? `${gapPx}px` : 0,
            right: sides.right ? `${gapPx}px` : 0,
            bottom: sides.bottom ? `${gapPx}px` : 0,
            left: sides.left ? `${gapPx}px` : 0,
            boxSizing: 'border-box',
            ...buildPerSideCssProps(sides, `${innerPt}pt solid ${darkTone}`, `${innerPt}pt solid ${lightTone}`),
          }}
        />
      </div>
    );
  }

  // 5. TRIPLE LINE
  if (effectiveStyle === 'triple') {
    const linePt = Math.max(0.75, widthPt * 0.35);
    const step1Px = Math.max(3.5, Math.round((linePt + 2) * PT_TO_PX));
    const step2Px = step1Px * 2;
    return (
      <div style={{ width: '100%', height: '100%', position: 'relative', boxSizing: 'border-box', pointerEvents: 'none', boxShadow: shadowCss }}>
        <div style={{ position: 'absolute', inset: 0, boxSizing: 'border-box', ...buildPerSideCssProps(sides, `${linePt}pt solid ${color}`) }} />
        <div
          style={{
            position: 'absolute',
            top: sides.top ? `${step1Px}px` : 0,
            right: sides.right ? `${step1Px}px` : 0,
            bottom: sides.bottom ? `${step1Px}px` : 0,
            left: sides.left ? `${step1Px}px` : 0,
            boxSizing: 'border-box',
            ...buildPerSideCssProps(sides, `${Math.max(0.6, linePt * 0.8)}pt solid ${color}`),
          }}
        />
        <div
          style={{
            position: 'absolute',
            top: sides.top ? `${step2Px}px` : 0,
            right: sides.right ? `${step2Px}px` : 0,
            bottom: sides.bottom ? `${step2Px}px` : 0,
            left: sides.left ? `${step2Px}px` : 0,
            boxSizing: 'border-box',
            ...buildPerSideCssProps(sides, `${linePt}pt solid ${color}`),
          }}
        />
      </div>
    );
  }

  // 6. SVG DASHED / DOTTED / DASH-DOT / DASH-DOT-DOT
  if (
    effectiveStyle === 'dotted' ||
    effectiveStyle === 'dashed' ||
    effectiveStyle === 'dashed-wide' ||
    effectiveStyle === 'dash-dot' ||
    effectiveStyle === 'dash-dot-dot'
  ) {
    return (
      <div style={{ width: '100%', height: '100%', position: 'relative', boxSizing: 'border-box', pointerEvents: 'none', boxShadow: shadowCss }}>
        {sides.top && renderSvgDashedEdge('top', effectiveStyle, color, widthPt)}
        {sides.bottom && renderSvgDashedEdge('bottom', effectiveStyle, color, widthPt)}
        {sides.right && renderSvgDashedEdge('right', effectiveStyle, color, widthPt)}
        {sides.left && renderSvgDashedEdge('left', effectiveStyle, color, widthPt)}
      </div>
    );
  }

  // 7. SOLID / CLASSIC / SHADOW / 3D / SINGLE DEFAULT
  const lightTone = preset === '3d' ? adjustHexColor(color, 50) : color;
  const darkTone = preset === '3d' ? adjustHexColor(color, -45) : color;
  const lineCssStyle = preset === '3d' ? 'ridge' : 'solid';

  return (
    <div
      style={{
        width: '100%',
        height: '100%',
        boxSizing: 'border-box',
        boxShadow: shadowCss,
        ...buildPerSideCssProps(sides, `${widthPt}pt ${lineCssStyle} ${lightTone}`, `${widthPt}pt ${lineCssStyle} ${darkTone}`),
      }}
    />
  );
};

const renderFrameHtmlString = (resolved: ResolvedPageBorderLayout, pageNumber: number = 1): string => {
  const { artFrame, patternId, preset, sides, color, widthPt } = resolved;
  const effectiveStyle = artFrame !== 'none' ? artFrame : patternId;
  const shadowCss =
    preset === 'shadow' || effectiveStyle === 'shadow'
      ? `box-shadow: 4px 4px 0 ${adjustHexColor(color, 35)}66, 0 6px 18px rgba(0,0,0,0.08);`
      : effectiveStyle === 'classic'
      ? 'box-shadow: 0 4px 12px rgba(0,0,0,0.06);'
      : '';

  if (effectiveStyle === 'royal' || effectiveStyle === 'islamic' || effectiveStyle === 'andalous' || effectiveStyle === 'diwani') {
    const outerW = Math.max(widthPt, 2);
    return `
      <div style="width: 100%; height: 100%; position: relative; box-sizing: border-box; ${shadowCss}">
        <div style="position: absolute; inset: 0; box-sizing: border-box; border-radius: 2px; ${buildPerSideCssString(sides, `${outerW}pt solid ${color}`)}"></div>
        <div style="position: absolute; top: ${sides.top ? '6px' : '0'}; right: ${sides.right ? '6px' : '0'}; bottom: ${sides.bottom ? '6px' : '0'}; left: ${sides.left ? '6px' : '0'}; box-sizing: border-box; border-radius: 2px; opacity: 0.85; ${buildPerSideCssString(sides, `1px solid ${color}`)}"></div>
        <div style="position: absolute; top: ${sides.top ? '10px' : '0'}; right: ${sides.right ? '10px' : '0'}; bottom: ${sides.bottom ? '10px' : '0'}; left: ${sides.left ? '10px' : '0'}; box-sizing: border-box; border-radius: 2px; opacity: 0.5; ${buildPerSideCssString(sides, `0.5px dashed ${color}`)}"></div>
        ${sides.top && sides.right ? renderCornerArabesqueHtml('top: 0; right: 0; transform: scaleX(-1);', color) : ''}
        ${sides.top && sides.left ? renderCornerArabesqueHtml('top: 0; left: 0;', color) : ''}
        ${sides.bottom && sides.right ? renderCornerArabesqueHtml('bottom: 0; right: 0; transform: scale(-1);', color) : ''}
        ${sides.bottom && sides.left ? renderCornerArabesqueHtml('bottom: 0; left: 0; transform: scaleY(-1);', color) : ''}
        ${sides.top ? `<div style="position: absolute; top: 0; left: 50%; transform: translate(-50%, -50%); background: white; padding: 2px 12px; border: 1px solid #f59e0b; border-radius: 9999px; display: flex; align-items: center; gap: 4px; box-shadow: 0 1px 2px rgba(0,0,0,0.05);"><span style="color: #d97706; font-size: 11px;">◈</span><span style="color: #1e3a8a; font-size: 12px; font-weight: bold; font-family: serif;">❖</span><span style="color: #d97706; font-size: 11px;">◈</span></div>` : ''}
        ${sides.bottom ? `<div style="position: absolute; bottom: 0; left: 50%; transform: translate(-50%, 50%); background: ${color}; color: white; width: 24px; height: 24px; border: 2px solid #d97706; border-radius: 9999px; display: flex; align-items: center; justify-content: center; font-size: 11px; font-weight: bold; box-shadow: 0 1px 3px rgba(0,0,0,0.2);">${pageNumber}</div>` : ''}
      </div>
    `;
  }

  if (effectiveStyle === 'certificate') {
    const outerW = Math.max(widthPt, 3);
    return `
      <div style="width: 100%; height: 100%; position: relative; box-sizing: border-box; ${shadowCss}">
        <div style="position: absolute; inset: 0; box-sizing: border-box; ${buildPerSideCssString(sides, `${outerW}pt solid ${color}`)}"></div>
        <div style="position: absolute; top: ${sides.top ? '6px' : '0'}; right: ${sides.right ? '6px' : '0'}; bottom: ${sides.bottom ? '6px' : '0'}; left: ${sides.left ? '6px' : '0'}; box-sizing: border-box; ${buildPerSideCssString(sides, '2px solid #d97706')}"></div>
        <div style="position: absolute; top: ${sides.top ? '12px' : '0'}; right: ${sides.right ? '12px' : '0'}; bottom: ${sides.bottom ? '12px' : '0'}; left: ${sides.left ? '12px' : '0'}; box-sizing: border-box; ${buildPerSideCssString(sides, `1px dashed ${color}`)}"></div>
      </div>
    `;
  }

  if (effectiveStyle === 'gold') {
    const outerW = Math.max(widthPt, 2.75);
    return `
      <div style="width: 100%; height: 100%; position: relative; box-sizing: border-box; ${shadowCss}">
        <div style="position: absolute; inset: 0; box-sizing: border-box; ${buildPerSideCssString(sides, `${outerW}pt solid #b45309`)}"></div>
        <div style="position: absolute; top: ${sides.top ? '6px' : '0'}; right: ${sides.right ? '6px' : '0'}; bottom: ${sides.bottom ? '6px' : '0'}; left: ${sides.left ? '6px' : '0'}; box-sizing: border-box; ${buildPerSideCssString(sides, '1.5px solid #fde047')}"></div>
        ${sides.top && sides.right ? '<div style="position: absolute; top: 6px; right: 6px; color: #b45309; font-weight: bold; font-size: 11px;">◈</div>' : ''}
        ${sides.top && sides.left ? '<div style="position: absolute; top: 6px; left: 6px; color: #b45309; font-weight: bold; font-size: 11px;">◈</div>' : ''}
        ${sides.bottom && sides.right ? '<div style="position: absolute; bottom: 6px; right: 6px; color: #b45309; font-weight: bold; font-size: 11px;">◈</div>' : ''}
        ${sides.bottom && sides.left ? '<div style="position: absolute; bottom: 6px; left: 6px; color: #b45309; font-weight: bold; font-size: 11px;">◈</div>' : ''}
      </div>
    `;
  }

  if (
    effectiveStyle === 'court' ||
    effectiveStyle === 'double' ||
    effectiveStyle === 'double-navy' ||
    effectiveStyle === 'thick-thin' ||
    effectiveStyle === 'thin-thick'
  ) {
    const isThickThin = effectiveStyle === 'thick-thin' || effectiveStyle === 'court';
    const isThinThick = effectiveStyle === 'thin-thick';
    const outerPt = isThickThin
      ? Math.max(1.5, widthPt * 0.65)
      : isThinThick
      ? Math.max(0.75, widthPt * 0.28)
      : Math.max(0.75, widthPt * 0.42);
    const innerPt = isThickThin
      ? Math.max(0.75, widthPt * 0.25)
      : isThinThick
      ? Math.max(1.5, widthPt * 0.65)
      : outerPt;
    const gapPx = Math.max(3, Math.round((outerPt + 1.5) * PT_TO_PX));
    const darkTone = preset === '3d' ? adjustHexColor(color, -45) : color;
    const lightTone = preset === '3d' ? adjustHexColor(color, 45) : color;

    return `
      <div style="width: 100%; height: 100%; position: relative; box-sizing: border-box; ${shadowCss}">
        <div style="position: absolute; inset: 0; box-sizing: border-box; ${buildPerSideCssString(sides, `${outerPt}pt solid ${lightTone}`, `${outerPt}pt solid ${darkTone}`)}"></div>
        <div style="position: absolute; top: ${sides.top ? `${gapPx}px` : '0'}; right: ${sides.right ? `${gapPx}px` : '0'}; bottom: ${sides.bottom ? `${gapPx}px` : '0'}; left: ${sides.left ? `${gapPx}px` : '0'}; box-sizing: border-box; ${buildPerSideCssString(sides, `${innerPt}pt solid ${darkTone}`, `${innerPt}pt solid ${lightTone}`)}"></div>
      </div>
    `;
  }

  if (effectiveStyle === 'triple') {
    const linePt = Math.max(0.75, widthPt * 0.35);
    const step1Px = Math.max(3.5, Math.round((linePt + 2) * PT_TO_PX));
    const step2Px = step1Px * 2;
    return `
      <div style="width: 100%; height: 100%; position: relative; box-sizing: border-box; ${shadowCss}">
        <div style="position: absolute; inset: 0; box-sizing: border-box; ${buildPerSideCssString(sides, `${linePt}pt solid ${color}`)}"></div>
        <div style="position: absolute; top: ${sides.top ? `${step1Px}px` : '0'}; right: ${sides.right ? `${step1Px}px` : '0'}; bottom: ${sides.bottom ? `${step1Px}px` : '0'}; left: ${sides.left ? `${step1Px}px` : '0'}; box-sizing: border-box; ${buildPerSideCssString(sides, `${Math.max(0.6, linePt * 0.8)}pt solid ${color}`)}"></div>
        <div style="position: absolute; top: ${sides.top ? `${step2Px}px` : '0'}; right: ${sides.right ? `${step2Px}px` : '0'}; bottom: ${sides.bottom ? `${step2Px}px` : '0'}; left: ${sides.left ? `${step2Px}px` : '0'}; box-sizing: border-box; ${buildPerSideCssString(sides, `${linePt}pt solid ${color}`)}"></div>
      </div>
    `;
  }

  if (
    effectiveStyle === 'dotted' ||
    effectiveStyle === 'dashed' ||
    effectiveStyle === 'dashed-wide' ||
    effectiveStyle === 'dash-dot' ||
    effectiveStyle === 'dash-dot-dot'
  ) {
    return `
      <div style="width: 100%; height: 100%; position: relative; box-sizing: border-box; ${shadowCss}">
        ${sides.top ? renderSvgDashedEdgeHtml('top', effectiveStyle, color, widthPt) : ''}
        ${sides.bottom ? renderSvgDashedEdgeHtml('bottom', effectiveStyle, color, widthPt) : ''}
        ${sides.right ? renderSvgDashedEdgeHtml('right', effectiveStyle, color, widthPt) : ''}
        ${sides.left ? renderSvgDashedEdgeHtml('left', effectiveStyle, color, widthPt) : ''}
      </div>
    `;
  }

  const lightTone = preset === '3d' ? adjustHexColor(color, 50) : color;
  const darkTone = preset === '3d' ? adjustHexColor(color, -45) : color;
  const lineCssStyle = preset === '3d' ? 'ridge' : 'solid';

  return `<div style="width: 100%; height: 100%; box-sizing: border-box; ${shadowCss} ${buildPerSideCssString(sides, `${widthPt}pt ${lineCssStyle} ${lightTone}`, `${widthPt}pt ${lineCssStyle} ${darkTone}`)}"></div>`;
};

const renderPageBackgroundReact = (
  bg: ResolvedPageBackground,
  pageTopOffsetCm: number = 0,
  pageHeightCm?: number,
  keyPrefix: string = 'bg'
) => {
  if (!bg.hasOverlay) return null;

  const posStyle: React.CSSProperties =
    pageTopOffsetCm > 0 && pageHeightCm
      ? {
          top: `${pageTopOffsetCm}cm`,
          right: 0,
          left: 0,
          height: `${pageHeightCm}cm`,
        }
      : {
          inset: 0,
          top: 0,
          right: 0,
          bottom: 0,
          left: 0,
          width: '100%',
          height: '100%',
        };

  const baseStyle: React.CSSProperties = {
    position: 'absolute',
    pointerEvents: 'none',
    userSelect: 'none',
    zIndex: 0,
    overflow: 'hidden',
    WebkitPrintColorAdjust: 'exact',
    printColorAdjust: 'exact',
    ...posStyle,
  };

  if (bg.mode === 'gradient' && bg.gradientCss) {
    return (
      <div
        key={`${keyPrefix}-bg`}
        data-page-background-layer="true"
        aria-hidden="true"
        style={{
          ...baseStyle,
          background: bg.gradientCss,
          opacity: bg.opacity01,
        }}
      />
    );
  }

  if (bg.mode === 'pattern' && bg.patternDataUrl) {
    return (
      <div
        key={`${keyPrefix}-bg`}
        data-page-background-layer="true"
        aria-hidden="true"
        style={{
          ...baseStyle,
          backgroundColor: bg.patternBgColor || '#ffffff',
          backgroundImage: `url('${bg.patternDataUrl}')`,
          backgroundRepeat: 'repeat',
          opacity: bg.opacity01,
        }}
      />
    );
  }

  if (bg.mode === 'picture' && bg.pictureUrl) {
    if (bg.pictureFit === 'tile') {
      return (
        <div
          key={`${keyPrefix}-bg`}
          data-page-background-layer="true"
          aria-hidden="true"
          style={{
            ...baseStyle,
            backgroundImage: `url('${bg.pictureUrl}')`,
            backgroundRepeat: 'repeat',
            backgroundSize: '220px auto',
            opacity: bg.opacity01,
          }}
        />
      );
    }

    return (
      <div
        key={`${keyPrefix}-bg`}
        data-page-background-layer="true"
        aria-hidden="true"
        style={baseStyle}
      >
        <img
          src={bg.pictureUrl}
          alt=""
          style={{
            width: '100%',
            height: '100%',
            objectFit: bg.pictureFit === 'contain' ? 'contain' : 'cover',
            objectPosition: 'center',
            display: 'block',
            opacity: bg.opacity01,
            pointerEvents: 'none',
            WebkitPrintColorAdjust: 'exact',
            printColorAdjust: 'exact',
          }}
        />
      </div>
    );
  }

  return null;
};

const PageBorderDecoratorComponent: React.FC<PageBorderDecoratorProps> = ({
  docState,
  pageWidthCm,
  pageHeightCm,
  totalPages = 1,
  pageNumber,
}) => {
  const currentNum = pageNumber ?? 1;
  const resolved = resolvePageBorderLayout(docState, currentNum);
  const lineLayout = resolvePageLineLayout(docState, pageWidthCm, pageHeightCm, resolved.enabled);
  const resolvedBg = resolvePageBackground(docState);

  if (!resolved.enabled && !lineLayout.enabled && !resolvedBg.hasOverlay) {
    return null;
  }

  const renderPageLinesOverlay = (pageTopOffsetCm: number = 0, keyPrefix: string = 'single') => {
    if (!lineLayout.enabled) return null;
    const marginLineColor = '#f87171';
    const horizontalMarginOffsetCm = Math.max(
      0,
      lineLayout.marginRuleOffsetCm - (lineLayout.direction === 'rtl' ? lineLayout.rightCm : lineLayout.leftCm)
    );

    const wrapperStyle: React.CSSProperties = {
      position: 'absolute',
      pointerEvents: 'none',
      userSelect: 'none',
      zIndex: 4,
      overflow: 'hidden',
      opacity: lineLayout.opacity,
      top: pageTopOffsetCm > 0 ? `calc(${pageTopOffsetCm}cm + ${lineLayout.topCm}cm)` : `${lineLayout.topCm}cm`,
      right: `${lineLayout.rightCm}cm`,
      left: `${lineLayout.leftCm}cm`,
      ...(pageTopOffsetCm > 0
        ? { height: `calc(${pageHeightCm}cm - ${lineLayout.topCm + lineLayout.bottomCm}cm)` }
        : { bottom: `${lineLayout.bottomCm}cm` }),
      WebkitPrintColorAdjust: 'exact',
      printColorAdjust: 'exact',
    };

    const marginRuleEl = lineLayout.marginRule ? (
      <div
        style={{
          position: 'absolute',
          top: 0,
          bottom: 0,
          ...(lineLayout.direction === 'rtl'
            ? {
                right: `${horizontalMarginOffsetCm}cm`,
                borderRight: `1px solid ${marginLineColor}`,
                borderLeft: `1px solid ${marginLineColor}`,
              }
            : {
                left: `${horizontalMarginOffsetCm}cm`,
                borderLeft: `1px solid ${marginLineColor}`,
                borderRight: `1px solid ${marginLineColor}`,
              }),
          width: '4px',
          opacity: 0.72,
          pointerEvents: 'none',
          WebkitPrintColorAdjust: 'exact',
          printColorAdjust: 'exact',
        }}
      />
    ) : null;

    if (lineLayout.isDotGrid) {
      return (
        <div
          key={`${keyPrefix}-lines`}
          data-page-lines-layer="true"
          aria-hidden="true"
          style={{
            ...wrapperStyle,
            backgroundImage: `radial-gradient(circle, ${lineLayout.color} 1.25px, transparent 1.25px)`,
            backgroundSize: `${lineLayout.spacingPx}px ${lineLayout.spacingPx}px`,
            backgroundPosition: 'center top',
          }}
        >
          {marginRuleEl}
        </div>
      );
    }

    return (
      <div
        key={`${keyPrefix}-lines`}
        data-page-lines-layer="true"
        aria-hidden="true"
        style={{
          ...wrapperStyle,
          display: 'flex',
          flexDirection: 'column',
          borderTop: lineLayout.hasTopAccentRule ? `2px solid ${lineLayout.color}` : undefined,
        }}
      >
        {lineLayout.isGrid && lineLayout.colCount > 0 && (
          <div
            dir="ltr"
            style={{
              position: 'absolute',
              inset: 0,
              display: 'flex',
              flexDirection: 'row',
              pointerEvents: 'none',
              overflow: 'hidden',
            }}
          >
            {Array.from({ length: lineLayout.colCount }).map((_, cIdx) => (
              <div
                key={`col-${cIdx}`}
                style={{
                  height: '100%',
                  width: `${lineLayout.spacingPx}px`,
                  boxSizing: 'border-box',
                  borderLeft: `1px solid ${lineLayout.color}`,
                  flexShrink: 0,
                }}
              />
            ))}
          </div>
        )}

        {Array.from({ length: lineLayout.rowCount }).map((_, rIdx) => (
          <div
            key={`row-${rIdx}`}
            style={{
              width: '100%',
              height: `${lineLayout.spacingPx}px`,
              boxSizing: 'border-box',
              borderBottom: `${lineLayout.borderWidthPx}px ${lineLayout.cssBorderStyle} ${lineLayout.color}`,
              flexShrink: 0,
            }}
          />
        ))}

        {marginRuleEl}
      </div>
    );
  };

  if (pageNumber !== undefined) {
    return (
      <>
        {renderPageBackgroundReact(resolvedBg, 0, pageHeightCm, `page-${pageNumber}`)}
        {renderPageLinesOverlay(0, `page-${pageNumber}`)}
        {resolved.appliesToPage && (
          <div
            data-page-border-frame="true"
            data-border-inside-margins="true"
            data-frame-thickness-pt={resolved.frameThicknessPt}
            className="absolute pointer-events-none select-none transition-all duration-150"
            style={{
              position: 'absolute',
              pointerEvents: 'none',
              userSelect: 'none',
              zIndex: resolved.zIndex,
              boxSizing: 'border-box',
              top: `${resolved.insetPt.top}pt`,
              right: `${resolved.insetPt.right}pt`,
              bottom: `${resolved.insetPt.bottom}pt`,
              left: `${resolved.insetPt.left}pt`,
              WebkitPrintColorAdjust: 'exact',
              printColorAdjust: 'exact',
            }}
            aria-hidden="true"
          >
            {renderFrameReact(resolved, pageNumber)}
          </div>
        )}
      </>
    );
  }

  if (totalPages > 1) {
    return (
      <>
        {Array.from({ length: totalPages }).map((_, pageIdx) => {
          const pNum = pageIdx + 1;
          const pageResolved = resolvePageBorderLayout(docState, pNum);
          const topOffset =
            pageIdx === 0
              ? `${pageResolved.insetPt.top}pt`
              : `calc(${pageIdx * pageHeightCm}cm + ${pageResolved.insetPt.top}pt)`;
          const frameHeight = `calc(${pageHeightCm}cm - ${pageResolved.insetPt.top + pageResolved.insetPt.bottom}pt)`;

          return (
            <React.Fragment key={`page-deco-${pageIdx}`}>
              {renderPageBackgroundReact(resolvedBg, pageIdx * pageHeightCm, pageHeightCm, `page-idx-${pageIdx}`)}
              {renderPageLinesOverlay(pageIdx * pageHeightCm, `page-idx-${pageIdx}`)}
              {pageResolved.appliesToPage && (
                <div
                  data-page-border-frame="true"
                  data-border-inside-margins="true"
                  data-frame-thickness-pt={pageResolved.frameThicknessPt}
                  className="absolute pointer-events-none select-none transition-all duration-150"
                  style={{
                    position: 'absolute',
                    pointerEvents: 'none',
                    userSelect: 'none',
                    zIndex: pageResolved.zIndex,
                    boxSizing: 'border-box',
                    top: topOffset,
                    right: `${pageResolved.insetPt.right}pt`,
                    height: frameHeight,
                    left: `${pageResolved.insetPt.left}pt`,
                    WebkitPrintColorAdjust: 'exact',
                    printColorAdjust: 'exact',
                  }}
                  aria-hidden="true"
                >
                  {renderFrameReact(pageResolved, pNum)}
                </div>
              )}
            </React.Fragment>
          );
        })}
      </>
    );
  }

  return (
    <>
      {renderPageBackgroundReact(resolvedBg, 0, pageHeightCm, 'single')}
      {renderPageLinesOverlay(0, 'single')}
      {resolved.appliesToPage && (
        <div
          data-page-border-frame="true"
          data-border-inside-margins="true"
          data-frame-thickness-pt={resolved.frameThicknessPt}
          className="absolute pointer-events-none select-none transition-all duration-150"
          style={{
            position: 'absolute',
            pointerEvents: 'none',
            userSelect: 'none',
            zIndex: resolved.zIndex,
            boxSizing: 'border-box',
            top: `${resolved.insetPt.top}pt`,
            right: `${resolved.insetPt.right}pt`,
            bottom: `${resolved.insetPt.bottom}pt`,
            left: `${resolved.insetPt.left}pt`,
            WebkitPrintColorAdjust: 'exact',
            printColorAdjust: 'exact',
          }}
          aria-hidden="true"
        >
          {renderFrameReact(resolved, 1)}
        </div>
      )}
    </>
  );
};

export const PageBorderDecorator = React.memo(PageBorderDecoratorComponent, (prev, next) => {
  if (
    prev.pageWidthCm !== next.pageWidthCm ||
    prev.pageHeightCm !== next.pageHeightCm ||
    prev.totalPages !== next.totalPages ||
    prev.pageNumber !== next.pageNumber
  ) {
    return false;
  }
  const p = prev.docState;
  const n = next.docState;
  if (p === n) return true;
  return (
    p.showBorders === n.showBorders &&
    p.borderStyle === n.borderStyle &&
    p.pageBorderStyle === n.pageBorderStyle &&
    p.borderColor === n.borderColor &&
    p.pageBorderColor === n.pageBorderColor &&
    p.themeColor === n.themeColor &&
    p.borderWidth === n.borderWidth &&
    p.pageBorderWidth === n.pageBorderWidth &&
    p.pageBorderPreset === n.pageBorderPreset &&
    p.pageBorderSides === n.pageBorderSides &&
    p.pageBorderArt === n.pageBorderArt &&
    p.pageBorderApplyTo === n.pageBorderApplyTo &&
    p.pageBorderMeasureFrom === n.pageBorderMeasureFrom &&
    p.pageBorderMarginsPt === n.pageBorderMarginsPt &&
    p.pageBorderAlwaysInFront === n.pageBorderAlwaysInFront &&
    p.pageBorderSurroundHeader === n.pageBorderSurroundHeader &&
    p.pageBorderSurroundFooter === n.pageBorderSurroundFooter &&
    p.pageBorderAlignWithText === n.pageBorderAlignWithText &&
    p.margins === n.margins &&
    p.customMargins === n.customMargins &&
    p.marginTopBottom === n.marginTopBottom &&
    p.marginLeftRight === n.marginLeftRight &&
    p.showHeader === n.showHeader &&
    p.showFooter === n.showFooter &&
    p.pageLineStyle === n.pageLineStyle &&
    p.pageLineColor === n.pageLineColor &&
    p.pageLineSpacing === n.pageLineSpacing &&
    p.pageLineMarginRule === n.pageLineMarginRule &&
    p.pageLineOpacity === n.pageLineOpacity &&
    p.direction === n.direction &&
    p.pageBgColor === n.pageBgColor &&
    p.pageBackground === n.pageBackground
  );
});

export const getPageBorderDecoratorHtml = (
  docState: WordDocumentState,
  pageNumber: number = 1,
  pageWidthCm?: number,
  pageHeightCm?: number
): string => {
  const resolved = resolvePageBorderLayout(docState, pageNumber);
  const resolvedWidthCm = pageWidthCm ?? (docState.orientation === 'landscape' ? 29.7 : 21);
  const resolvedHeightCm = pageHeightCm ?? (docState.orientation === 'landscape' ? 21 : 29.7);
  const bgHtml = buildPageBackgroundLayerHtml(docState);
  const linesHtml = buildPageLinesOverlayHtml(docState, resolvedWidthCm, resolvedHeightCm, resolved.enabled);

  if (!resolved.appliesToPage) {
    return `${bgHtml}${linesHtml}`;
  }

  const innerHtml = renderFrameHtmlString(resolved, pageNumber);

  return `
    ${bgHtml}
    ${linesHtml}
    <div data-page-border-frame="true" data-border-inside-margins="true" data-frame-thickness-pt="${resolved.frameThicknessPt}" style="position: absolute; pointer-events: none; user-select: none; z-index: ${resolved.zIndex}; top: ${resolved.insetPt.top}pt; right: ${resolved.insetPt.right}pt; bottom: ${resolved.insetPt.bottom}pt; left: ${resolved.insetPt.left}pt; box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact;">
      ${innerHtml}
    </div>
  `;
};

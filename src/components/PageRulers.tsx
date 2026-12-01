import React, { useState } from 'react';
import { PageDimensions } from '../types/document';
import { ptToPx, pxToPt } from '../utils/documentHelpers';
import { useDocumentStore } from '../store/documentStore';

interface PageRulersProps {
  page: PageDimensions;
  zoom: number;
}

type DragTarget = 'marginLeft' | 'marginRight' | 'width' | 'marginTop' | 'marginBottom' | 'height';

/**
 * Interactive horizontal and vertical rulers for adjusting page width, height, and margins.
 */
export const HorizontalRuler: React.FC<PageRulersProps> = ({ page, zoom }) => {
  const { updatePageSettings } = useDocumentStore();
  const [dragLabel, setDragLabel] = useState<string | null>(null);

  const widthPx = ptToPx(page.widthPt) * zoom;
  const leftMarginPx = ptToPx(page.marginLeftPt) * zoom;
  const rightMarginPx = ptToPx(page.marginRightPt) * zoom;
  const totalInches = Math.ceil(page.widthPt / 72);

  const startDrag = (target: DragTarget, e: React.PointerEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const dragZoom = zoom;
    const initLeft = page.marginLeftPt;
    const initRight = page.marginRightPt;
    const initWidth = page.widthPt;

    const onMove = (ev: PointerEvent) => {
      const deltaPt = pxToPt((ev.clientX - startX) / dragZoom);
      if (target === 'marginLeft') {
        const next = Math.round(Math.max(12, Math.min(page.widthPt - initRight - 120, initLeft + deltaPt)));
        updatePageSettings({ marginLeftPt: next });
        setDragLabel(`Left: ${next} pt`);
      } else if (target === 'marginRight') {
        const next = Math.round(Math.max(12, Math.min(page.widthPt - initLeft - 120, initRight - deltaPt)));
        updatePageSettings({ marginRightPt: next });
        setDragLabel(`Right: ${next} pt`);
      } else if (target === 'width') {
        const next = Math.round(Math.max(360, Math.min(960, initWidth + deltaPt)));
        updatePageSettings({ preset: 'Custom', widthPt: next });
        setDragLabel(`Width: ${next} pt (${(next / 72).toFixed(2)}")`);
      }
    };

    const onUp = () => {
      setDragLabel(null);
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  return (
    <div className="ruler-horizontal" style={{ width: `${widthPx}px` }} title="Drag handles to adjust margins or page width">
      <div className="ruler-margin-shade" style={{ left: 0, width: `${leftMarginPx}px` }} />
      <div className="ruler-margin-shade" style={{ right: 0, width: `${rightMarginPx}px` }} />

      {/* Inch ticks */}
      {Array.from({ length: totalInches + 1 }, (_, i) => {
        const left = ptToPx(i * 72) * zoom;
        if (left > widthPx) return null;
        return (
          <React.Fragment key={i}>
            <div className="ruler-tick-h major" style={{ left: `${left}px` }}>
              <span>{i}"</span>
            </div>
            {i < totalInches && left + ptToPx(36) * zoom < widthPx && (
              <div className="ruler-tick-h minor" style={{ left: `${left + ptToPx(36) * zoom}px` }} />
            )}
          </React.Fragment>
        );
      })}

      {/* Left margin handle */}
      <div
        className="ruler-handle-h"
        style={{ left: `${leftMarginPx}px` }}
        onPointerDown={(e) => startDrag('marginLeft', e)}
        title={`Left Margin: ${Math.round(page.marginLeftPt)} pt (drag to adjust)`}
      />

      {/* Right margin handle */}
      <div
        className="ruler-handle-h"
        style={{ left: `${widthPx - rightMarginPx}px` }}
        onPointerDown={(e) => startDrag('marginRight', e)}
        title={`Right Margin: ${Math.round(page.marginRightPt)} pt (drag to adjust)`}
      />

      {/* Page width handle */}
      <div
        className="ruler-handle-edge-h"
        style={{ left: `${widthPx}px` }}
        onPointerDown={(e) => startDrag('width', e)}
        title={`Page Width: ${Math.round(page.widthPt)} pt (drag to resize)`}
      />

      {dragLabel && <div className="ruler-drag-tooltip">{dragLabel}</div>}
    </div>
  );
};

export const VerticalRuler: React.FC<PageRulersProps> = ({ page, zoom }) => {
  const { updatePageSettings } = useDocumentStore();
  const [dragLabel, setDragLabel] = useState<string | null>(null);

  const heightPx = ptToPx(page.heightPt) * zoom;
  const topMarginPx = ptToPx(page.marginTopPt) * zoom;
  const bottomMarginPx = ptToPx(page.marginBottomPt) * zoom;
  const totalInches = Math.ceil(page.heightPt / 72);

  const startDrag = (target: DragTarget, e: React.PointerEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const startY = e.clientY;
    const dragZoom = zoom;
    const initTop = page.marginTopPt;
    const initBottom = page.marginBottomPt;
    const initHeight = page.heightPt;

    const onMove = (ev: PointerEvent) => {
      const deltaPt = pxToPt((ev.clientY - startY) / dragZoom);
      if (target === 'marginTop') {
        const next = Math.round(Math.max(12, Math.min(page.heightPt - initBottom - 160, initTop + deltaPt)));
        updatePageSettings({ marginTopPt: next });
        setDragLabel(`Top: ${next} pt`);
      } else if (target === 'marginBottom') {
        const next = Math.round(Math.max(12, Math.min(page.heightPt - initTop - 160, initBottom - deltaPt)));
        updatePageSettings({ marginBottomPt: next });
        setDragLabel(`Bottom: ${next} pt`);
      } else if (target === 'height') {
        const next = Math.round(Math.max(480, Math.min(1260, initHeight + deltaPt)));
        updatePageSettings({ preset: 'Custom', heightPt: next });
        setDragLabel(`Height: ${next} pt (${(next / 72).toFixed(2)}")`);
      }
    };

    const onUp = () => {
      setDragLabel(null);
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  return (
    <div className="ruler-vertical" style={{ height: `${heightPx}px` }} title="Drag handles to adjust top/bottom margins or page height">
      <div className="ruler-margin-shade-v" style={{ top: 0, height: `${topMarginPx}px` }} />
      <div className="ruler-margin-shade-v" style={{ bottom: 0, height: `${bottomMarginPx}px` }} />

      {Array.from({ length: totalInches + 1 }, (_, i) => {
        const top = ptToPx(i * 72) * zoom;
        if (top > heightPx) return null;
        return (
          <React.Fragment key={i}>
            <div className="ruler-tick-v major" style={{ top: `${top}px` }}>
              <span>{i}</span>
            </div>
            {i < totalInches && top + ptToPx(36) * zoom < heightPx && (
              <div className="ruler-tick-v minor" style={{ top: `${top + ptToPx(36) * zoom}px` }} />
            )}
          </React.Fragment>
        );
      })}

      {/* Top margin handle */}
      <div
        className="ruler-handle-v"
        style={{ top: `${topMarginPx}px` }}
        onPointerDown={(e) => startDrag('marginTop', e)}
        title={`Top Margin: ${Math.round(page.marginTopPt)} pt (drag to adjust)`}
      />

      {/* Bottom margin handle */}
      <div
        className="ruler-handle-v"
        style={{ top: `${heightPx - bottomMarginPx}px` }}
        onPointerDown={(e) => startDrag('marginBottom', e)}
        title={`Bottom Margin: ${Math.round(page.marginBottomPt)} pt (drag to adjust)`}
      />

      {/* Page height handle */}
      <div
        className="ruler-handle-edge-v"
        style={{ top: `${heightPx}px` }}
        onPointerDown={(e) => startDrag('height', e)}
        title={`Page Height: ${Math.round(page.heightPt)} pt (drag to resize)`}
      />

      {dragLabel && <div className="ruler-drag-tooltip vertical">{dragLabel}</div>}
    </div>
  );
};

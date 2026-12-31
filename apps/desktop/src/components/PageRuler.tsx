import React, { useEffect, useMemo, useState } from 'react';
import type { PageSetup, ParagraphBlock } from '@intact-office/core';
import { pageGeometry } from './pagination';
import { PT_TO_PX } from './richText';

export const PT_PER_CM = 72 / 2.54;
export const PX_PER_CM = 96 / 2.54;
const MIN_BODY_PT = 100;

export type RulerDragKind =
  | 'left-margin'
  | 'right-margin'
  | 'first-line'
  | 'left-indent'
  | 'right-indent';

interface DragState {
  kind: RulerDragKind;
  startClientX: number;
  startPt: number;
  currentPt: number;
}

export interface PageRulerProps {
  pageSetup: PageSetup;
  zoom: number;
  activeParagraph: ParagraphBlock | null;
  showIndentHandles: boolean;
  onUpdatePageSetup: (patch: Partial<PageSetup>) => void;
  onUpdateParagraphIndent: (patch: {
    indentFirstLinePt?: number;
    indentLeftPt?: number;
    indentRightPt?: number;
  }) => void;
}

export function ptToCm(pt: number): number {
  return Math.round((pt / PT_PER_CM) * 100) / 100;
}

export function cmToPt(cm: number): number {
  return Math.round(cm * PT_PER_CM * 10) / 10;
}

export function snapPtToCmGrid(pt: number, fine = false): number {
  const stepCm = fine ? 0.05 : 0.1;
  const cm = Math.round(pt / PT_PER_CM / stepCm) * stepCm;
  return Math.max(0, Math.round(cm * PT_PER_CM * 10) / 10);
}

export function clampRulerDragPt(
  kind: RulerDragKind,
  rawPt: number,
  pageSetup: PageSetup,
  paragraph?: { indentLeftPt?: number; indentRightPt?: number; indentFirstLinePt?: number } | null,
): number {
  const pageWidthPt = pageSetup.widthPt;
  const leftMarginPt = pageSetup.marginLeftPt;
  const rightMarginPt = pageSetup.marginRightPt;
  const bodyWidthPt = Math.max(MIN_BODY_PT, pageWidthPt - leftMarginPt - rightMarginPt);

  if (kind === 'left-margin') {
    const max = Math.max(0, pageWidthPt - rightMarginPt - MIN_BODY_PT);
    return Math.max(0, Math.min(max, rawPt));
  }
  if (kind === 'right-margin') {
    const max = Math.max(0, pageWidthPt - leftMarginPt - MIN_BODY_PT);
    return Math.max(0, Math.min(max, rawPt));
  }
  if (kind === 'left-indent') {
    const rightIndent = paragraph?.indentRightPt ?? 0;
    const max = Math.max(0, bodyWidthPt - rightIndent - 36);
    return Math.max(0, Math.min(max, rawPt));
  }
  if (kind === 'right-indent') {
    const leftIndent = paragraph?.indentLeftPt ?? 0;
    const max = Math.max(0, bodyWidthPt - leftIndent - 36);
    return Math.max(0, Math.min(max, rawPt));
  }
  // A negative first-line indent is a hanging indent, bounded by the text margin.
  const leftIndent = paragraph?.indentLeftPt ?? 0;
  const rightIndent = paragraph?.indentRightPt ?? 0;
  const max = Math.max(0, bodyWidthPt - leftIndent - rightIndent - 36);
  return Math.max(-Math.max(0, leftIndent), Math.min(max, rawPt));
}

export const PageRuler: React.FC<PageRulerProps> = ({
  pageSetup,
  zoom,
  activeParagraph,
  showIndentHandles,
  onUpdatePageSetup,
  onUpdateParagraphIndent,
}) => {
  const [drag, setDrag] = useState<DragState | null>(null);
  const dragRef = React.useRef<DragState | null>(null);

  useEffect(() => {
    if (!drag) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        dragRef.current = null;
        setDrag(null);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [drag]);

  const geom = pageGeometry(pageSetup);
  const scale = PT_TO_PX * zoom;
  const totalWidthPx = geom.width * zoom;

  const leftMarginPt = drag?.kind === 'left-margin' ? drag.currentPt : pageSetup.marginLeftPt;
  const rightMarginPt = drag?.kind === 'right-margin' ? drag.currentPt : pageSetup.marginRightPt;
  const leftIndentPt =
    drag?.kind === 'left-indent' ? drag.currentPt : (activeParagraph?.indentLeftPt ?? 0);
  const firstLinePt =
    drag?.kind === 'first-line' ? drag.currentPt : (activeParagraph?.indentFirstLinePt ?? 0);
  const rightIndentPt =
    drag?.kind === 'right-indent' ? drag.currentPt : (activeParagraph?.indentRightPt ?? 0);

  const leftMarginPx = Math.max(0, Math.min(totalWidthPx, leftMarginPt * scale));
  const rightMarginPx = Math.max(0, Math.min(totalWidthPx - leftMarginPx, rightMarginPt * scale));
  const bodyRightPx = totalWidthPx - rightMarginPx;
  const bodyWidthPx = Math.max(0, bodyRightPx - leftMarginPx);

  const leftIndentX = Math.max(leftMarginPx, Math.min(bodyRightPx, leftMarginPx + leftIndentPt * scale));
  const firstLineX = Math.max(
    leftMarginPx,
    Math.min(bodyRightPx, leftMarginPx + (leftIndentPt + firstLinePt) * scale),
  );
  const rightIndentX = Math.max(
    leftMarginPx,
    Math.min(bodyRightPx, bodyRightPx - rightIndentPt * scale),
  );

  const guideX = useMemo(() => {
    if (!drag) return null;
    if (drag.kind === 'left-margin') return leftMarginPx;
    if (drag.kind === 'right-margin') return bodyRightPx;
    if (drag.kind === 'left-indent') return leftIndentX;
    if (drag.kind === 'first-line') return firstLineX;
    return rightIndentX;
  }, [bodyRightPx, drag, firstLineX, leftIndentX, leftMarginPx, rightIndentX]);

  const guideLabel = useMemo(() => {
    if (!drag) return '';
    const cm = ptToCm(drag.currentPt).toFixed(2);
    const pt = Math.round(drag.currentPt * 10) / 10;
    switch (drag.kind) {
      case 'left-margin':
        return `左边距 ${cm} cm`;
      case 'right-margin':
        return `右边距 ${cm} cm`;
      case 'first-line':
        return drag.currentPt < 0
          ? `悬挂缩进 ${ptToCm(-drag.currentPt).toFixed(2)} cm (${-pt} pt)`
          : `首行缩进 ${cm} cm (${pt} pt)`;
      case 'left-indent':
        return `左缩进 ${cm} cm (${pt} pt)`;
      case 'right-indent':
        return `右缩进 ${cm} cm (${pt} pt)`;
    }
  }, [drag]);

  // Build cm ticks anchored at left margin = 0 cm (matching Word / Pages)
  const ticks = useMemo(() => {
    const pxPerCm = PX_PER_CM * zoom;
    const stepCm = pxPerCm >= 28 ? 0.25 : 0.5;
    const result: Array<{ x: number; label?: string; kind: 'major' | 'half' | 'quarter'; inMargin: boolean }> = [];

    const maxRightCm = (totalWidthPx - leftMarginPx) / pxPerCm;
    const stepsRight = Math.floor(maxRightCm / stepCm);
    for (let i = 1; i <= stepsRight; i++) {
      const cm = Math.round(i * stepCm * 100) / 100;
      const x = leftMarginPx + cm * pxPerCm;
      if (x > totalWidthPx - 2) break;
      const isMajor = Math.abs(cm - Math.round(cm)) < 0.001;
      const isHalf = !isMajor && Math.abs(cm * 2 - Math.round(cm * 2)) < 0.001;
      const inMargin = x > bodyRightPx + 0.5;
      result.push({
        x,
        label: isMajor && !inMargin ? String(Math.round(cm)) : undefined,
        kind: isMajor ? 'major' : isHalf ? 'half' : 'quarter',
        inMargin,
      });
    }

    const maxLeftCm = leftMarginPx / pxPerCm;
    const stepsLeft = Math.floor(maxLeftCm / stepCm);
    for (let i = 1; i <= stepsLeft; i++) {
      const cm = Math.round(i * stepCm * 100) / 100;
      const x = leftMarginPx - cm * pxPerCm;
      if (x < 2) break;
      const isMajor = Math.abs(cm - Math.round(cm)) < 0.001;
      const isHalf = !isMajor && Math.abs(cm * 2 - Math.round(cm * 2)) < 0.001;
      result.push({
        x,
        label: isMajor ? String(Math.round(cm)) : undefined,
        kind: isMajor ? 'major' : isHalf ? 'half' : 'quarter',
        inMargin: true,
      });
    }

    return result;
  }, [bodyRightPx, leftMarginPx, totalWidthPx, zoom]);

  const startDrag = (kind: RulerDragKind, startPt: number) => (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    try {
      e.currentTarget.setPointerCapture(e.pointerId);
    } catch {
      // Ignore synthetic PointerEvents without active browser pointer ID.
    }
    const next: DragState = { kind, startClientX: e.clientX, startPt, currentPt: startPt };
    dragRef.current = next;
    setDrag(next);
  };

  const handlePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const cur = dragRef.current;
    if (!cur) return;
    e.preventDefault();
    const deltaPx = e.clientX - cur.startClientX;
    const deltaPt = deltaPx / scale;
    const sign = cur.kind === 'right-margin' || cur.kind === 'right-indent' ? -1 : 1;
    const rawPt = cur.startPt + sign * deltaPt;
    const snapped = snapPtToCmGrid(rawPt, e.altKey);
    const clamped = clampRulerDragPt(cur.kind, snapped, pageSetup, activeParagraph);
    if (clamped !== cur.currentPt) {
      const next = { ...cur, currentPt: clamped };
      dragRef.current = next;
      setDrag(next);
    }
  };

  const finishDrag = (commit: boolean) => (e: React.PointerEvent<HTMLDivElement>) => {
    const finalDrag = dragRef.current;
    if (!finalDrag) return;
    e.stopPropagation();
    dragRef.current = null;
    setDrag(null);
    if (!commit || Math.abs(finalDrag.currentPt - finalDrag.startPt) < 0.2) return;

    if (finalDrag.kind === 'left-margin') {
      onUpdatePageSetup({ marginLeftPt: finalDrag.currentPt });
    } else if (finalDrag.kind === 'right-margin') {
      onUpdatePageSetup({ marginRightPt: finalDrag.currentPt });
    } else if (finalDrag.kind === 'first-line') {
      onUpdateParagraphIndent({ indentFirstLinePt: finalDrag.currentPt });
    } else if (finalDrag.kind === 'left-indent') {
      onUpdateParagraphIndent({ indentLeftPt: finalDrag.currentPt });
    } else if (finalDrag.kind === 'right-indent') {
      onUpdateParagraphIndent({ indentRightPt: finalDrag.currentPt });
    }
  };

  return (
    <div
      className="page-ruler-shell"
      data-page-ruler="true"
      onClick={(e) => e.stopPropagation()}
      onMouseDown={(e) => e.preventDefault()}
    >
      <div className="page-ruler-track" style={{ width: totalWidthPx }}>
        {/* Shaded margins vs bright printable area */}
        <div className="ruler-margin-band left" style={{ width: leftMarginPx }} />
        <div
          className="ruler-body-band"
          style={{ left: leftMarginPx, width: bodyWidthPx }}
        />
        <div
          className="ruler-margin-band right"
          style={{ left: bodyRightPx, width: rightMarginPx }}
        />

        {/* Metric cm ticks & labels */}
        <div className="ruler-ticks" aria-hidden="true">
          {ticks.map((t, i) => (
            <React.Fragment key={i}>
              <span
                className={`ruler-tick ${t.kind} ${t.inMargin ? 'margin' : ''}`}
                style={{ left: t.x }}
              />
              {t.label && (
                <span
                  className={`ruler-label ${t.inMargin ? 'margin' : ''}`}
                  style={{ left: t.x }}
                >
                  {t.label}
                </span>
              )}
            </React.Fragment>
          ))}
        </div>

        {/* Left margin drag seam */}
        <div
          className={`ruler-margin-handle left ${drag?.kind === 'left-margin' ? 'dragging' : ''}`}
          data-ruler-handle="left-margin"
          style={{ left: Math.max(0, leftMarginPx - 6) }}
          title={`拖动调整左边距（当前 ${ptToCm(pageSetup.marginLeftPt).toFixed(2)} cm）`}
          onPointerDown={startDrag('left-margin', pageSetup.marginLeftPt)}
          onPointerMove={handlePointerMove}
          onPointerUp={finishDrag(true)}
          onPointerCancel={finishDrag(false)}
        />

        {/* Right margin drag seam */}
        <div
          className={`ruler-margin-handle right ${drag?.kind === 'right-margin' ? 'dragging' : ''}`}
          data-ruler-handle="right-margin"
          style={{ left: Math.min(totalWidthPx - 6, bodyRightPx) }}
          title={`拖动调整右边距（当前 ${ptToCm(pageSetup.marginRightPt).toFixed(2)} cm）`}
          onPointerDown={startDrag('right-margin', pageSetup.marginRightPt)}
          onPointerMove={handlePointerMove}
          onPointerUp={finishDrag(true)}
          onPointerCancel={finishDrag(false)}
        />

        {/* Paragraph indent handles (only when a body paragraph is active) */}
        {showIndentHandles && activeParagraph && (
          <>
            <div
              className={`ruler-indent-handle first-line ${drag?.kind === 'first-line' ? 'dragging' : ''}`}
              data-ruler-handle="first-line"
              style={{ left: firstLineX }}
              title={`拖动调整首行缩进（当前 ${ptToCm(activeParagraph.indentFirstLinePt ?? 0).toFixed(2)} cm）`}
              onPointerDown={startDrag('first-line', activeParagraph.indentFirstLinePt ?? 0)}
              onPointerMove={handlePointerMove}
              onPointerUp={finishDrag(true)}
              onPointerCancel={finishDrag(false)}
            />
            <div
              className={`ruler-indent-handle left-indent ${drag?.kind === 'left-indent' ? 'dragging' : ''}`}
              data-ruler-handle="left-indent"
              style={{ left: leftIndentX }}
              title={`拖动调整左缩进（当前 ${ptToCm(activeParagraph.indentLeftPt ?? 0).toFixed(2)} cm）`}
              onPointerDown={startDrag('left-indent', activeParagraph.indentLeftPt ?? 0)}
              onPointerMove={handlePointerMove}
              onPointerUp={finishDrag(true)}
              onPointerCancel={finishDrag(false)}
            />
            <div
              className={`ruler-indent-handle right-indent ${drag?.kind === 'right-indent' ? 'dragging' : ''}`}
              data-ruler-handle="right-indent"
              style={{ left: rightIndentX }}
              title={`拖动调整右缩进（当前 ${ptToCm(activeParagraph.indentRightPt ?? 0).toFixed(2)} cm）`}
              onPointerDown={startDrag('right-indent', activeParagraph.indentRightPt ?? 0)}
              onPointerMove={handlePointerMove}
              onPointerUp={finishDrag(true)}
              onPointerCancel={finishDrag(false)}
            />
          </>
        )}

        {/* Live drag vertical alignment guide + cm readout tooltip */}
        {drag && guideX !== null && (
          <>
            <div className="ruler-guide-line" style={{ left: guideX }} />
            <div
              className="ruler-drag-tooltip"
              style={{ left: Math.max(48, Math.min(totalWidthPx - 48, guideX)) }}
            >
              {guideLabel}
            </div>
          </>
        )}
      </div>
    </div>
  );
};

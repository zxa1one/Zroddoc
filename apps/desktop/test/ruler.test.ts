import { describe, expect, it } from 'vitest';
import type { PageSetup } from '@intact-office/core';
import {
  clampRulerDragPt,
  cmToPt,
  ptToCm,
  snapPtToCmGrid,
} from '../src/components/PageRuler.js';

const a4: PageSetup = {
  widthPt: 595.3,
  heightPt: 841.9,
  marginTopPt: 72,
  marginRightPt: 90,
  marginBottomPt: 72,
  marginLeftPt: 90,
  orientation: 'portrait',
};

describe('horizontal ruler math and clamping', () => {
  it('converts between pt and cm accurately', () => {
    expect(ptToCm(72)).toBeCloseTo(2.54, 2);
    expect(ptToCm(90)).toBeCloseTo(3.18, 2);
    expect(cmToPt(2.54)).toBeCloseTo(72, 0);
  });

  it('snaps dragged values to 0.1 cm grid and 0.05 cm fine grid', () => {
    const coarse = snapPtToCmGrid(cmToPt(2.54), false);
    expect(ptToCm(coarse)).toBeCloseTo(2.5, 1);

    const fine = snapPtToCmGrid(cmToPt(2.54), true);
    expect(ptToCm(fine)).toBeCloseTo(2.55, 2);
  });

  it('prevents dragging margins or indents past valid printable boundaries', () => {
    // Left margin cannot exceed widthPt - marginRightPt - 100pt
    const maxLeft = clampRulerDragPt('left-margin', 600, a4);
    expect(a4.widthPt - a4.marginRightPt - maxLeft).toBeGreaterThanOrEqual(100);
    expect(clampRulerDragPt('left-margin', -20, a4)).toBe(0);

    // Left indent cannot collide with right indent
    const maxIndent = clampRulerDragPt('left-indent', 500, a4, { indentRightPt: 100 });
    const bodyWidthPt = a4.widthPt - a4.marginLeftPt - a4.marginRightPt;
    expect(bodyWidthPt - 100 - maxIndent).toBeGreaterThanOrEqual(36);

    // Hanging indents may extend back to the margin, but no further.
    expect(clampRulerDragPt('first-line', -15, a4, { indentLeftPt: 20 })).toBe(-15);
    expect(clampRulerDragPt('first-line', -40, a4, { indentLeftPt: 20 })).toBe(-20);
    const maxFirst = clampRulerDragPt('first-line', 500, a4, { indentLeftPt: 40, indentRightPt: 40 });
    expect(bodyWidthPt - 40 - 40 - maxFirst).toBeGreaterThanOrEqual(36);
  });
});

import { describe, expect, it } from 'vitest';
import type { PageSetup, SectionLayoutInfo, ParagraphBlock, ParagraphSegment, TableBlock } from '@intact-office/core';
import {
  graphemeBoundaries,
  pageFlows,
  pageGeometry,
  printPageRules,
  sectionFlows,
  tableGroups,
  resolveTableColumnWidths,
  rowGroups,
} from '../src/components/pagination.js';

function makeParagraph(
  id: string,
  segments: ParagraphSegment[],
  extra: Partial<ParagraphBlock> = {},
): ParagraphBlock {
  const plainText = segments
    .map((seg) => {
      if (seg.kind === 'text' && seg.trackChange?.type !== 'del') return seg.text;
      if (seg.kind === 'break') return seg.breakType === 'tab' ? '\t' : seg.breakType === 'line' ? '\n' : '';
      return '';
    })
    .join('');
  return {
    type: 'paragraph',
    id,
    partPath: 'word/document.xml',
    segments,
    plainText,
    defaultFormat: {},
    ...extra,
  };
}

function makeTable(
  rows: Array<Array<{ colSpan?: number; rowSpan?: number; widthPt?: number; vMergedContinuation?: boolean }>>,
  colWidthsPt?: number[],
): TableBlock {
  return {
    type: 'table',
    id: 'body:t:0',
    partPath: 'word/document.xml',
    colWidthsPt,
    rows: rows.map((cells, r) => ({
      id: `body:t:0:r:${r}`,
      rowIndex: r,
      isHeader: r === 0,
      hasVerticalMerge: cells.some((c) => (c.rowSpan ?? 1) > 1 || c.vMergedContinuation),
      cells: cells.map((c, ci) => ({
        id: `body:t:0:r:${r}:c:${ci}`,
        colSpan: c.colSpan ?? 1,
        rowSpan: c.rowSpan ?? 1,
        vMergedContinuation: Boolean(c.vMergedContinuation),
        widthPt: c.widthPt,
        paragraphs: [],
      })),
    })),
  };
}

describe('pagination geometry and flow splitting', () => {
  it('computes exact A4 and landscape pixel geometry and clamps extreme margins safely', () => {
    const a4: PageSetup = {
      widthPt: 595.3,
      heightPt: 841.9,
      marginTopPt: 72,
      marginRightPt: 90,
      marginBottomPt: 72,
      marginLeftPt: 90,
      orientation: 'portrait',
    };
    expect(pageGeometry(a4)).toEqual({
      width: 794,
      height: 1123,
      top: 96,
      right: 120,
      bottom: 96,
      left: 120,
      bodyWidth: 554,
      bodyHeight: 931,
      columnCount: 1,
      columnSpacePx: 0,
      columnWidth: 554,
    });

    const twoCol = pageGeometry({ ...a4, columnCount: 2, columnSpacePt: 21.25 });
    expect(twoCol.columnCount).toBe(2);
    expect(twoCol.columnSpacePx).toBe(28);
    expect(twoCol.columnWidth).toBe(263);

    const threeCol = pageGeometry({ ...a4, columnCount: 3, columnSpacePt: 18 });
    expect(threeCol.columnCount).toBe(3);
    expect(threeCol.columnSpacePx).toBe(24);
    expect(threeCol.columnWidth).toBe(168);

    const clampedCols = pageGeometry({ ...a4, columnCount: 9 });
    expect(clampedCols.columnCount).toBe(4);
    expect(clampedCols.columnWidth).toBeGreaterThanOrEqual(72);

    const malformed: PageSetup = {
      widthPt: 595.3,
      heightPt: 841.9,
      marginTopPt: -600,
      marginRightPt: 500,
      marginBottomPt: 600,
      marginLeftPt: 500,
      orientation: 'portrait',
    };
    const safe = pageGeometry(malformed);
    expect(safe.bodyWidth).toBeGreaterThanOrEqual(72);
    expect(safe.bodyHeight).toBeGreaterThanOrEqual(72);
  });

  it('splits manual page breaks with accurate UTF-16 offsets ignoring deleted revisions', () => {
    const p = makeParagraph(
      'body:p:0',
      [
        { kind: 'text', text: '删除', format: {}, trackChange: { type: 'del' } },
        { kind: 'text', text: '前段🌍', format: {} },
        { kind: 'break', breakType: 'page' },
        { kind: 'text', text: '后段', format: {} },
      ],
      { indentFirstLinePt: 24, spaceBeforePt: 12, spaceAfterPt: 8, listMarker: '1.' },
    );
    const flows = pageFlows([p]);
    expect(flows).toHaveLength(2);
    expect(flows[0][0]).toMatchObject({ start: 0, first: true });
    expect((flows[0][0].block as ParagraphBlock).spaceAfterPt).toBe(0);
    expect((flows[0][0].block as ParagraphBlock).indentFirstLinePt).toBe(24);
    expect(flows[1][0]).toMatchObject({ start: 4, first: false });
    expect((flows[1][0].block as ParagraphBlock).indentFirstLinePt).toBe(0);
    expect((flows[1][0].block as ParagraphBlock).spaceBeforePt).toBe(0);
    expect((flows[1][0].block as ParagraphBlock).spaceAfterPt).toBe(8);
    expect((flows[1][0].block as ParagraphBlock).listMarker).toBeUndefined();
  });

  it('preserves consecutive blank pages, trailing page-break anchor, and next-page section breaks', () => {
    const p0 = makeParagraph('body:p:0', [{ kind: 'text', text: '第一页', format: {} }], { sectionBreakNextPage: true });
    const p1 = makeParagraph('body:p:1', [{ kind: 'text', text: '第二节', format: {} }]);
    const br1 = makeParagraph('body:p:2', [{ kind: 'break', breakType: 'page' }]);
    const br2 = makeParagraph('body:p:3', [{ kind: 'break', breakType: 'page' }]);
    const flows = pageFlows([p0, p1, br1, br2]);

    // Flow 0: p0 -> section break -> Flow 1: p1 -> br1 -> Flow 2: empty -> br2 -> Flow 3: trailing anchor
    expect(flows).toHaveLength(4);
    expect(flows[0].map((f) => f.block.id)).toEqual(['body:p:0']);
    expect(flows[1].map((f) => f.block.id)).toEqual(['body:p:1']);
    expect(flows[2]).toHaveLength(0);
    expect(flows[3].map((f) => f.block.id)).toEqual(['body:p:3']);
    expect(flows[3][0]).toMatchObject({ start: 0, first: true });
  });

  it('does not insert an extra page before pageBreakBefore on an already empty flow', () => {
    const p0 = makeParagraph('body:p:0', [{ kind: 'text', text: '首页', format: {} }], { pageBreakBefore: true });
    const p1 = makeParagraph('body:p:1', [{ kind: 'text', text: '次页', format: {} }], { pageBreakBefore: true });
    const flows = pageFlows([p0, p1]);
    expect(flows).toHaveLength(2);
    expect(flows[0][0].block.id).toBe('body:p:0');
    expect(flows[1][0].block.id).toBe('body:p:1');
  });

  it('groups overlapping vertical rowSpans into indivisible row groups', () => {
    const table = makeTable([
      [{ rowSpan: 2 }, { rowSpan: 1 }],
      [{ vMergedContinuation: true }, { rowSpan: 2 }],
      [{ rowSpan: 1 }, { vMergedContinuation: true }],
      [{ rowSpan: 1 }, { rowSpan: 1 }],
    ]);
    const groups = rowGroups(table.rows);
    expect(groups.map((g) => g.map((r) => r.rowIndex))).toEqual([[0, 1, 2], [3]]);
  });

  it('resolves table column widths from tblGrid, merged header rows, and partial tcW', () => {
    const gridTable = makeTable([[{ colSpan: 3 }], [{}, {}, {}]], [180, 120, 150]);
    expect(resolveTableColumnWidths(gridTable)).toEqual([180, 120, 150]);

    const mergedHeader = makeTable([
      [{ colSpan: 3, widthPt: 360 }],
      [{ widthPt: 60 }, { widthPt: 200 }, { widthPt: 100 }],
    ]);
    expect(resolveTableColumnWidths(mergedHeader)).toEqual([60, 200, 100]);

    const partial = makeTable([
      [{}, { widthPt: 200 }, { widthPt: 100 }],
    ]);
    expect(resolveTableColumnWidths(partial)).toEqual([150, 200, 100]);
  });

  it('keeps surrogate pairs and ZWJ emoji clusters intact in graphemeBoundaries', () => {
    const text = 'A🌍B👨‍👩‍👧‍👦C';
    const bounds = graphemeBoundaries(text);
    const pieces = bounds.slice(0, -1).map((start, i) => text.slice(start, bounds[i + 1]));
    expect(pieces).toEqual(['A', '🌍', 'B', '👨‍👩‍👧‍👦', 'C']);
  });
});

describe('section and table pagination', () => {
  const portrait: PageSetup = { widthPt: 612, heightPt: 792, marginTopPt: 36, marginLeftPt: 36,
    marginBottomPt: 36, marginRightPt: 36, orientation: 'portrait' };
  const landscape: PageSetup = { ...portrait, widthPt: 792, heightPt: 612, orientation: 'landscape' };
  const sections: SectionLayoutInfo[] = [portrait,portrait,landscape].map((pageSetup,i) => ({
    sectionIndex: i, startBlockIndex: i, endBlockIndex: i, startType: i === 0 ? 'nextPage' : 'continuous', pageSetup,
  }));
  it('keeps a continuous section on the same page until a geometry change', () => {
    const paragraphs = ['A','B','C'].map((text,i) =>
      makeParagraph('p'+i,[{ kind: 'text', text, format: {} }]));
    const flows = sectionFlows(paragraphs, sections);
    expect(flows.map(f => f.fragments.map(p => p.sectionIndex))).toEqual([[0,1],[2]]);
    paragraphs[1].pageBreakBefore = true;
    expect(sectionFlows(paragraphs,sections).map(f => f.sectionIndex)).toEqual([0,1,2]);
  });
  it('prints each section on the correct named sheet including a single-page fallback', () => {
    const result = printPageRules(sections, portrait);
    expect(result).toContain('@page zroddoc0 { size: 612pt 792pt; margin: 0; }');
    expect(result).toContain('@page zroddoc2 { size: 792pt 612pt; margin: 0; }');
    expect(result).toContain('[data-section-index="2"] { page: zroddoc2; }');
    expect(printPageRules([],portrait)).toContain('@page zroddoc0');
  });
  it('repeats only leading header groups and keeps vertical merges indivisible', () => {
    const t = makeTable([[{}],[{}],[{ rowSpan: 2 }],[{ vMergedContinuation: true }],[{}]]);
    t.rows[1].isHeader = true;
    t.rows[4].isHeader = true;
    expect(tableGroups(t.rows).map(g => [g.header,g.rows.length])).toEqual([[true,2],[false,2],[false,1]]);
    t.rows[1].cells[0].rowSpan = 2;
    expect(tableGroups(t.rows).map(g => [g.header,g.rows.length])).toEqual([[true,1],[false,3],[false,1]]);
    t.rows[0].isHeader = false;
    expect(tableGroups(t.rows).some(g => g.header)).toBe(false);
    expect(tableGroups(t.rows.map(r => ({...r,isHeader:true}))).some(g => g.header)).toBe(false);
  });
});

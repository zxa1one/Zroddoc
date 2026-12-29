import { describe, expect, it } from 'vitest';
import { createSampleDocx, IntactDocxSession, type TableBlock } from '../src/index.js';

function getTable(session: IntactDocxSession, idx = 3): TableBlock {
  const b = session.getDocument().blocks[idx];
  if (b.type !== 'table') throw new Error('Expected table');
  return b;
}

function assertGridBalanced(tbl: TableBlock) {
  const expected = tbl.colWidthsPt?.length ?? tbl.rows[0].cells.reduce((s, c) => s + c.colSpan, 0);
  for (const row of tbl.rows) {
    const sum = row.cells.reduce((s, c) => s + c.colSpan, 0);
    expect(sum).toBe(expected);
  }
}

describe('surgical table column resize, auto-fit, merge, and split', () => {
  it('resizes table columns cleanly in tblGrid and tcW and supports undo/redo', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    const res = session.applyEdit({
      type: 'resizeTableColumns',
      tableId: 'body:t:0',
      colWidthsPt: [100, 140, 175],
    });
    expect(res.changed).toBe(true);
    const tbl = getTable(session);
    expect(tbl.colWidthsPt).toEqual([100, 140, 175]);
    expect(tbl.rows[0].cells[0].widthPt).toBe(100);
    expect(tbl.rows[0].cells[1].widthPt).toBe(140);
    expect(tbl.rows[0].cells[2].widthPt).toBe(175);
    assertGridBalanced(tbl);

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);

    expect(session.undo()).toBe(true);
    expect(getTable(session).colWidthsPt).not.toEqual([100, 140, 175]);
  });

  it('auto-fits table width proportionally to the current printable page width', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    session.applyEdit({ type: 'resizeTableColumns', tableId: 'body:t:0', colWidthsPt: [60, 120, 60] });
    session.applyEdit({ type: 'autoFitTableToPage', tableId: 'body:t:0' });
    const tbl = getTable(session);
    const bodyPt = 595.3 - 90 - 90;
    const sum = tbl.colWidthsPt!.reduce((a, b) => a + b, 0);
    expect(sum).toBeCloseTo(bodyPt, 0);
    // Preserves 1:2:1 proportions
    expect(tbl.colWidthsPt![1] / tbl.colWidthsPt![0]).toBeCloseTo(2, 1);
  });

  it('merges cells horizontally and vertically, concatenates content, rejects L-shapes, and unmerges cleanly', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    // Merge row 1 col 0 + col 1 horizontally
    session.applyEdit({
      type: 'mergeTableCells',
      tableId: 'body:t:0',
      rowIndex: 1,
      colIndex: 0,
      direction: 'right',
    });
    let tbl = getTable(session);
    expect(tbl.rows[1].cells).toHaveLength(2);
    expect(tbl.rows[1].cells[0].colSpan).toBe(2);
    expect(tbl.rows[1].cells[0].paragraphs.map((p) => p.plainText).join('|')).toBe('无损 XML 补丁内核|架构组');
    assertGridBalanced(tbl);

    // Attempting to merge row 1 col 0 (colSpan=2) down into row 2 col 0 (colSpan=1) must reject L-shape!
    expect(() =>
      session.applyEdit({
        type: 'mergeTableCells',
        tableId: 'body:t:0',
        rowIndex: 1,
        colIndex: 0,
        direction: 'down',
      }),
    ).toThrow(/跨列数不一致/);

    // Merge row 2 col 0 + col 1 right first, then merge row 1 down into row 2 -> 2x2 rectangular block!
    session.applyEdit({
      type: 'mergeTableCells',
      tableId: 'body:t:0',
      rowIndex: 2,
      colIndex: 0,
      direction: 'right',
    });
    session.applyEdit({
      type: 'mergeTableCells',
      tableId: 'body:t:0',
      rowIndex: 1,
      colIndex: 0,
      direction: 'down',
    });
    tbl = getTable(session);
    expect(tbl.rows[1].cells[0].colSpan).toBe(2);
    expect(tbl.rows[1].cells[0].rowSpan).toBe(2);
    expect(tbl.rows[2].cells[0].vMergedContinuation).toBe(true);
    assertGridBalanced(tbl);

    // Split the 2x2 merged block back into 4 normal cells!
    session.applyEdit({
      type: 'splitTableCell',
      tableId: 'body:t:0',
      rowIndex: 1,
      colIndex: 0,
    });
    tbl = getTable(session);
    expect(tbl.rows[1].cells).toHaveLength(3);
    expect(tbl.rows[2].cells).toHaveLength(3);
    expect(tbl.rows[1].cells[0].colSpan).toBe(1);
    expect(tbl.rows[1].cells[0].rowSpan).toBe(1);
    expect(tbl.rows[2].cells[0].vMergedContinuation).toBe(false);
    assertGridBalanced(tbl);
  });

  it('splits a normal 1x1 cell horizontally into 2 while keeping every other row balanced in tblGrid', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    session.applyEdit({
      type: 'splitTableCell',
      tableId: 'body:t:0',
      rowIndex: 1,
      colIndex: 1,
    });
    const tbl = getTable(session);
    expect(tbl.colWidthsPt).toHaveLength(4);
    expect(tbl.rows[1].cells).toHaveLength(4);
    // Rows 0 and 2 expanded their covering cell to colSpan = 2
    expect(tbl.rows[0].cells[1].colSpan).toBe(2);
    expect(tbl.rows[2].cells[1].colSpan).toBe(2);
    assertGridBalanced(tbl);

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });
});

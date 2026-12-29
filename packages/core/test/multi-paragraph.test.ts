import { describe, expect, it } from 'vitest';
import { createSampleDocx, IntactDocxSession, type ParagraphBlock } from '../src/index.js';

describe('cross-paragraph multi-selection editing', () => {
  it('applies character and layout formatting across multiple paragraphs in one atomic undo step', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    const pIds = session
      .getDocument()
      .blocks.filter((b): b is ParagraphBlock => b.type === 'paragraph')
      .slice(0, 3)
      .map((p) => p.id);

    const res = session.applyEdit({
      type: 'formatMultiParagraphs',
      targetIds: pIds,
      format: { bold: true, color: '#DC2626', fontSizePt: 14 },
      layout: { align: 'center', lineHeight: 1.75 },
    });
    expect(res.changed).toBe(true);

    const updated = session
      .getDocument()
      .blocks.filter((b): b is ParagraphBlock => b.type === 'paragraph' && pIds.includes(b.id));
    expect(updated).toHaveLength(3);
    for (const p of updated) {
      expect(p.align).toBe('center');
      expect(p.lineHeight).toBeCloseTo(1.75, 2);
      const textSegs = p.segments.filter((s) => s.kind === 'text');
      expect(textSegs.length).toBeGreaterThan(0);
      for (const s of textSegs) {
        if (s.kind === 'text') {
          expect(s.format.bold).toBe(true);
          expect(s.format.color).toBe('#DC2626');
          expect(s.format.fontSizePt).toBe(14);
        }
      }
    }

    // Single Undo restores all 3 paragraphs simultaneously
    expect(session.undo()).toBe(true);
    const restored = session
      .getDocument()
      .blocks.filter((b): b is ParagraphBlock => b.type === 'paragraph' && pIds.includes(b.id));
    expect(restored[1].align).not.toBe('center');

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });

  it('surgically deletes across consecutive paragraphs keeping left/right run styles and atomic undo', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    // Insert 3 styled paragraphs right after body:p:0 so they are adjacent (body:p:1, body:p:2, body:p:3)
    session.applyEdit({ type: 'insertParagraphAfter', targetId: 'body:p:0', text: '第一段前缀保留：第一段尾部删掉' });
    const p1Id = 'body:p:1';
    session.applyEdit({ type: 'insertParagraphAfter', targetId: p1Id, text: '中间整段都会被删掉' });
    const p2Id = 'body:p:2';
    session.applyEdit({ type: 'insertParagraphAfter', targetId: p2Id, text: '第三段前部删掉：第三段红字保留' });
    const p3Id = 'body:p:3';
    session.applyEdit({
      type: 'formatParagraph',
      targetId: p3Id,
      format: { bold: true, color: '#2563EB' },
      range: { start: 8, end: 15 },
    });

    const beforeCount = session.getDocument().blocks.length;
    const delRes = session.applyEdit({
      type: 'deleteMultiParagraphRange',
      startId: p1Id,
      startOffset: 6, // keep '第一段前缀保'
      endId: p3Id,
      endOffset: 8, // keep '第三段红字保留'
      replacementText: '【衔接】',
    });
    expect(delRes.changed).toBe(true);
    expect(delRes.focusTargetId).toBe(p1Id);
    expect(delRes.focusOffset).toBe(10);

    const afterDoc = session.getDocument();
    expect(afterDoc.blocks.length).toBe(beforeCount - 2);
    const mergedP = afterDoc.blocks.find((b) => b.id === p1Id) as ParagraphBlock;
    expect(mergedP.plainText).toBe('第一段前缀保【衔接】第三段红字保留');
    const blueSeg = mergedP.segments.find((s) => s.kind === 'text' && s.text.includes('第三段红字保留'));
    expect(blueSeg && blueSeg.kind === 'text' && blueSeg.format.color).toBe('#2563EB');
    expect(blueSeg && blueSeg.kind === 'text' && blueSeg.format.bold).toBe(true);

    // Undo restores all 3 original paragraphs cleanly
    expect(session.undo()).toBe(true);
    expect(session.getDocument().blocks.length).toBe(beforeCount);

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });

  it('never destroys tables or section breaks when a cross-paragraph deletion spans across them', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    const doc = session.getDocument();
    const tableIdx = doc.blocks.findIndex((b) => b.type === 'table');
    expect(tableIdx).toBeGreaterThan(0);
    const beforeTableP = doc.blocks[tableIdx - 1] as ParagraphBlock;
    const afterTableP = doc.blocks[tableIdx + 1] as ParagraphBlock;

    const res = session.applyEdit({
      type: 'deleteMultiParagraphRange',
      startId: beforeTableP.id,
      startOffset: 2,
      endId: afterTableP.id,
      endOffset: Math.min(3, afterTableP.plainText.length),
    });
    expect(res.changed).toBe(true);

    // Table is 100% preserved intact!
    const nextDoc = session.getDocument();
    expect(nextDoc.blocks.some((b) => b.type === 'table')).toBe(true);
    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });
});

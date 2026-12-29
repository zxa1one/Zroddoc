import { describe, expect, it } from 'vitest';
import { createSampleDocx, IntactDocxSession, type ParagraphBlock } from '../src/index.js';

describe('Format Painter and surgical rich-content paste', () => {
  it('applies painted character and paragraph styles atomically with single-step undo', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    const res = session.applyEdit({
      type: 'applyPaintedFormat',
      targetId: 'body:p:1',
      charFormat: { bold: true, italic: true, color: '#DC2626', fontSizePt: 14 },
      paragraphLayout: { align: 'center', lineHeight: 2.0, indentFirstLinePt: 0 },
    });
    expect(res.changed).toBe(true);
    const p1 = session.getDocument().blocks[1] as ParagraphBlock;
    expect(p1.align).toBe('center');
    expect(p1.lineHeight).toBe(2.0);
    expect(p1.segments.filter((s) => s.kind === 'text').every((s) => s.kind === 'text' && s.format.bold && s.format.color === '#DC2626')).toBe(true);

    // Single Undo reverts BOTH character format and paragraph layout together!
    expect(session.undo()).toBe(true);
    const restored = session.getDocument().blocks[1] as ParagraphBlock;
    expect(restored.align).not.toBe('center');
  });

  it('splices single-paragraph rich runs into the middle of an existing paragraph without touching surrounding runs', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    const before = (session.getDocument().blocks[1] as ParagraphBlock).plainText;
    const res = session.applyEdit({
      type: 'pasteRichContent',
      targetId: 'body:p:1',
      offset: 4,
      endOffset: 4,
      paragraphs: [
        {
          runs: [
            { text: '蓝字', format: { color: '#2563EB', bold: true } },
            { text: '斜体', format: { italic: true, highlight: '#FEF08A' } },
          ],
        },
      ],
    });
    expect(res.changed).toBe(true);
    expect(res.focusOffset).toBe(8);
    const p1 = session.getDocument().blocks[1] as ParagraphBlock;
    expect(p1.plainText).toBe(before.slice(0, 4) + '蓝字斜体' + before.slice(4));
    const blueRun = p1.segments.find((s) => s.kind === 'text' && s.text === '蓝字');
    const italicRun = p1.segments.find((s) => s.kind === 'text' && s.text === '斜体');
    const origRed = p1.segments.find((s) => s.kind === 'text' && s.text.includes('外科手术式无损编辑'));
    expect(blueRun && blueRun.kind === 'text' && blueRun.format).toMatchObject({ color: '#2563EB', bold: true });
    expect(italicRun && italicRun.kind === 'text' && italicRun.format).toMatchObject({ italic: true });
    expect(origRed && origRed.kind === 'text' && origRed.format).toMatchObject({ bold: true, color: '#DC2626' });

    expect(session.exportAndVerify().report.untouchedSha256Verified).toBe(true);
  });

  it('splits and inserts multi-paragraph formatted paste cleanly with headings and preserves trailing content', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    const origCount = session.getDocument().blocks.length;
    const res = session.applyEdit({
      type: 'pasteRichContent',
      targetId: 'body:p:1',
      offset: 4,
      endOffset: 6,
      paragraphs: [
        { runs: [{ text: '首段接续', format: { bold: true } }] },
        { headingLevel: 2, align: 'center', runs: [{ text: '粘贴小标题', format: { color: '#1D4ED8' } }] },
        { runs: [{ text: '末段开头', format: { italic: true } }] },
      ],
    });
    expect(res.changed).toBe(true);
    expect(res.focusTargetId).toBe('body:p:3');
    expect(res.focusOffset).toBe(4);
    const doc = session.getDocument();
    expect(doc.blocks.length).toBe(origCount + 2);
    expect((doc.blocks[1] as ParagraphBlock).plainText).toBe('这是一份首段接续');
    expect((doc.blocks[2] as ParagraphBlock).plainText).toBe('粘贴小标题');
    expect((doc.blocks[2] as ParagraphBlock).outlineLevel).toBe(1);
    expect((doc.blocks[2] as ParagraphBlock).align).toBe('center');
    expect((doc.blocks[3] as ParagraphBlock).plainText.startsWith('末段开头演示')).toBe(true);

    // Single Undo restores original block count
    expect(session.undo()).toBe(true);
    expect(session.getDocument().blocks.length).toBe(origCount);
  });
});

import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { createSampleDocx, IntactDocxSession, type ParagraphBlock } from '../src/index.js';

function getImageSeg(session: IntactDocxSession) {
  const p = session.getDocument().blocks[6] as ParagraphBlock;
  const img = p.segments.find((s) => s.kind === 'image');
  if (!img || img.kind !== 'image') throw new Error('Expected image segment');
  return img;
}

describe('surgical image drag resize and text wrap mode', () => {
  it('switches image cleanly between inline, square-left, square-right, and top-bottom while preserving graphic verbatim', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    expect(getImageSeg(session).wrapMode).toBe('inline');

    session.applyEdit({
      type: 'setImageWrapMode',
      targetId: 'body:p:5',
      relId: 'rId5',
      wrapMode: 'square-left',
    });
    expect(getImageSeg(session).wrapMode).toBe('square-left');
    let xml = strFromU8(unzipSync(session.exportAndVerify().bytes)['word/document.xml']);
    expect(xml).toContain('<wp:anchor ');
    expect(xml).toContain('<wp:align>left</wp:align>');
    expect(xml).toContain('<wp:wrapSquare wrapText="bothSides"/>');
    expect(xml).toContain('r:embed="rId5"');

    session.applyEdit({
      type: 'setImageWrapMode',
      targetId: 'body:p:5',
      relId: 'rId5',
      wrapMode: 'square-right',
    });
    expect(getImageSeg(session).wrapMode).toBe('square-right');

    session.applyEdit({
      type: 'setImageWrapMode',
      targetId: 'body:p:5',
      relId: 'rId5',
      wrapMode: 'top-bottom',
    });
    expect(getImageSeg(session).wrapMode).toBe('top-bottom');
    xml = strFromU8(unzipSync(session.exportAndVerify().bytes)['word/document.xml']);
    expect(xml).toContain('<wp:wrapTopAndBottom/>');

    // Resize anchored image and convert back to inline
    session.applyEdit({
      type: 'resizeImage',
      targetId: 'body:p:5',
      relId: 'rId5',
      widthPx: 260,
      heightPx: 78,
    });
    expect(getImageSeg(session)).toMatchObject({ widthPx: 260, heightPx: 78, wrapMode: 'top-bottom' });

    session.applyEdit({
      type: 'setImageWrapMode',
      targetId: 'body:p:5',
      relId: 'rId5',
      wrapMode: 'inline',
    });
    expect(getImageSeg(session)).toMatchObject({ widthPx: 260, heightPx: 78, wrapMode: 'inline' });

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });
});

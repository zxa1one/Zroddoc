import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { createNewDocx, IntactDocxSession, type ParagraphBlock } from '../src/index.js';

describe('auto TOC, multi-level heading numbering, captions, and cross-references', () => {
  it('applies hierarchical 1 / 1.1 / 1.1.1 numbering across headings and removes cleanly', () => {
    const session = IntactDocxSession.fromBuffer(createNewDocx('blank'));
    session.applyEdit({ type: 'editParagraphText', targetId: 'body:p:0', newText: '第一章 引言' });
    session.applyEdit({ type: 'formatParagraphLayout', targetId: 'body:p:0', layout: { headingLevel: 1 } });
    session.applyEdit({ type: 'insertParagraphAfter', targetId: 'body:p:0', text: '研究背景' });
    session.applyEdit({ type: 'formatParagraphLayout', targetId: 'body:p:1', layout: { headingLevel: 2 } });
    session.applyEdit({ type: 'insertParagraphAfter', targetId: 'body:p:1', text: '问题定义' });
    session.applyEdit({ type: 'formatParagraphLayout', targetId: 'body:p:2', layout: { headingLevel: 3 } });
    session.applyEdit({ type: 'insertParagraphAfter', targetId: 'body:p:2', text: '第二章 方法' });
    session.applyEdit({ type: 'formatParagraphLayout', targetId: 'body:p:3', layout: { headingLevel: 1 } });
    session.applyEdit({ type: 'insertParagraphAfter', targetId: 'body:p:3', text: '算法设计' });
    session.applyEdit({ type: 'formatParagraphLayout', targetId: 'body:p:4', layout: { headingLevel: 2 } });

    const res = session.applyEdit({ type: 'applyHeadingNumbering', enabled: true });
    expect(res.changed).toBe(true);

    const paras = session.getDocument().blocks as ParagraphBlock[];
    expect(paras.map((p) => p.listMarker)).toEqual(['1', '1.1', '1.1.1', '2', '2.1']);

    // Disable numbering cleanly
    session.applyEdit({ type: 'applyHeadingNumbering', enabled: false });
    const cleared = session.getDocument().blocks as ParagraphBlock[];
    expect(cleared.every((p) => !p.listMarker)).toBe(true);

    // Undo restores hierarchical numbering
    expect(session.undo()).toBe(true);
    expect((session.getDocument().blocks as ParagraphBlock[]).map((p) => p.listMarker)).toEqual([
      '1',
      '1.1',
      '1.1.1',
      '2',
      '2.1',
    ]);

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });

  it('inserts and idempotently updates a Word TOC SDT with bookmarks, plus captions and REF cross-references', () => {
    const session = IntactDocxSession.fromBuffer(createNewDocx('thesis'));
    const beforeDoc = session.getDocument();
    expect(beforeDoc.hasToc).toBe(false);
    expect(beforeDoc.outline.length).toBeGreaterThanOrEqual(3);

    // Insert TOC
    const tocRes = session.applyEdit({
      type: 'insertOrUpdateToc',
      targetId: 'body:p:1',
      title: '目 录',
      maxLevel: 3,
      pageHints: { 'body:p:2': 1 },
    });
    expect(tocRes.changed).toBe(true);
    const afterToc = session.getDocument();
    expect(afterToc.hasToc).toBe(true);

    // Insert Figure Caption and Cross-Reference pointing to it
    const capRes = session.applyEdit({
      type: 'insertCaption',
      targetId: 'body:p:0',
      kind: 'figure',
      title: '外科手术式补丁架构图',
    });
    expect(capRes.changed).toBe(true);
    const figRef = session.getDocument().references.find((r) => r.kind === 'figure');
    expect(figRef).toBeDefined();
    expect(figRef!.label).toContain('图 1 外科手术式补丁架构图');

    const refRes = session.applyEdit({
      type: 'insertCrossReference',
      targetId: 'body:p:0',
      refTargetId: figRef!.id,
    });
    expect(refRes.changed).toBe(true);

    // Update TOC in place (should NOT duplicate TOC SDT)
    const countBeforeUpdate = session.getDocument().blocks.length;
    session.applyEdit({ type: 'insertOrUpdateToc', title: '目 录', maxLevel: 3 });
    expect(session.getDocument().blocks.length).toBe(countBeforeUpdate);

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
    const docXml = strFromU8(unzipSync(bytes)['word/document.xml']);
    expect(docXml).toContain('Table of Contents');
    expect(docXml).toContain('SEQ Figure');
    expect(docXml).toContain(' REF ');
  });
});

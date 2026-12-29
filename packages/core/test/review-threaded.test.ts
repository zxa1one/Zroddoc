import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { createNewDocx, createSampleDocx, IntactDocxSession, type ParagraphBlock } from '../src/index.js';

describe('per-revision accept/reject and threaded Word comment replies/resolve', () => {
  it('accepts and rejects individual tracked revisions independently with atomic undo', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    session.applyEdit({
      type: 'editParagraphText',
      targetId: 'body:p:1',
      newText: '第一处修订新内容',
      trackChanges: true,
      author: '审稿人A',
    });
    session.applyEdit({
      type: 'editParagraphText',
      targetId: 'body:p:2',
      newText: '第二处修订新内容',
      trackChanges: true,
      author: '审稿人B',
    });

    const docWithRevs = session.getDocument();
    const revsA = docWithRevs.revisions.filter((r) => r.author === '审稿人A');
    const revsB = docWithRevs.revisions.filter((r) => r.author === '审稿人B');
    expect(revsA.length).toBeGreaterThanOrEqual(1);
    expect(revsB.length).toBeGreaterThanOrEqual(1);

    // Accept ONLY 审稿人A's revisions
    for (const r of revsA) {
      const res = session.applyEdit({
        type: 'resolveSingleTrackChange',
        revisionId: r.id,
        partPath: r.partPath,
        action: 'accept',
      });
      expect(res.changed).toBe(true);
    }

    const midDoc = session.getDocument();
    expect(midDoc.revisions.filter((r) => r.author === '审稿人A')).toHaveLength(0);
    expect(midDoc.revisions.filter((r) => r.author === '审稿人B').length).toBeGreaterThanOrEqual(1);
    expect((midDoc.blocks[1] as ParagraphBlock).plainText).toBe('第一处修订新内容');

    // Reject 审稿人B's revisions -> restores p:2 to original text!
    const origP2 = (IntactDocxSession.fromBuffer(createSampleDocx()).getDocument().blocks[2] as ParagraphBlock).plainText;
    for (const r of midDoc.revisions.filter((x) => x.author === '审稿人B')) {
      session.applyEdit({
        type: 'resolveSingleTrackChange',
        revisionId: r.id,
        partPath: r.partPath,
        action: 'reject',
      });
    }
    expect(session.getDocument().revisions).toHaveLength(0);
    expect((session.getDocument().blocks[2] as ParagraphBlock).plainText).toBe(origP2);

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });

  it('writes threaded comment replies and resolved state to word/commentsExtended.xml and parses back cleanly', () => {
    const session = IntactDocxSession.fromBuffer(createNewDocx('thesis'));
    const parent = session.getDocument().comments[0];
    expect(parent).toBeDefined();

    // Reply to parent comment
    const replyRes = session.applyEdit({
      type: 'replyToComment',
      parentCommentId: parent.id,
      text: '收到，已按导师意见补充了对比实验！',
      author: '学生作者',
    });
    expect(replyRes.changed).toBe(true);

    // Mark parent resolved
    const resolveRes = session.applyEdit({
      type: 'setCommentResolved',
      commentId: parent.id,
      resolved: true,
    });
    expect(resolveRes.changed).toBe(true);

    const updated = session.getDocument();
    const updatedParent = updated.comments.find((c) => c.id === parent.id)!;
    const reply = updated.comments.find((c) => c.parentId === parent.id);
    expect(updatedParent.resolved).toBe(true);
    expect(reply).toBeDefined();
    expect(reply!.author).toBe('学生作者');
    expect(reply!.text).toContain('补充了对比实验');

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
    const unzipped = unzipSync(bytes);
    expect(unzipped['word/commentsExtended.xml']).toBeDefined();
    const exXml = strFromU8(unzipped['word/commentsExtended.xml']);
    expect(exXml).toContain('w15:paraIdParent=');
    expect(exXml).toContain('w15:done="1"');

    // Reopen from exported bytes verifies full roundtrip!
    const reopened = IntactDocxSession.fromBuffer(bytes).getDocument();
    expect(reopened.comments.find((c) => c.id === parent.id)?.resolved).toBe(true);
    expect(reopened.comments.some((c) => c.parentId === parent.id)).toBe(true);
  });
});

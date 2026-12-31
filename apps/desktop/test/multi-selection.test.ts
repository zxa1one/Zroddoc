import { describe, expect, it } from 'vitest';
import type { ParagraphBlock } from '@intact-office/core';
import { resolveOrderedMultiSelection } from '../src/components/multiSelection.js';

function makeP(id: string, text: string, bold = false): ParagraphBlock {
  return {
    type: 'paragraph',
    id,
    partPath: 'word/document.xml',
    plainText: text,
    defaultFormat: {},
    segments: [{ kind: 'text', text, format: bold ? { bold: true, color: '#DC2626' } : {} }],
  };
}

describe('cross-paragraph multi-selection resolution', () => {
  it('orders reversed anchor/focus selections and builds exact plainText & styled HTML', () => {
    const blocks = [
      makeP('body:p:0', '第一段完整内容'),
      makeP('body:p:1', '第二段加粗重点', true),
      makeP('body:p:2', '第三段尾部文字'),
    ];
    // Reversed drag from p:2 offset 4 upward to p:0 offset 3
    const resolved = resolveOrderedMultiSelection(blocks, {
      anchorId: 'body:p:2',
      anchorOffset: 4,
      focusId: 'body:p:0',
      focusOffset: 3,
    });
    expect(resolved).not.toBeNull();
    expect(resolved!.startId).toBe('body:p:0');
    expect(resolved!.startOffset).toBe(3);
    expect(resolved!.endId).toBe('body:p:2');
    expect(resolved!.endOffset).toBe(4);
    expect(resolved!.targetIds).toEqual(['body:p:0', 'body:p:1', 'body:p:2']);
    expect(resolved!.plainText).toBe('完整内容\n第二段加粗重点\n第三段尾');
    expect(resolved!.html).toContain('font-weight:bold');
    expect(resolved!.html).toContain('color:#DC2626');
  });

  it('returns null when anchor and focus are in the same paragraph', () => {
    const blocks = [makeP('body:p:0', '单段文本')];
    expect(
      resolveOrderedMultiSelection(blocks, {
        anchorId: 'body:p:0',
        anchorOffset: 0,
        focusId: 'body:p:0',
        focusOffset: 3,
      }),
    ).toBeNull();
  });
});

it('copies heading levels faithfully and computes the toggle from selected runs only', () => {
  const first = makeP('a','left');
  first.segments.push({kind:'text',text:'bold',format:{bold:true}});
  first.plainText += 'bold';
  first.outlineLevel = 0;
  const second = makeP('b','right',true);
  second.outlineLevel = 1;
  const sel = { anchorId:'a',anchorOffset:4,focusId:'b',focusOffset:2 };
  const resolved = resolveOrderedMultiSelection([first,second],sel)!;
  expect(resolved.html).toMatch(/^<h1>.*<\/h1><h2>.*<\/h2>$/);
  expect(resolved.ranges).toEqual({a:{start:4,end:8},b:{start:0,end:2}});
  expect(resolved.format.bold).toBe(true);
  expect(resolveOrderedMultiSelection([first,second],{...sel,anchorOffset:3})!.format.bold).toBe(false);
});

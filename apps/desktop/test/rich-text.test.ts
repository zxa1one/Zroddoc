import { describe, expect, it } from 'vitest';
import type { ParagraphBlock, ParagraphSegment } from '@intact-office/core';
import {
  getFormatAtSelection,
  tabAdvance,
  paragraphStyleToCss,
  runFormatToCss,
} from '../src/components/richText.js';

function makeParagraph(
  segments: ParagraphSegment[],
  extra: Partial<ParagraphBlock> = {},
): ParagraphBlock {
  const plainText = segments
    .map((s) => {
      if (s.kind === 'text' && s.trackChange?.type !== 'del') return s.text;
      if (s.kind === 'break') return s.breakType === 'tab' ? '\t' : s.breakType === 'line' ? '\n' : '';
      return '';
    })
    .join('');
  return {
    type: 'paragraph',
    id: 'body:p:0',
    partPath: 'word/document.xml',
    segments,
    plainText,
    defaultFormat: { fontSizePt: 11, fontFamily: 'Calibri' },
    ...extra,
  };
}

describe('WYSIWYG rich-text formatting resolution', () => {
  it('resolves exact character format under caret across multi-run paragraphs', () => {
    const p = makeParagraph([
      { kind: 'text', text: '普通', format: { fontSizePt: 11 } },
      { kind: 'text', text: '旧词', format: { color: '#991B1B' }, trackChange: { type: 'del' } },
      { kind: 'text', text: '红色加粗', format: { bold: true, color: '#DC2626', fontSizePt: 14 } },
      { kind: 'break', breakType: 'line' },
      { kind: 'text', text: '斜体', format: { italic: true, fontSizePt: 12 } },
    ]);

    // Offset 0 and 1 -> first normal run
    expect(getFormatAtSelection(p, undefined, 0)).toMatchObject({ fontSizePt: 11 });
    expect(getFormatAtSelection(p, undefined, 2).bold).toBeUndefined();

    // Offset 3..6 -> inside "红色加粗" (deleted "旧词" contributes 0 to editable offset)
    expect(getFormatAtSelection(p, undefined, 3)).toMatchObject({
      bold: true,
      color: '#DC2626',
      fontSizePt: 14,
    });
    expect(getFormatAtSelection(p, undefined, 6)).toMatchObject({
      bold: true,
      color: '#DC2626',
    });

    // Offset 7 is right after the '\n' line break -> next run at offset 8..9 is italic
    expect(getFormatAtSelection(p, undefined, 8)).toMatchObject({
      italic: true,
      fontSizePt: 12,
    });
  });

  it('computes boolean style intersection across multi-run selections', () => {
    const p = makeParagraph([
      { kind: 'text', text: 'AAA', format: { bold: true, italic: true, color: '#2563EB' } },
      { kind: 'text', text: 'BBB', format: { bold: true, italic: false, color: '#DC2626' } },
    ]);

    // Entirely within run 1 -> bold + italic
    expect(getFormatAtSelection(p, { start: 0, end: 3 })).toMatchObject({
      bold: true,
      italic: true,
      color: '#2563EB',
    });

    // Spanning run 1 and run 2 -> bold stays true, italic becomes false
    expect(getFormatAtSelection(p, { start: 1, end: 5 })).toMatchObject({
      bold: true,
      italic: false,
      color: '#2563EB',
    });
  });

  it('falls back to defaultFormat for empty paragraphs', () => {
    const empty = makeParagraph([]);
    expect(getFormatAtSelection(empty, undefined, 0)).toEqual({
      fontSizePt: 11,
      fontFamily: 'Calibri',
    });
  });

  it('produces identical CSS properties for read and WYSIWYG edit modes', () => {
    const p = makeParagraph(
      [{ kind: 'text', text: '测试', format: { bold: true, underline: true, strike: true, superscript: true } }],
      {
        align: 'justify',
        indentFirstLinePt: 24,
        indentLeftPt: 18,
        spaceBeforePt: 6,
        spaceAfterPt: 12,
        lineHeight: 1.75,
        widowControl: false,
      },
    );
    expect(paragraphStyleToCss(p)).toMatchObject({
      textAlign: 'justify',
      textIndent: '32px',
      paddingLeft: '24px',
      marginTop: '8px',
      marginBottom: '16px',
      lineHeight: 1.75,
      orphans: 1,
      widows: 1,
    });
    expect(runFormatToCss({ bold: true, underline: true, strike: true, superscript: true })).toMatchObject({
      fontWeight: 700,
      textDecoration: 'underline line-through',
      verticalAlign: 'super',
    });
  });

  it('never leaks defaultFormat underline onto non-empty <p> and renders exact lineHeightPt & borders', () => {
    const p = makeParagraph(
      [{ kind: 'text', text: '学院：', format: { bold: true, fontSizePt: 18 } }],
      {
        defaultFormat: { fontSizePt: 18, underline: true, bold: false },
        lineHeightPt: 20,
        lineHeightRule: 'exact',
        borders: { bottom: '1px solid #000000' },
      },
    );
    const css = paragraphStyleToCss(p, true);
    expect(css.textDecoration).toBeUndefined();
    expect(css.marginBottom).toBe('0px');
    expect(css.lineHeight).toBe('26.7px');
    expect(css.borderBottom).toBe('1px solid #000000');

    // Non-bold run explicitly emits fontWeight 400 so parent styles cannot leak
    expect(runFormatToCss({ letterSpacingPt: 1 })).toMatchObject({
      fontWeight: 400,
      fontStyle: 'normal',
      letterSpacing: '1.3px',
    });
  });
});

it('places leaders using the suffix width, honors clears and keeps narrow tabs non-negative', () => {
  expect(tabAdvance([{positionPt:72,align:'right',leader:'dot'}],16,24,300)).toEqual({width:55.5,leader:'dot'});
  expect(tabAdvance([{positionPt:72,align:'center'}],16,24,300)?.width).toBe(67.5);
  expect(tabAdvance([{positionPt:72,align:'clear'}],16,24,300)).toBeUndefined();
  expect(tabAdvance([{positionPt:72,align:'right'}],50,95,72)?.width).toBe(0);
});

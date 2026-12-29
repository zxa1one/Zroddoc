import { describe, expect, it } from 'vitest';
import type { ParagraphBlock } from '@intact-office/core';
import {
  extractFormatPainterPayload,
  hasRichFormatting,
  normalizeCssColor,
  parseCleanFontFamily,
  parseCssFontSizePt,
} from '../src/components/richPaste.js';

describe('rich paste CSS parsing and Format Painter extraction', () => {
  it('normalizes hex, rgb, rgba, and named CSS colors safely', () => {
    expect(normalizeCssColor('#f0a')).toBe('#FF00AA');
    expect(normalizeCssColor('rgb(37, 99, 235)')).toBe('#2563EB');
    expect(normalizeCssColor('rgba(255, 0, 0, 0)')).toBeUndefined();
    expect(normalizeCssColor('crimson')).toBe('#DC2626');
    expect(normalizeCssColor('transparent')).toBeUndefined();
  });

  it('parses pt/px font sizes and skips generic/system font families', () => {
    expect(parseCssFontSizePt('14pt')).toBe(14);
    expect(parseCssFontSizePt('16px')).toBe(12);
    expect(parseCssFontSizePt('2px')).toBeUndefined();
    expect(parseCleanFontFamily('-apple-system, BlinkMacSystemFont, "Microsoft YaHei", sans-serif')).toBe('Microsoft YaHei');
    expect(parseCleanFontFamily('sans-serif')).toBeUndefined();
  });

  it('extracts character and paragraph layout payload for Format Painter', () => {
    const p: ParagraphBlock = {
      type: 'paragraph',
      id: 'body:p:0',
      partPath: 'word/document.xml',
      align: 'center',
      lineHeight: 1.75,
      indentFirstLinePt: 24,
      outlineLevel: 1,
      defaultFormat: { fontSizePt: 11 },
      plainText: '普通红粗',
      segments: [
        { kind: 'text', text: '普通', format: { fontSizePt: 11 } },
        { kind: 'text', text: '红粗', format: { bold: true, color: '#DC2626', fontSizePt: 16, eastAsiaFont: '黑体' } },
      ],
    };
    const payload = extractFormatPainterPayload(p, 'locked', { start: 2, end: 4 });
    expect(payload.mode).toBe('locked');
    expect(payload.charFormat).toMatchObject({
      bold: true,
      color: '#DC2626',
      fontSizePt: 16,
      fontFamily: '黑体',
    });
    expect(payload.paragraphLayout).toMatchObject({
      align: 'center',
      lineHeight: 1.75,
      indentFirstLinePt: 24,
      headingLevel: 2,
    });
  });

  it('detects whether parsed paste paragraphs contain rich formatting or multi-paragraph structure', () => {
    expect(hasRichFormatting([{ runs: [{ text: '纯文本' }] }])).toBe(false);
    expect(hasRichFormatting([{ runs: [{ text: '加粗', format: { bold: true } }] }])).toBe(true);
    expect(hasRichFormatting([{ runs: [{ text: '第一段' }] }, { runs: [{ text: '第二段' }] }])).toBe(true);
  });
});

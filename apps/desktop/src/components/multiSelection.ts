import { getFormatAtSelection } from './richText';
import type { DocBlock, ParagraphBlock, RunFormat } from '@intact-office/core';

export interface MultiParagraphSelection {
  anchorId: string;
  anchorOffset: number;
  focusId: string;
  focusOffset: number;
}

export interface SelectedParagraphSlice {
  id: string;
  paragraph: ParagraphBlock;
  startOffset: number;
  endOffset: number;
  isFull: boolean;
}

export interface ResolvedMultiSelection {
  startId: string;
  startOffset: number;
  endId: string;
  endOffset: number;
  paragraphs: SelectedParagraphSlice[];
  targetIds: string[];
  ranges: Record<string, { start: number; end: number }>;
  format: RunFormat;
  plainText: string;
  html: string;
}

function escapeHtml(text: string): string {
  return text
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

function sliceParagraphHtml(p: ParagraphBlock, start: number, end: number): string {
  let cursor = 0;
  let inner = '';
  for (const seg of p.segments) {
    if (seg.kind === 'text') {
      if (seg.trackChange?.type === 'del') continue;
      const segStart = cursor;
      const segEnd = cursor + seg.text.length;
      cursor = segEnd;
      const from = Math.max(segStart, start);
      const to = Math.min(segEnd, end);
      if (to <= from) continue;
      const chunk = escapeHtml(seg.text.slice(from - segStart, to - segStart));
      const styles: string[] = [];
      if (seg.format.bold) styles.push('font-weight:bold');
      if (seg.format.italic) styles.push('font-style:italic');
      if (seg.format.underline) styles.push('text-decoration:underline');
      if (seg.format.color) styles.push(`color:${seg.format.color}`);
      if (seg.format.fontSizePt) styles.push(`font-size:${seg.format.fontSizePt}pt`);
      if (seg.format.fontFamily) styles.push(`font-family:${escapeHtml(seg.format.fontFamily)}`);
      inner += styles.length ? `<span style="${styles.join(';')}">${chunk}</span>` : chunk;
    } else if (seg.kind === 'break') {
      const len = seg.breakType === 'page' ? 0 : 1;
      const segStart = cursor;
      cursor += len;
      if (len === 1 && segStart >= start && segStart < end) {
        inner += seg.breakType === 'tab' ? '\t' : '<br/>';
      }
    }
  }
  const tag =
    p.outlineLevel !== undefined && p.outlineLevel >= 0 && p.outlineLevel < 6 ? `h${p.outlineLevel + 1}` : 'p';
  const alignStyle = p.align ? ` style="text-align:${p.align}"` : '';
  return `<${tag}${alignStyle}>${inner}</${tag}>`;
}

export function resolveOrderedMultiSelection(
  blocks: DocBlock[],
  selection: MultiParagraphSelection | null,
): ResolvedMultiSelection | null {
  if (!selection) return null;
  const bodyParas = blocks.filter((b): b is ParagraphBlock => b.type === 'paragraph');
  const anchorIdx = bodyParas.findIndex((p) => p.id === selection.anchorId);
  const focusIdx = bodyParas.findIndex((p) => p.id === selection.focusId);
  if (anchorIdx === -1 || focusIdx === -1) return null;
  if (anchorIdx === focusIdx) return null; // Single paragraph uses native contentEditable selection

  let startIdx = anchorIdx;
  let startOffset = selection.anchorOffset;
  let endIdx = focusIdx;
  let endOffset = selection.focusOffset;
  if (startIdx > endIdx) {
    [startIdx, endIdx] = [endIdx, startIdx];
    [startOffset, endOffset] = [endOffset, startOffset];
  }

  const slices: SelectedParagraphSlice[] = [];
  for (let i = startIdx; i <= endIdx; i++) {
    const p = bodyParas[i];
    const len = p.plainText.length;
    const s = i === startIdx ? Math.max(0, Math.min(len, startOffset)) : 0;
    const e = i === endIdx ? Math.max(0, Math.min(len, endOffset)) : len;
    slices.push({
      id: p.id,
      paragraph: p,
      startOffset: s,
      endOffset: e,
      isFull: s === 0 && e === len,
    });
  }

  const formats = slices.filter(sl => sl.endOffset > sl.startOffset)
    .map(sl => getFormatAtSelection(sl.paragraph, { start: sl.startOffset, end: sl.endOffset }));
  const format: RunFormat = { ...formats[0] };
  for (const key of ['bold','italic','underline','strike','superscript','subscript'] as const) {
    format[key] = formats.length > 0 && formats.every(f => f[key]);
  }

  const plainText = slices
    .map((sl) => sl.paragraph.plainText.slice(sl.startOffset, sl.endOffset))
    .join('\n');
  const html = slices.map((sl) => sliceParagraphHtml(sl.paragraph, sl.startOffset, sl.endOffset)).join('');

  return {
    startId: slices[0].id,
    startOffset: slices[0].startOffset,
    endId: slices[slices.length - 1].id,
    endOffset: slices[slices.length - 1].endOffset,
    paragraphs: slices,
    targetIds: slices.map((sl) => sl.id),
    ranges: Object.fromEntries(slices.map(s => [s.id, { start: s.startOffset, end: s.endOffset }])),
    format,
    plainText,
    html,
  };
}

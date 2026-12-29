import type {
  ParagraphBlock,
  RichPasteParagraph,
  RichPasteRun,
  RunFormat,
} from '@intact-office/core';
import { getFormatAtSelection } from './richText';

export interface FormatPainterPayload {
  mode: 'single' | 'locked';
  charFormat: Partial<
    Pick<
      RunFormat,
      | 'bold'
      | 'italic'
      | 'underline'
      | 'strike'
      | 'color'
      | 'highlight'
      | 'fontFamily'
      | 'fontSizePt'
      | 'superscript'
      | 'subscript'
    >
  >;
  paragraphLayout?: {
    align?: 'left' | 'center' | 'right' | 'justify';
    lineHeight?: number;
    indentFirstLinePt?: number;
    indentLeftPt?: number;
    indentRightPt?: number;
    spaceBeforePt?: number;
    spaceAfterPt?: number;
    headingLevel?: 0 | 1 | 2 | 3 | 4;
  };
}

/**
 * Extracts a snapshot of character + paragraph formatting from the currently
 * active paragraph / selection for the Format Painter (格式刷).
 */
export function extractFormatPainterPayload(
  p: ParagraphBlock,
  mode: 'single' | 'locked',
  range?: { start: number; end: number },
  caretOffset?: number,
): FormatPainterPayload {
  const fmt = getFormatAtSelection(p, range, caretOffset);
  const charFormat: FormatPainterPayload['charFormat'] = {
    bold: Boolean(fmt.bold),
    italic: Boolean(fmt.italic),
    underline: Boolean(fmt.underline),
    strike: Boolean(fmt.strike),
    superscript: Boolean(fmt.superscript),
    subscript: Boolean(fmt.subscript),
    color: fmt.color ?? 'AUTO',
    highlight: fmt.highlight ?? 'none',
  };
  const font = fmt.eastAsiaFont ?? fmt.fontFamily;
  if (font) charFormat.fontFamily = font;
  if (fmt.fontSizePt) charFormat.fontSizePt = fmt.fontSizePt;

  const paragraphLayout: FormatPainterPayload['paragraphLayout'] = {
    align: p.align ?? 'left',
    lineHeight: p.lineHeight ?? 1.5,
    indentFirstLinePt: p.indentFirstLinePt ?? 0,
    indentLeftPt: p.indentLeftPt ?? 0,
    indentRightPt: p.indentRightPt ?? 0,
    spaceBeforePt: p.spaceBeforePt ?? 0,
    spaceAfterPt: p.spaceAfterPt ?? 6,
    headingLevel: (p.outlineLevel !== undefined ? Math.min(4, p.outlineLevel + 1) : 0) as
      | 0
      | 1
      | 2
      | 3
      | 4,
  };

  return { mode, charFormat, paragraphLayout };
}

const NAMED_COLORS: Record<string, string> = {
  red: '#DC2626',
  crimson: '#DC2626',
  darkred: '#991B1B',
  blue: '#2563EB',
  darkblue: '#1E3A8A',
  navy: '#1E3A8A',
  green: '#15803D',
  darkgreen: '#166534',
  orange: '#D97706',
  purple: '#7C3AED',
  yellow: '#FEF08A',
  cyan: '#A5F3FC',
  magenta: '#F5D0FE',
  gray: '#6B7280',
  grey: '#6B7280',
  black: '#000000',
  white: '#FFFFFF',
};

export function normalizeCssColor(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const s = raw.trim().toLowerCase();
  if (!s || s === 'inherit' || s === 'initial' || s === 'transparent' || s === 'none' || s === 'windowtext') {
    return undefined;
  }
  if (NAMED_COLORS[s]) return NAMED_COLORS[s];

  const hex6 = /^#([0-9a-f]{6})$/.exec(s);
  if (hex6) return `#${hex6[1].toUpperCase()}`;

  const hex3 = /^#([0-9a-f]{3})$/.exec(s);
  if (hex3) {
    const [r, g, b] = hex3[1];
    return `#${r}${r}${g}${g}${b}${b}`.toUpperCase();
  }

  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)$/.exec(s);
  if (rgb) {
    if (rgb[4] !== undefined && Number.parseFloat(rgb[4]) === 0) return undefined;
    const toHex = (n: string) => Math.max(0, Math.min(255, Number.parseInt(n, 10))).toString(16).padStart(2, '0');
    return `#${toHex(rgb[1])}${toHex(rgb[2])}${toHex(rgb[3])}`.toUpperCase();
  }
  return undefined;
}

export function parseCssFontSizePt(raw: string | undefined): number | undefined {
  if (!raw) return undefined;
  const s = raw.trim().toLowerCase();
  const pt = /^([\d.]+)\s*pt$/.exec(s);
  if (pt) {
    const v = Number.parseFloat(pt[1]);
    return Number.isFinite(v) && v >= 5 && v <= 72 ? Math.round(v * 2) / 2 : undefined;
  }
  const px = /^([\d.]+)\s*px$/.exec(s);
  if (px) {
    const v = Number.parseFloat(px[1]) * (72 / 96);
    return Number.isFinite(v) && v >= 5 && v <= 72 ? Math.round(v * 2) / 2 : undefined;
  }
  return undefined;
}

export function parseCleanFontFamily(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  for (const part of raw.split(',')) {
    const clean = part.trim().replace(/^["']|["']$/g, '').trim();
    if (!clean) continue;
    const low = clean.toLowerCase();
    if (
      low === 'sans-serif' ||
      low === 'serif' ||
      low === 'monospace' ||
      low === 'system-ui' ||
      low === '-apple-system' ||
      low === 'blinkmacsystemfont' ||
      low === 'inherit'
    ) {
      continue;
    }
    return clean;
  }
  return undefined;
}

function sameRunFormat(a?: RichPasteRun['format'], b?: RichPasteRun['format']): boolean {
  const keys = new Set([...Object.keys(a ?? {}), ...Object.keys(b ?? {})]);
  for (const k of keys) {
    if ((a as Record<string, unknown> | undefined)?.[k] !== (b as Record<string, unknown> | undefined)?.[k]) {
      return false;
    }
  }
  return true;
}

function mergeStyleFromElement(
  el: HTMLElement,
  parent: NonNullable<RichPasteRun['format']>,
): NonNullable<RichPasteRun['format']> {
  const next: NonNullable<RichPasteRun['format']> = { ...parent };
  const tag = el.tagName.toUpperCase();

  if (tag === 'B' || tag === 'STRONG' || /^H[1-4]$/.test(tag)) next.bold = true;
  if (tag === 'I' || tag === 'EM') next.italic = true;
  if (tag === 'U' || tag === 'INS') next.underline = true;
  if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL') next.strike = true;
  if (tag === 'SUP') {
    next.superscript = true;
    next.subscript = false;
  }
  if (tag === 'SUB') {
    next.subscript = true;
    next.superscript = false;
  }
  if (tag === 'MARK') next.highlight = '#FEF08A';

  const st = el.style;
  if (st) {
    if (st.fontWeight) {
      const fw = st.fontWeight.toLowerCase();
      if (fw === 'bold' || fw === 'bolder' || Number.parseInt(fw, 10) >= 600) next.bold = true;
      else if (fw === 'normal' || Number.parseInt(fw, 10) <= 400) next.bold = false;
    }
    if (st.fontStyle) {
      if (st.fontStyle.toLowerCase().includes('italic') || st.fontStyle.toLowerCase().includes('oblique')) {
        next.italic = true;
      } else if (st.fontStyle.toLowerCase() === 'normal') {
        next.italic = false;
      }
    }
    const deco = `${st.textDecoration || ''} ${st.textDecorationLine || ''}`.toLowerCase();
    if (deco.includes('underline')) next.underline = true;
    if (deco.includes('line-through')) next.strike = true;

    const color = normalizeCssColor(st.color);
    if (color && color !== '#000000' && color !== '#111827') {
      next.color = color;
    }
    const bg = normalizeCssColor(st.backgroundColor);
    if (bg && bg !== '#FFFFFF' && bg !== '#000000') {
      next.highlight = bg;
    }
    const size = parseCssFontSizePt(st.fontSize);
    if (size) next.fontSizePt = size;

    const font = parseCleanFontFamily(st.fontFamily);
    if (font) next.fontFamily = font;

    if (st.verticalAlign === 'super') {
      next.superscript = true;
      next.subscript = false;
    } else if (st.verticalAlign === 'sub') {
      next.subscript = true;
      next.superscript = false;
    }
  }

  return next;
}

const SKIP_TAGS = new Set(['STYLE', 'SCRIPT', 'META', 'LINK', 'TITLE', 'NOSCRIPT', 'HEAD', 'XML']);
const BLOCK_TAGS = new Set([
  'P',
  'DIV',
  'H1',
  'H2',
  'H3',
  'H4',
  'H5',
  'H6',
  'LI',
  'BLOCKQUOTE',
  'PRE',
  'TR',
]);

function parseAlign(el: HTMLElement): RichPasteParagraph['align'] {
  const raw = (el.style?.textAlign || el.getAttribute('align') || '').toLowerCase();
  if (raw === 'center') return 'center';
  if (raw === 'right' || raw === 'end') return 'right';
  if (raw === 'justify') return 'justify';
  if (raw === 'left' || raw === 'start') return 'left';
  return undefined;
}

/**
 * Safely parses clipboard HTML via DOMParser (zero script execution) into clean
 * structured RichPasteParagraph[] ready for surgical lossless OOXML insertion.
 */
export function parseHtmlToRichParagraphs(html: string): RichPasteParagraph[] {
  if (!html || typeof DOMParser === 'undefined') return [];

  // Extract Word/Chrome fragment payload when present to avoid noisy wrapper boilerplate
  const fragMatch = /<!--StartFragment-->([\s\S]*?)<!--EndFragment-->/i.exec(html);
  const cleaned = fragMatch ? fragMatch[1] : html;
  const doc = new DOMParser().parseFromString(cleaned, 'text/html');
  const body = doc.body;
  if (!body) return [];

  const paragraphs: RichPasteParagraph[] = [];
  let current: RichPasteParagraph = { runs: [] };

  const pushRun = (text: string, fmt: NonNullable<RichPasteRun['format']>) => {
    if (!text) return;
    const cleanFmt: NonNullable<RichPasteRun['format']> = {};
    for (const [k, v] of Object.entries(fmt)) {
      if (v !== undefined && v !== false) {
        (cleanFmt as Record<string, unknown>)[k] = v;
      }
    }
    const fmtOrUndef = Object.keys(cleanFmt).length > 0 ? cleanFmt : undefined;
    const last = current.runs[current.runs.length - 1];
    if (last && sameRunFormat(last.format, fmtOrUndef)) {
      last.text += text;
    } else {
      current.runs.push({ text, format: fmtOrUndef });
    }
  };

  const flushParagraph = () => {
    if (current.runs.length > 0) {
      paragraphs.push(current);
      current = { runs: [] };
    }
  };

  const walk = (node: Node, inherited: NonNullable<RichPasteRun['format']>) => {
    if (node.nodeType === 3) {
      const raw = (node.nodeValue ?? '').replace(/\r\n?/g, '\n');
      // Collapse source-code indentation newlines in HTML unless inside <pre>
      const normalized = raw.replace(/[ \t]*\n[ \t]*/g, ' ');
      if (normalized.trim().length > 0 || (current.runs.length > 0 && normalized.includes(' '))) {
        pushRun(normalized, inherited);
      }
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as HTMLElement;
    const tag = el.tagName.toUpperCase();
    if (SKIP_TAGS.has(tag)) return;

    if (tag === 'BR') {
      pushRun('\n', inherited);
      return;
    }

    const nextFmt = mergeStyleFromElement(el, inherited);
    const isBlock = BLOCK_TAGS.has(tag);

    if (isBlock) {
      flushParagraph();
      const align = parseAlign(el);
      if (align) current.align = align;
      const hMatch = /^H([1-4])$/.exec(tag);
      if (hMatch) {
        current.headingLevel = Number.parseInt(hMatch[1], 10) as 1 | 2 | 3 | 4;
      }
      if (tag === 'LI') {
        pushRun('• ', nextFmt);
      }
    }

    for (let i = 0; i < el.childNodes.length; i++) {
      walk(el.childNodes[i], nextFmt);
    }

    if (isBlock) {
      flushParagraph();
    }
  };

  walk(body, {});
  flushParagraph();

  // Trim leading/trailing stray whitespace from first/last run of each paragraph
  return paragraphs
    .map((p) => {
      const runs = p.runs.map((r) => ({ ...r }));
      if (runs.length > 0) runs[0].text = runs[0].text.replace(/^\s+/, '');
      if (runs.length > 0) runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, '');
      return { ...p, runs: runs.filter((r) => r.text.length > 0) };
    })
    .filter((p) => p.runs.length > 0);
}

export function hasRichFormatting(paragraphs: RichPasteParagraph[]): boolean {
  if (paragraphs.length > 1) return true;
  if (paragraphs.length === 0) return false;
  const p = paragraphs[0];
  if (p.align || (p.headingLevel && p.headingLevel > 0)) return true;
  return p.runs.some((r) => r.format && Object.keys(r.format).length > 0);
}

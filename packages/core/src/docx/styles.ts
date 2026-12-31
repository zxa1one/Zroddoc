import type {
  PageNumberFormat,
  PageSetup,
  ParagraphBorders,
  RunFormat,
  StyleDefinition,
  TableBorderSpec,
  TabStop,
} from '../types.js';
import {
  findChild,
  findChildren,
  getAttr,
  parseXml,
  type XmlElement,
} from '../xml/surgicalXml.js';

export interface RelationshipMap {
  byId: Map<string, { type: string; target: string; targetMode?: string }>;
}

export interface NumberingInfo {
  numToAbstract: Map<string, string>;
  abstractLevels: Map<string, Map<string, { numFmt: string; lvlText: string }>>;
}

export const WINDOWS_STANDARD_FONTS: Record<string, { aliases: string[]; fallback: string }> = {
  SimSun: { aliases: ['宋体', 'SimSun'], fallback: 'Songti SC' },
  NSimSun: { aliases: ['新宋体', 'NSimSun'], fallback: 'Songti SC' },
  SimHei: { aliases: ['黑体', 'SimHei'], fallback: 'PingFang SC / Heiti SC' },
  'Microsoft YaHei': { aliases: ['微软雅黑', 'Microsoft YaHei'], fallback: 'PingFang SC' },
  'Microsoft YaHei UI': { aliases: ['微软雅黑 UI', 'Microsoft YaHei UI'], fallback: 'PingFang SC' },
  'Microsoft YaHei Light': { aliases: ['微软雅黑 Light', 'Microsoft YaHei Light'], fallback: 'PingFang SC' },
  DengXian: { aliases: ['等线', 'DengXian', '等线 Light'], fallback: 'PingFang SC' },
  KaiTi: { aliases: ['楷体', 'KaiTi', '楷体_GB2312', 'STKaiti'], fallback: 'Kaiti SC' },
  FangSong: { aliases: ['仿宋', 'FangSong', '仿宋_GB2312', 'STFangsong'], fallback: 'STFangsong / Songti SC' },
  Calibri: { aliases: ['Calibri'], fallback: 'Carlito / Helvetica Neue' },
  'Calibri Light': { aliases: ['Calibri Light'], fallback: 'Carlito / Helvetica Neue' },
  Cambria: { aliases: ['Cambria', 'Cambria Math'], fallback: 'Georgia / Times New Roman' },
  Consolas: { aliases: ['Consolas'], fallback: 'SF Mono / Menlo' },
  'Times New Roman': { aliases: ['Times New Roman'], fallback: 'Times New Roman' },
  Arial: { aliases: ['Arial'], fallback: 'Arial' },
};

export function twipsToPt(val: string | undefined): number | undefined {
  if (!val) return undefined;
  const num = Number.parseFloat(val);
  return Number.isFinite(num) ? num / 20 : undefined;
}

export function halfPointsToPt(val: string | undefined): number | undefined {
  if (!val) return undefined;
  const num = Number.parseFloat(val);
  return Number.isFinite(num) ? num / 2 : undefined;
}

export function normalizeHexColor(val: string | undefined): string | undefined {
  if (!val || val.toLowerCase() === 'auto' || val.toLowerCase() === 'none') return undefined;
  const clean = val.replace(/^#/, '').trim();
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean.toUpperCase()}`;
  return undefined;
}

export function parseBorderCss(borderEl: XmlElement | undefined): string | undefined {
  if (!borderEl) return undefined;
  const val = (getAttr(borderEl, 'val') ?? '').toLowerCase();
  if (!val || val === 'none' || val === 'nil') return 'none';
  const szRaw = Number.parseFloat(getAttr(borderEl, 'sz') ?? '4');
  // OOXML border sz is in 1/8 pt; color="auto" renders as black (#000000) in Word.
  const px = Number.isFinite(szRaw) ? Math.max(1, Math.round((szRaw / 8) * (96 / 72) * 10) / 10) : 1;
  const color = normalizeHexColor(getAttr(borderEl, 'color')) ?? '#000000';
  const style = val === 'dashed' ? 'dashed' : val === 'dotted' ? 'dotted' : val === 'double' ? 'double' : 'solid';
  return `${px}px ${style} ${color}`;
}

export function parseTableBorders(bordersEl: XmlElement | undefined): TableBorderSpec | undefined {
  if (!bordersEl) return undefined;
  const spec: TableBorderSpec = {
    top: parseBorderCss(findChild(bordersEl, 'w:top')),
    bottom: parseBorderCss(findChild(bordersEl, 'w:bottom')),
    left: parseBorderCss(findChild(bordersEl, 'w:left')),
    right: parseBorderCss(findChild(bordersEl, 'w:right')),
    insideH: parseBorderCss(findChild(bordersEl, 'w:insideH')),
    insideV: parseBorderCss(findChild(bordersEl, 'w:insideV')),
  };
  return Object.values(spec).some((v) => v !== undefined) ? spec : undefined;
}

export function parseParagraphBorders(pBdrEl: XmlElement | undefined): ParagraphBorders | undefined {
  if (!pBdrEl) return undefined;
  const spec: ParagraphBorders = {
    top: parseBorderCss(findChild(pBdrEl, 'w:top')),
    bottom: parseBorderCss(findChild(pBdrEl, 'w:bottom')),
    left: parseBorderCss(findChild(pBdrEl, 'w:left')),
    right: parseBorderCss(findChild(pBdrEl, 'w:right')),
  };
  return Object.values(spec).some((v) => v !== undefined) ? spec : undefined;
}

export function parseBoolFlag(el: XmlElement | undefined): boolean | undefined {
  if (!el) return undefined;
  const val = getAttr(el, 'val');
  if (val === undefined) return true;
  return val !== '0' && val.toLowerCase() !== 'false' && val.toLowerCase() !== 'none';
}

export function parseRunProperties(rPr: XmlElement | undefined): RunFormat {
  const fmt: RunFormat = {};
  if (!rPr) return fmt;

  const b = findChild(rPr, 'w:b');
  if (b) fmt.bold = parseBoolFlag(b);

  const i = findChild(rPr, 'w:i');
  if (i) fmt.italic = parseBoolFlag(i);

  const u = findChild(rPr, 'w:u');
  if (u) {
    const uVal = getAttr(u, 'val');
    fmt.underline = uVal !== 'none';
  }

  const strike = findChild(rPr, 'w:strike') ?? findChild(rPr, 'w:dstrike');
  if (strike) fmt.strike = parseBoolFlag(strike);

  const color = findChild(rPr, 'w:color');
  if (color) {
    const c = normalizeHexColor(getAttr(color, 'val'));
    if (c) fmt.color = c;
  }

  const highlight = findChild(rPr, 'w:highlight');
  if (highlight) {
    const hVal = getAttr(highlight, 'val');
    if (hVal && hVal !== 'none') fmt.highlight = mapWordHighlight(hVal);
  }

  const rFonts = findChild(rPr, 'w:rFonts');
  if (rFonts) {
    const ascii = getAttr(rFonts, 'ascii') ?? getAttr(rFonts, 'hAnsi');
    const eastAsia = getAttr(rFonts, 'eastAsia');
    if (ascii) fmt.fontFamily = ascii;
    if (eastAsia) fmt.eastAsiaFont = eastAsia;
  }

  const sz = findChild(rPr, 'w:sz');
  if (sz) {
    const pt = halfPointsToPt(getAttr(sz, 'val'));
    if (pt !== undefined) fmt.fontSizePt = pt;
  }

  const spacing = findChild(rPr, 'w:spacing');
  if (spacing) {
    const pt = twipsToPt(getAttr(spacing, 'val'));
    if (pt !== undefined && pt !== 0) fmt.letterSpacingPt = pt;
  }

  const vertAlign = findChild(rPr, 'w:vertAlign');
  if (vertAlign) {
    const v = getAttr(vertAlign, 'val');
    if (v === 'superscript') fmt.superscript = true;
    if (v === 'subscript') fmt.subscript = true;
  }

  return fmt;
}

function mapWordHighlight(val: string): string {
  const map: Record<string, string> = {
    yellow: '#FEF08A',
    green: '#BBF7D0',
    cyan: '#A5F3FC',
    magenta: '#F5D0FE',
    blue: '#BFDBFE',
    red: '#FECACA',
    darkYellow: '#FDE047',
    lightGray: '#E5E7EB',
    darkGray: '#D1D5DB',
  };
  return map[val] ?? '#FEF08A';
}

export function mergeTabStops(base?: TabStop[], direct?: TabStop[]): TabStop[] | undefined {
  if (!direct?.length) return base;
  const byPosition = new Map(base?.map(tab => [tab.positionPt, tab]));
  for (const tab of direct) {
    if (tab.align === 'clear') byPosition.delete(tab.positionPt);
    else byPosition.set(tab.positionPt, tab);
  }
  return [...byPosition.values()].sort((a, b) => a.positionPt - b.positionPt);
}

export function parseParagraphProperties(pPr: XmlElement | undefined): {
  styleId?: string;
  outlineLevel?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  indentFirstLinePt?: number;
  indentLeftPt?: number;
  indentRightPt?: number;
  tabStops?: TabStop[];
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeight?: number;
  lineHeightPt?: number;
  lineHeightRule?: 'auto' | 'exact' | 'atLeast';
  borders?: ParagraphBorders;
  pageBreakBefore?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  numId?: string;
  ilvl?: string;
} {
  if (!pPr) return {};
  const result: ReturnType<typeof parseParagraphProperties> = {};

  const pStyle = findChild(pPr, 'w:pStyle');
  if (pStyle) result.styleId = getAttr(pStyle, 'val');

  const outlineLvl = findChild(pPr, 'w:outlineLvl');
  if (outlineLvl) {
    const n = Number.parseInt(getAttr(outlineLvl, 'val') ?? '', 10);
    if (Number.isFinite(n) && n >= 0 && n <= 8) result.outlineLevel = n;
  }

  const jc = findChild(pPr, 'w:jc');
  if (jc) {
    const val = getAttr(jc, 'val');
    if (val === 'center') result.align = 'center';
    else if (val === 'right' || val === 'end') result.align = 'right';
    else if (val === 'both' || val === 'distribute') result.align = 'justify';
    else if (val === 'left' || val === 'start') result.align = 'left';
  }

  const ind = findChild(pPr, 'w:ind');
  if (ind) {
    const firstLine = twipsToPt(getAttr(ind, 'firstLine'));
    const firstLineChars = getAttr(ind, 'firstLineChars');
    const hanging = twipsToPt(getAttr(ind, 'hanging'));
    const hangingChars = Number(getAttr(ind, 'hangingChars'));
    if (Number.isFinite(hangingChars)) {
      result.indentFirstLinePt = -hangingChars * 12 / 100;
    } else if (hanging !== undefined) {
      result.indentFirstLinePt = -hanging;
    } else if (firstLine !== undefined) {
      result.indentFirstLinePt = firstLine;
    } else if (firstLineChars) {
      const chars = Number.parseFloat(firstLineChars) / 100;
      if (Number.isFinite(chars)) result.indentFirstLinePt = chars * 12;
    }
    const left = twipsToPt(getAttr(ind, 'left') ?? getAttr(ind, 'start'));
    if (left !== undefined) result.indentLeftPt = left;
    const right = twipsToPt(getAttr(ind, 'right') ?? getAttr(ind, 'end'));
    if (right !== undefined) result.indentRightPt = right;
  }

  const tabs = findChild(pPr, 'w:tabs');
  if (tabs) {
    result.tabStops = [];
    for (const el of findChildren(tabs, 'w:tab')) {
      const positionPt = twipsToPt(getAttr(el, 'pos'));
      const style = getAttr(el, 'val');
      if (positionPt === undefined || style === 'bar') continue;
      const align = style === 'end' ? 'right' : style === 'start' ? 'left' : style;
      const leader = getAttr(el, 'leader');
      result.tabStops.push({
        positionPt,
        align: align === 'right' || align === 'center' || align === 'decimal' || align === 'clear' ? align : 'left',
        leader: leader && ['dot', 'hyphen', 'underscore', 'heavy', 'middleDot'].includes(leader)
          ? leader as TabStop['leader'] : undefined,
      });
    }
  }

  const spacing = findChild(pPr, 'w:spacing');
  if (spacing) {
    const before = twipsToPt(getAttr(spacing, 'before'));
    const after = twipsToPt(getAttr(spacing, 'after'));
    if (before !== undefined) result.spaceBeforePt = before;
    if (after !== undefined) result.spaceAfterPt = after;

    const line = getAttr(spacing, 'line');
    const lineRule = getAttr(spacing, 'lineRule') ?? 'auto';
    if (line) {
      const num = Number.parseFloat(line);
      if (Number.isFinite(num) && num > 0) {
        if (lineRule === 'auto') {
          result.lineHeight = Math.max(1.05, Math.min(3.0, num / 240));
          result.lineHeightRule = 'auto';
        } else {
          // exact / atLeast in twips -> expose exact point distance plus multiplier fallback
          result.lineHeightPt = num / 20;
          result.lineHeightRule = lineRule === 'atLeast' ? 'atLeast' : 'exact';
          result.lineHeight = Math.max(1.1, Math.min(3.0, num / 20 / 12));
        }
      }
    }
  }

  const pBdr = parseParagraphBorders(findChild(pPr, 'w:pBdr'));
  if (pBdr) result.borders = pBdr;

  const pb = findChild(pPr, 'w:pageBreakBefore');
  if (pb && parseBoolFlag(pb)) result.pageBreakBefore = true;

  const keepNext = findChild(pPr, 'w:keepNext');
  if (keepNext) result.keepNext = parseBoolFlag(keepNext);

  const keepLines = findChild(pPr, 'w:keepLines');
  if (keepLines) result.keepLines = parseBoolFlag(keepLines);

  const widowControl = findChild(pPr, 'w:widowControl');
  if (widowControl) result.widowControl = parseBoolFlag(widowControl);

  const numPr = findChild(pPr, 'w:numPr');
  if (numPr) {
    const numId = findChild(numPr, 'w:numId');
    const ilvl = findChild(numPr, 'w:ilvl');
    if (numId) result.numId = getAttr(numId, 'val');
    result.ilvl = ilvl ? getAttr(ilvl, 'val') ?? '0' : '0';
  }

  return result;
}

export function mergeRunFormats(...formats: Array<RunFormat | undefined>): RunFormat {
  const out: RunFormat = {};
  for (const fmt of formats) {
    if (!fmt) continue;
    for (const [k, v] of Object.entries(fmt)) {
      if (v !== undefined) {
        (out as Record<string, unknown>)[k] = v;
      }
    }
  }
  return out;
}

/** Word stores localized display names separately from arbitrary style IDs. */
export function paragraphStyleIds(xml: string | null): string[] {
  const { styles, docDefaults } = parseStylesXml(xml);
  const paragraphs = [...styles.values()].filter(s => s.type === 'paragraph');
  const normal = docDefaults.paragraphStyleId ??
    paragraphs.find(s => /^(normal|正文)$/i.test(s.name?.trim() ?? ''))?.id ?? 'Normal';
  return [normal, ...Array.from({ length: 9 }, (_, index) => {
    const match = new RegExp('^(?:heading|标题)\\s*' + (index + 1) + '$', 'i');
    return paragraphs.find(s => match.test((s.name ?? '').trim()) || match.test(s.id))?.id ??
      paragraphs.find(s => s.outlineLevel === index)?.id ?? 'Heading' + (index + 1);
  })];
}

export function parseStylesXml(xml: string | null): {
  docDefaults: { paragraphStyleId?: string; runFormat: RunFormat; lineHeight?: number; spaceAfterPt?: number };
  styles: Map<string, StyleDefinition>;
} {
  const styles = new Map<string, StyleDefinition>();
  const docDefaults: { paragraphStyleId?: string; runFormat: RunFormat; lineHeight?: number; spaceAfterPt?: number } = {
    runFormat: { fontSizePt: 11 },
  };
  if (!xml) return { docDefaults, styles };

  const parsed = parseXml(xml);
  if (!parsed.root) return { docDefaults, styles };

  const defaultsEl = findChild(parsed.root, 'w:docDefaults');
  if (defaultsEl) {
    const rPrDef = findChild(defaultsEl, 'w:rPrDefault');
    const rPr = rPrDef ? findChild(rPrDef, 'w:rPr') : undefined;
    if (rPr) docDefaults.runFormat = mergeRunFormats(docDefaults.runFormat, parseRunProperties(rPr));

    const pPrDef = findChild(defaultsEl, 'w:pPrDefault');
    const pPr = pPrDef ? findChild(pPrDef, 'w:pPr') : undefined;
    if (pPr) {
      const pInfo = parseParagraphProperties(pPr);
      docDefaults.lineHeight = pInfo.lineHeight;
      docDefaults.spaceAfterPt = pInfo.spaceAfterPt;
    }
  }

  for (const st of findChildren(parsed.root, 'w:style')) {
    const id = getAttr(st, 'styleId');
    if (!id) continue;
    const rawType = getAttr(st, 'type') ?? 'other';
    const type: StyleDefinition['type'] =
      rawType === 'paragraph' || rawType === 'character' || rawType === 'table' || rawType === 'numbering'
        ? rawType
        : 'other';
    if (type === 'paragraph' && /^(1|true|on)$/i.test(getAttr(st, 'default') ?? '')) {
      docDefaults.paragraphStyleId = id;
    }
    const nameEl = findChild(st, 'w:name');
    const name = nameEl ? getAttr(nameEl, 'val') : undefined;
    const basedOnEl = findChild(st, 'w:basedOn');
    const basedOn = basedOnEl ? getAttr(basedOnEl, 'val') : undefined;

    const pInfo = parseParagraphProperties(findChild(st, 'w:pPr'));
    const rFmt = parseRunProperties(findChild(st, 'w:rPr'));
    const stTblPr = findChild(st, 'w:tblPr');
    const tableBorders = stTblPr ? parseTableBorders(findChild(stTblPr, 'w:tblBorders')) : undefined;

    let outlineLevel = pInfo.outlineLevel;
    if (outlineLevel === undefined && name) {
      const m = /^(?:heading|标题)\s*([1-6])$/i.exec(name.trim());
      if (m) outlineLevel = Number.parseInt(m[1], 10) - 1;
    }
    if (outlineLevel === undefined) {
      const mId = /^(?:Heading|标题)([1-6])$/i.exec(id.trim());
      if (mId) outlineLevel = Number.parseInt(mId[1], 10) - 1;
    }

    styles.set(id, {
      id,
      name,
      type,
      basedOn,
      outlineLevel,
      align: pInfo.align,
      indentFirstLinePt: pInfo.indentFirstLinePt,
      indentLeftPt: pInfo.indentLeftPt,
      indentRightPt: pInfo.indentRightPt,
      tabStops: pInfo.tabStops,
      spaceBeforePt: pInfo.spaceBeforePt,
      spaceAfterPt: pInfo.spaceAfterPt,
      lineHeight: pInfo.lineHeight,
      lineHeightPt: pInfo.lineHeightPt,
      lineHeightRule: pInfo.lineHeightRule,
      borders: pInfo.borders,
      tableBorders,
      keepNext: pInfo.keepNext,
      keepLines: pInfo.keepLines,
      widowControl: pInfo.widowControl,
      runFormat: rFmt,
    });
  }

  return { docDefaults, styles };
}

export function resolveStyleChain(
  styleId: string | undefined,
  styles: Map<string, StyleDefinition>,
): StyleDefinition | undefined {
  if (!styleId || !styles.has(styleId)) return undefined;
  const chain: StyleDefinition[] = [];
  const visited = new Set<string>();
  let curr: string | undefined = styleId;

  while (curr && !visited.has(curr)) {
    visited.add(curr);
    const def = styles.get(curr);
    if (!def) break;
    chain.unshift(def);
    curr = def.basedOn;
  }

  const merged: StyleDefinition = {
    id: styleId,
    type: chain[chain.length - 1]?.type ?? 'paragraph',
    runFormat: {},
  };

  for (const s of chain) {
    if (s.name !== undefined) merged.name = s.name;
    if (s.outlineLevel !== undefined) merged.outlineLevel = s.outlineLevel;
    if (s.align !== undefined) merged.align = s.align;
    if (s.indentFirstLinePt !== undefined) merged.indentFirstLinePt = s.indentFirstLinePt;
    if (s.indentLeftPt !== undefined) merged.indentLeftPt = s.indentLeftPt;
    if (s.indentRightPt !== undefined) merged.indentRightPt = s.indentRightPt;
    merged.tabStops = mergeTabStops(merged.tabStops, s.tabStops);
    if (s.spaceBeforePt !== undefined) merged.spaceBeforePt = s.spaceBeforePt;
    if (s.spaceAfterPt !== undefined) merged.spaceAfterPt = s.spaceAfterPt;
    if (s.lineHeight !== undefined) merged.lineHeight = s.lineHeight;
    if (s.lineHeightPt !== undefined) merged.lineHeightPt = s.lineHeightPt;
    if (s.lineHeightRule !== undefined) merged.lineHeightRule = s.lineHeightRule;
    if (s.borders) {
      merged.borders = { ...merged.borders, ...Object.fromEntries(Object.entries(s.borders).filter(([, v]) => v !== undefined)) };
    }
    if (s.tableBorders) {
      merged.tableBorders = { ...merged.tableBorders, ...Object.fromEntries(Object.entries(s.tableBorders).filter(([, v]) => v !== undefined)) };
    }
    if (s.keepNext !== undefined) merged.keepNext = s.keepNext;
    if (s.keepLines !== undefined) merged.keepLines = s.keepLines;
    if (s.widowControl !== undefined) merged.widowControl = s.widowControl;
    merged.runFormat = mergeRunFormats(merged.runFormat, s.runFormat);
  }
  return merged;
}

export function parseRelationshipsXml(xml: string | null): RelationshipMap {
  const byId = new Map<string, { type: string; target: string; targetMode?: string }>();
  if (!xml) return { byId };
  const parsed = parseXml(xml);
  if (!parsed.root) return { byId };

  for (const rel of findChildren(parsed.root, 'Relationship')) {
    const id = getAttr(rel, 'Id');
    const target = getAttr(rel, 'Target');
    const type = getAttr(rel, 'Type') ?? '';
    const targetMode = getAttr(rel, 'TargetMode');
    if (id && target) {
      byId.set(id, { type, target, targetMode });
    }
  }
  return { byId };
}

export function parseNumberingXml(xml: string | null): NumberingInfo {
  const numToAbstract = new Map<string, string>();
  const abstractLevels = new Map<string, Map<string, { numFmt: string; lvlText: string }>>();
  if (!xml) return { numToAbstract, abstractLevels };

  const parsed = parseXml(xml);
  if (!parsed.root) return { numToAbstract, abstractLevels };

  for (const abs of findChildren(parsed.root, 'w:abstractNum')) {
    const absId = getAttr(abs, 'abstractNumId');
    if (!absId) continue;
    const lvls = new Map<string, { numFmt: string; lvlText: string }>();
    for (const lvl of findChildren(abs, 'w:lvl')) {
      const ilvl = getAttr(lvl, 'ilvl') ?? '0';
      const numFmt = getAttr(findChild(lvl, 'w:numFmt') ?? lvl, 'val') ?? 'decimal';
      const lvlText = getAttr(findChild(lvl, 'w:lvlText') ?? lvl, 'val') ?? '%1.';
      lvls.set(ilvl, { numFmt, lvlText });
    }
    abstractLevels.set(absId, lvls);
  }

  for (const num of findChildren(parsed.root, 'w:num')) {
    const numId = getAttr(num, 'numId');
    const absRef = findChild(num, 'w:abstractNumId');
    const absId = absRef ? getAttr(absRef, 'val') : undefined;
    if (numId && absId) numToAbstract.set(numId, absId);
  }

  return { numToAbstract, abstractLevels };
}

export function parsePageSetup(sectPr: XmlElement | undefined): PageSetup {
  // Default A4 portrait in points (595.3 x 841.9 pt)
  const setup: PageSetup = {
    widthPt: 595.3,
    heightPt: 841.9,
    marginTopPt: 72,
    marginRightPt: 90,
    marginBottomPt: 72,
    marginLeftPt: 90,
    orientation: 'portrait',
  };
  if (!sectPr) return setup;

  const pgSz = findChild(sectPr, 'w:pgSz');
  if (pgSz) {
    const w = twipsToPt(getAttr(pgSz, 'w'));
    const h = twipsToPt(getAttr(pgSz, 'h'));
    if (w && w > 100) setup.widthPt = w;
    if (h && h > 100) setup.heightPt = h;
    const orient = getAttr(pgSz, 'orient');
    if (orient === 'landscape' && setup.widthPt < setup.heightPt) {
      [setup.widthPt, setup.heightPt] = [setup.heightPt, setup.widthPt];
    }
    if (orient === 'landscape' || setup.widthPt > setup.heightPt) {
      setup.orientation = 'landscape';
    }
  }

  const pgMar = findChild(sectPr, 'w:pgMar');
  if (pgMar) {
    // OOXML allows negative top/bottom margins to indicate exact margin distances.
    const top = twipsToPt(getAttr(pgMar, 'top'));
    const right = twipsToPt(getAttr(pgMar, 'right'));
    const bottom = twipsToPt(getAttr(pgMar, 'bottom'));
    const left = twipsToPt(getAttr(pgMar, 'left'));
    if (top !== undefined) setup.marginTopPt = Math.abs(top);
    if (right !== undefined) setup.marginRightPt = Math.abs(right);
    if (bottom !== undefined) setup.marginBottomPt = Math.abs(bottom);
    if (left !== undefined) setup.marginLeftPt = Math.abs(left);
  }

  const cols = findChild(sectPr, 'w:cols');
  if (cols) {
    const num = Number.parseInt(getAttr(cols, 'num') ?? '1', 10);
    if (Number.isFinite(num) && num >= 2 && num <= 4) {
      setup.columnCount = num;
    }
    const space = twipsToPt(getAttr(cols, 'space'));
    if (space !== undefined && space >= 0) {
      setup.columnSpacePt = space;
    }
    const sepVal = getAttr(cols, 'sep');
    if (
      sepVal !== undefined &&
      sepVal !== '0' &&
      sepVal.toLowerCase() !== 'false' &&
      sepVal.toLowerCase() !== 'off' &&
      sepVal.toLowerCase() !== 'none'
    ) {
      setup.columnSeparator = true;
    }
  }

  const pgNumType = findChild(sectPr, 'w:pgNumType');
  if (pgNumType) {
    const fmt = getAttr(pgNumType, 'fmt');
    if (fmt === 'upperRoman' || fmt === 'lowerRoman' || fmt === 'decimal') {
      setup.pageNumberFormat = fmt;
    }
    const startRaw = getAttr(pgNumType, 'start');
    if (startRaw !== undefined) {
      const startNum = Number.parseInt(startRaw, 10);
      if (Number.isFinite(startNum) && startNum >= 1) {
        setup.pageNumberStart = startNum;
      }
    }
  }

  const titlePg = findChild(sectPr, 'w:titlePg');
  if (titlePg && parseBoolFlag(titlePg) !== false) {
    setup.differentFirstPage = true;
  }

  return setup;
}

export function formatPageNumberValue(num: number, fmt: PageNumberFormat = 'decimal'): string {
  const n = Math.max(1, Math.floor(num));
  if (fmt === 'decimal') return String(n);
  const table: Array<[number, string]> = [
    [1000, 'M'],
    [900, 'CM'],
    [500, 'D'],
    [400, 'CD'],
    [100, 'C'],
    [90, 'XC'],
    [50, 'L'],
    [40, 'XL'],
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I'],
  ];
  let rem = n;
  let roman = '';
  for (const [val, sym] of table) {
    while (rem >= val) {
      roman += sym;
      rem -= val;
    }
  }
  return fmt === 'lowerRoman' ? roman.toLowerCase() : roman;
}

export function matchWindowsStandardFont(
  fontName: string,
): { canonical: string; fallback: string } | null {
  const lower = fontName.trim().toLowerCase();
  for (const [canonical, meta] of Object.entries(WINDOWS_STANDARD_FONTS)) {
    if (meta.aliases.some((a) => a.toLowerCase() === lower)) {
      return { canonical, fallback: meta.fallback };
    }
  }
  return null;
}

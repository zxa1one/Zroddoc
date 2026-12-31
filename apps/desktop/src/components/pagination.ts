import type {
  DocBlock,
  PageSetup,
  ParagraphBlock,
  ParagraphSegment,
  SectionLayoutInfo,
  TableBlock,
} from '@intact-office/core';

const PX = 96 / 72;
const MIN_BODY_PX = 72;
export const COLUMN_GAP = 128;

export function pageGeometry(page: PageSetup) {
  const width = Math.max(MIN_BODY_PX, Math.round(page.widthPt * PX));
  const height = Math.max(MIN_BODY_PX, Math.round(page.heightPt * PX));
  const margin = (pt: number) => Math.max(0, Math.round(Math.abs(pt) * PX));
  let top = margin(page.marginTopPt);
  let bottom = margin(page.marginBottomPt);
  let left = margin(page.marginLeftPt);
  let right = margin(page.marginRightPt);

  // Guard against malformed or extreme margins collapsing the printable body box.
  if (width - left - right < MIN_BODY_PX && left + right > 0) {
    const scale = Math.max(0, width - MIN_BODY_PX) / (left + right);
    left = Math.floor(left * scale);
    right = Math.floor(right * scale);
  }
  if (height - top - bottom < MIN_BODY_PX && top + bottom > 0) {
    const scale = Math.max(0, height - MIN_BODY_PX) / (top + bottom);
    top = Math.floor(top * scale);
    bottom = Math.floor(bottom * scale);
  }

  const bodyWidth = Math.max(MIN_BODY_PX, width - left - right);
  const bodyHeight = Math.max(MIN_BODY_PX, height - top - bottom);
  const columnCount = Math.max(1, Math.min(4, Math.round(page.columnCount ?? 1)));
  const columnSpacePx = columnCount > 1 ? Math.max(8, Math.round((page.columnSpacePt ?? 21.25) * PX)) : 0;
  const columnWidth =
    columnCount > 1
      ? Math.max(MIN_BODY_PX, Math.floor((bodyWidth - columnSpacePx * (columnCount - 1)) / columnCount))
      : bodyWidth;

  return {
    width,
    height,
    top,
    left,
    right,
    bottom,
    bodyWidth,
    bodyHeight,
    columnCount,
    columnSpacePx,
    columnWidth,
  };
}

// Fragments belong to the view only. Text offsets always refer to the original
// paragraph's editable UTF-16 string, not to deletions, list markers or pictures.
export interface Fragment {
  block: DocBlock;
  start: number;
  first: boolean;
  top: number;
  height: number;
  colIndex: number;
  /** On a continued table these rows are view-only replicas of the source header. */
  repeatedHeaderCount?: number;
  sectionIndex?: number;
}

function piece(block: DocBlock): Fragment {
  return { block, start: 0, first: true, top: 0, height: 0, colIndex: 0 };
}

function editableText(seg: ParagraphSegment): string {
  if (seg.kind === 'text' && seg.trackChange?.type !== 'del') return seg.text;
  if (seg.kind === 'break') return seg.breakType === 'tab' ? '\t' : seg.breakType === 'line' ? '\n' : '';
  return '';
}

function paragraphPiece(p: ParagraphBlock, segments: ParagraphSegment[], start: number, first: boolean, last: boolean): Fragment {
  const block = { ...p, segments, plainText: segments.map(editableText).join('') };
  if (!first) {
    block.indentFirstLinePt = 0;
    block.spaceBeforePt = 0;
    block.listMarker = undefined;
  }
  if (!last) block.spaceAfterPt = 0;
  return { ...piece(block), start, first };
}

export interface SectionFlow {
  sectionIndex: number;
  fragments: Fragment[];
}

export interface MeasuredPage {
  sectionIndex: number;
  fragments: Fragment[];
}

export function printPageRules(sections: SectionLayoutInfo[], fallback: PageSetup): string {
  const pages = sections.length ? sections.map(s => s.pageSetup) : [fallback];
  return pages.map((p, i) => {
    const name = 'zroddoc' + i;
    return `@page ${name} { size: ${p.widthPt}pt ${p.heightPt}pt; margin: 0; }\n` +
      `@media print { .paper-sheet[data-section-index="${i}"] { page: ${name}; } }`;
  }).join('\n');
}

export function sectionFlows(blocks: DocBlock[], sections: SectionLayoutInfo[]): SectionFlow[] {
  const secOf = (blockIndex: number): number => {
    for (const s of sections) {
      if (blockIndex >= s.startBlockIndex && blockIndex <= s.endBlockIndex) return s.sectionIndex;
    }
    return Math.max(0, sections.length - 1);
  };

  const flows: SectionFlow[] = [{ sectionIndex: secOf(0), fragments: [] }];
  const canContinue = (prev: number, next: number) => {
    if (sections[next]?.startType !== 'continuous' || !sections[prev]) return false;
    // Sections with identical geometry can share the same column flow.
    const a = pageGeometry(sections[prev].pageSetup);
    const b = pageGeometry(sections[next].pageSetup);
    return Object.keys(a).every(k => a[k as keyof typeof a] === b[k as keyof typeof b]);
  };
  blocks.forEach((block, blockIndex) => {
    const isLastBlock = blockIndex === blocks.length - 1;
    const curSec = secOf(blockIndex);
    if (flows.at(-1)!.sectionIndex !== curSec && !canContinue(flows.at(-1)!.sectionIndex, curSec)) {
      if (flows.at(-1)!.fragments.length === 0) flows.at(-1)!.sectionIndex = curSec;
      else flows.push({ sectionIndex: curSec, fragments: [] });
    }
    if (block.type === 'paragraph' && block.pageBreakBefore && flows.at(-1)!.fragments.length) {
      flows.push({ sectionIndex: curSec, fragments: [] });
    }
    if (block.type !== 'paragraph' || !block.segments.some(s => s.kind === 'break' && s.breakType === 'page')) {
      flows.at(-1)!.fragments.push(piece(block));
    } else {
      let start = 0;
      let first = true;
      let segments: ParagraphSegment[] = [];
      let emittedBeforeBreak = false;
      for (const seg of block.segments) {
        if (seg.kind === 'break' && seg.breakType === 'page') {
          if (segments.length) {
            const part = paragraphPiece(block, segments, start, first, false);
            flows.at(-1)!.fragments.push(part);
            start += segments.map(editableText).join('').length;
            first = false;
            emittedBeforeBreak = true;
          }
          flows.push({ sectionIndex: curSec, fragments: [] });
          segments = [];
        } else {
          segments.push(seg);
        }
      }
      if (segments.length) {
        flows.at(-1)!.fragments.push(paragraphPiece(block, segments, start, first, true));
      } else if (!emittedBeforeBreak && isLastBlock) {
        flows.at(-1)!.fragments.push(paragraphPiece(block, [], 0, true, true));
      }
    }
    if (block.type === 'paragraph' && block.sectionBreakNextPage && !isLastBlock) {
      flows.push({ sectionIndex: secOf(blockIndex + 1), fragments: [] });
    }
  });
  const owners = new Map(blocks.map((b, i) => [b.id, secOf(i)]));
  for (const flow of flows) for (const part of flow.fragments) part.sectionIndex = owners.get(part.block.id);
  return flows;
}

export function measureSectionPages(
  root: HTMLElement,
  flows: SectionFlow[],
  sections: SectionLayoutInfo[],
  fallbackPageSetup: PageSetup,
): MeasuredPage[] {
  const allPages: MeasuredPage[] = [];
  flows.forEach((flow, flowIndex) => {
    const container = root.children[flowIndex] as HTMLElement | undefined;
    if (!container) return;
    const secSetup = sections[flow.sectionIndex]?.pageSetup ?? fallbackPageSetup;
    const geo = pageGeometry(secSetup);
    // Wrap single flow container into a temporary proxy with one child matching measurePages's contract
    const fakeRoot = { children: [container] } as unknown as HTMLElement;
    const measured = measurePages(fakeRoot, [flow.fragments], geo.columnWidth, geo.columnCount);
    for (const pageFrags of measured) {
      const sectionIndex = pageFrags[0]?.sectionIndex ?? flow.sectionIndex;
      allPages.push({ sectionIndex, fragments: pageFrags });
    }
  });
  return allPages.length > 0 ? allPages : [{ sectionIndex: 0, fragments: [] }];
}
export function pageFlows(blocks: DocBlock[]): Fragment[][] {
  const flows: Fragment[][] = [[]];
  blocks.forEach((block, blockIndex) => {
    const isLastBlock = blockIndex === blocks.length - 1;
    if (block.type === 'paragraph' && block.pageBreakBefore && flows.at(-1)!.length) {
      flows.push([]);
    }
    if (block.type !== 'paragraph' || !block.segments.some(s => s.kind === 'break' && s.breakType === 'page')) {
      flows.at(-1)!.push(piece(block));
    } else {
      let start = 0;
      let first = true;
      let segments: ParagraphSegment[] = [];
      let emittedBeforeBreak = false;
      for (const seg of block.segments) {
        if (seg.kind === 'break' && seg.breakType === 'page') {
          if (segments.length) {
            const part = paragraphPiece(block, segments, start, first, false);
            flows.at(-1)!.push(part);
            start += segments.map(editableText).join('').length;
            first = false;
            emittedBeforeBreak = true;
          }
          flows.push([]);
          segments = [];
        } else {
          segments.push(seg);
        }
      }
      if (segments.length) {
        flows.at(-1)!.push(paragraphPiece(block, segments, start, first, true));
      } else if (!emittedBeforeBreak && isLastBlock) {
        // Standalone trailing page-break paragraph (e.g. Insert -> Page Break at doc end):
        // keep an empty editable anchor on the new page so users can click and type there.
        flows.at(-1)!.push(paragraphPiece(block, [], 0, true, true));
      }
    }
    if (block.type === 'paragraph' && block.sectionBreakNextPage && !isLastBlock) {
      flows.push([]);
    }
  });
  return flows;
}

// A browser may break between row groups, never through a connected rowspan.
export function rowGroups(rows: TableBlock['rows']) {
  const groups: TableBlock['rows'][] = [];
  let end = 0;
  rows.forEach((row, index) => {
    if (index >= end) groups.push([]);
    groups.at(-1)!.push(row);
    for (const cell of row.cells) end = Math.max(end, index + cell.rowSpan);
  });
  return groups;
}

/** Only contiguous leading rows can repeat. A vertical merge is indivisible. */
export function tableGroups(rows: TableBlock['rows']) {
  const groups = rowGroups(rows);
  let count = 0;
  while (count < groups.length && groups[count].every(r => r.isHeader)) count++;
  const header = groups.slice(0, count).flat();
  return header.length && header.length < rows.length
    ? [{ rows: header, header: true }, ...groups.slice(count).map(rows => ({ rows, header: false }))]
    : groups.map(rows => ({ rows, header: false }));
}

// Resolve column width proportions from <w:tblGrid> when available, or across all
// table rows so merged header rows and unspecified cells keep balanced widths.
export function resolveTableColumnWidths(table: TableBlock): number[] {
  let colCount = 0;
  for (const row of table.rows) {
    let sum = 0;
    for (const cell of row.cells) sum += Math.max(1, cell.colSpan);
    colCount = Math.max(colCount, sum);
  }
  if (colCount === 0) return [];

  if (table.colWidthsPt && table.colWidthsPt.length === colCount && table.colWidthsPt.every(w => w > 0)) {
    return table.colWidthsPt;
  }

  const widths: Array<number | undefined> = Array(colCount).fill(undefined);
  for (const row of table.rows) {
    let c = 0;
    for (const cell of row.cells) {
      const span = Math.max(1, cell.colSpan);
      if (span === 1 && cell.widthPt && cell.widthPt > 0 && widths[c] === undefined) {
        widths[c] = cell.widthPt;
      }
      c += span;
    }
  }
  for (const row of table.rows) {
    let c = 0;
    for (const cell of row.cells) {
      const span = Math.max(1, cell.colSpan);
      if (span > 1 && cell.widthPt && cell.widthPt > 0) {
        const perCol = cell.widthPt / span;
        for (let i = 0; i < span && c + i < colCount; i++) {
          if (widths[c + i] === undefined) widths[c + i] = perCol;
        }
      }
      c += span;
    }
  }

  const known = widths.filter((w): w is number => w !== undefined && w > 0);
  const fallback = known.length > 0 ? known.reduce((a, b) => a + b, 0) / known.length : 1;
  return widths.map(w => (w && w > 0 ? w : fallback));
}

const graphemeSegmenter = typeof Intl !== 'undefined' && 'Segmenter' in Intl
  ? new Intl.Segmenter(undefined, { granularity: 'grapheme' })
  : null;

export function graphemeBoundaries(text: string): number[] {
  const bounds: number[] = [];
  if (graphemeSegmenter) {
    for (const seg of graphemeSegmenter.segment(text)) {
      bounds.push(seg.index);
    }
  } else {
    for (let i = 0; i < text.length; ) {
      bounds.push(i);
      const code = text.charCodeAt(i);
      i += code >= 0xd800 && code <= 0xdbff && i + 1 < text.length ? 2 : 1;
    }
  }
  bounds.push(text.length);
  return bounds;
}

type Column = (rect: DOMRect) => number;

function nonEmptyRects(list: DOMRectList | DOMRect[]): DOMRect[] {
  const out: DOMRect[] = [];
  for (let i = 0; i < list.length; i++) {
    const r = list[i];
    if (r.width > 0 || r.height > 0) out.push(r);
  }
  return out;
}

function columnBounds(rects: DOMRect[], originTop: number, column: Column): Map<number, { top: number; height: number }> {
  const map = new Map<number, { top: number; bottom: number }>();
  for (const r of rects) {
    const col = column(r);
    const top = r.top - originTop;
    const bottom = r.bottom - originTop;
    const existing = map.get(col);
    if (existing) {
      existing.top = Math.min(existing.top, top);
      existing.bottom = Math.max(existing.bottom, bottom);
    } else {
      map.set(col, { top, bottom });
    }
  }
  const out = new Map<number, { top: number; height: number }>();
  for (const [col, box] of map) {
    out.set(col, { top: box.top, height: Math.max(0, box.bottom - box.top) });
  }
  return out;
}

function splitParagraph(
  paragraph: ParagraphBlock, el: HTMLElement, column: Column,
): Map<number, ParagraphSegment[]> {
  const byPage = new Map<number, ParagraphSegment[]>();
  function add(page: number, segment: ParagraphSegment) {
    if (!byPage.has(page)) byPage.set(page, []);
    byPage.get(page)!.push(segment);
  }
  // The measurement paragraph renders one direct element for every segment.
  const pNode = el.querySelector('.doc-paragraph');
  const children = pNode?.children;
  if (!children) return byPage;
  const range = el.ownerDocument.createRange();
  const elRects = nonEmptyRects(el.getClientRects());
  let page = elRects.length ? column(elRects[0]) : 0;

  const graphemeColumn = (text: Text, from: number, to: number, fallback: number): number => {
    range.setStart(text, from);
    range.setEnd(text, to);
    const rects = nonEmptyRects(range.getClientRects());
    if (rects.length > 0) return column(rects[rects.length - 1]);
    return fallback;
  };

  paragraph.segments.forEach((seg, i) => {
    const child = children[i + (paragraph.listMarker ? 1 : 0)];
    if (!child) {
      add(page, seg);
      return;
    }
    const rects = nonEmptyRects(child.getClientRects());
    if (rects.length) page = column(rects[0]);
    const text = child.firstChild;
    if (seg.kind !== 'text' || !text || text.nodeType !== Node.TEXT_NODE || rects.length < 2) {
      add(page, seg);
      return;
    }
    const last = column(rects[rects.length - 1]);
    if (page >= last) {
      add(page, seg);
      return;
    }

    // Only runs crossing a column boundary need grapheme-safe binary search.
    const bounds = graphemeBoundaries(seg.text);
    const total = bounds.length - 1;
    let startIdx = 0;
    const textNode = text as Text;

    while (page < last && startIdx < total) {
      let lo = startIdx;
      let hi = total;
      while (lo < hi) {
        const mid = Math.floor((lo + hi) / 2);
        const col = graphemeColumn(textNode, bounds[mid], bounds[mid + 1], page);
        if (col <= page) lo = mid + 1;
        else hi = mid;
      }
      if (lo > startIdx) {
        add(page, { ...seg, text: seg.text.slice(bounds[startIdx], bounds[lo]) });
        startIdx = lo;
      }
      if (startIdx < total) {
        const nextCol = graphemeColumn(textNode, bounds[startIdx], bounds[startIdx + 1], page + 1);
        page = Math.max(page + 1, nextCol);
      }
    }
    if (startIdx < total) {
      const startOffset = bounds[startIdx];
      add(page, startOffset ? { ...seg, text: seg.text.slice(startOffset) } : seg);
    }
  });
  return byPage;
}

// Chromium performs line breaking with the actual styles, fonts, images and table
// widths. Each column in the offscreen flow maps to (page, subColumn) on screen.
export function measurePages(
  root: HTMLElement,
  flows: Fragment[][],
  width: number,
  columnsPerPage = 1,
): Fragment[][] {
  const colsPerPage = Math.max(1, Math.min(4, Math.round(columnsPerPage)));
  const pages: Fragment[][] = [];
  flows.forEach((flow, flowIndex) => {
    const container = root.children[flowIndex];
    if (!container) return;
    const origin = container.getBoundingClientRect();
    const column: Column = rect => Math.max(0, Math.floor((rect.left - origin.left + COLUMN_GAP / 2) / (width + COLUMN_GAP)));
    const base = pages.length;
    pages.push([]);
    const placeBox = (part: Fragment, col: number, box: { top: number; height: number }) => {
      const page = base + Math.floor(col / colsPerPage);
      const colIndex = col % colsPerPage;
      while (pages.length <= page) pages.push([]);
      pages[page].push({ ...part, top: box.top, height: box.height, colIndex });
    };
    flow.forEach((part, index) => {
      const el = container.children[index] as HTMLElement | undefined;
      if (!el) return;
      const block = part.block;
      const rects = nonEmptyRects(el.getClientRects());
      if (!rects.length) return;
      const boxes = columnBounds(rects, origin.top, column);
      if (boxes.size === 1) {
        const [[col, box]] = boxes.entries();
        placeBox(part, col, box);
      } else if (block.type === 'table') {
        const groups = tableGroups(block.rows);
        const header = groups[0]?.header ? groups[0].rows : [];
        const fragments = new Map<number, TableBlock['rows']>();
        const groupBoxes = new Map<number, { top: number; bottom: number }>();
        const bodies = el.querySelectorAll('table > thead, table > tbody');
        groups.forEach(({ rows: group }, i) => {
          const bodyEl = bodies[i];
          const bRects = bodyEl ? nonEmptyRects(bodyEl.getClientRects()) : [];
          const col = bRects.length ? column(bRects[0]) : 0;
          if (!fragments.has(col)) fragments.set(col, []);
          fragments.get(col)!.push(...group);
          for (const br of bRects) {
            if (column(br) !== col) continue;
            const t = br.top - origin.top;
            const b = br.bottom - origin.top;
            const ex = groupBoxes.get(col);
            if (ex) {
              ex.top = Math.min(ex.top, t);
              ex.bottom = Math.max(ex.bottom, b);
            } else {
              groupBoxes.set(col, { top: t, bottom: b });
            }
          }
        });
        const cols = [...fragments.keys()].sort((a, b) => a - b);
        for (const col of cols) {
          const rows = fragments.get(col)!;
          const gb = groupBoxes.get(col);
          const box = boxes.get(col) ?? (gb ? { top: gb.top, height: Math.max(0, gb.bottom - gb.top) } : { top: 0, height: 0 });
          const first = rows[0] === block.rows[0];
          const repeated = first ? [] : header;
          placeBox({ ...part, first, repeatedHeaderCount: repeated.length,
            block: { ...block, rows: [...repeated, ...rows] } }, col, box);
        }
      } else {
        const runs = splitParagraph(block, el, column);
        if (runs.size === 0) {
          const [[col, box]] = boxes.entries();
          placeBox(part, col, box);
          return;
        }
        const cols = [...runs.keys()].sort((a, b) => a - b);
        let offset = part.start;
        let first = part.first;
        cols.forEach((col, idx) => {
          const segments = runs.get(col)!;
          const box = boxes.get(col) ?? { top: 0, height: 0 };
          placeBox({ ...paragraphPiece(block, segments, offset, first, idx === cols.length - 1), sectionIndex: part.sectionIndex }, col, box);
          offset += segments.map(editableText).join('').length;
          first = false;
        });
      }
    });
  });
  return pages;
}
